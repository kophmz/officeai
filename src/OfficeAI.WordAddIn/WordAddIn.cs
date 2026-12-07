using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using OfficeAI.Core.Pane;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 的宿主层。没有 Excel-DNA 那种"加载项自己就是一个函数库"的东西，
    /// 所以只能走 COM 加载项：<see cref="IDTExtensibility2"/> 拿 Application，
    /// <see cref="ICustomTaskPaneConsumer"/> 拿 CTPFactory，<see cref="IRibbonExtensibility"/>
    /// 给「开始」选项卡加一颗「打开面板」，面板用 <see cref="WordPane"/>。
    ///
    /// 三个真机结论（探针里踩出来的，别重新试）：
    /// 1. **COMAddIn.Object 不保证给 ICTPFactory**（本机为 null）——必须靠 CTPFactoryAvailable 回调；
    /// 2. **Word 启动时没有文档窗口**，此刻 CreateCTP 会报"指定的父窗口无效"——等轮询到活动文档再建；
    /// 3. CTP 里的 ActiveX 控件必须有**自己的 CLSID**，注册脚本要把它一起写进去（见 install.ps1）。
    ///
    /// Ribbon 回调必须能从加载项的 **IDispatch** 上按名字查到（ADR-062 踩过）。
    /// CCW 只暴露**一个** IDispatch，而且不一定是我们想要的那个：原先写
    /// <see cref="ClassInterfaceType.None"/> 并另加一张 `InterfaceIsIDispatch` 接口，
    /// 结果 QI 到的仍是 `IDTExtensibility2` 那份——`GetIDsOfNames("OnConnection")` 有 dispid 1，
    /// `GetIDsOfNames("OnShowPane")` 却回「未知名称」。表现就是：**按钮画出来了、点下去毫无反应**，
    /// Word 也不弹错（静默失败）。
    ///
    /// 所以改用 <see cref="ClassInterfaceType.AutoDispatch"/>：类的 public 方法自动进 IDispatch，
    /// 回调按名字一定找得到。代价是 OnConnection 这类宿主接口方法也一并可见——本机自用，
    /// 且 Word 只按 XML 里写的名字调，不会乱调。
    /// </summary>
    [ComVisible(true)]
    [Guid("7A2E4C6B-1D3F-4A8E-9B2C-5D6E7F8A9B01")]
    [ProgId("OfficeAI.WordAddIn")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class WordAddIn : IDTExtensibility2, ICustomTaskPaneConsumer, IRibbonExtensibility
    {
        internal static WordAddIn Current;

        /// <summary>
        /// Word 是**原生宿主**：`AppContext.BaseDirectory` 指向 WINWORD.EXE 的安装目录
        /// （`...\Office16\`），不是加载项 dll 所在目录——Excel-DNA 会替我们把 AppDomain
        /// 的基准目录设好，纯 COM 没有这一层。
        ///
        /// 所以必须在**任何代码碰 AppPaths 之前**把根目录钉住：
        /// <see cref="OfficeAI.Core.AppPaths.Root"/> 是 static readonly，第一次访问就固化，
        /// 那时再从 WINWORD 目录往上找必然找不到，最后落到
        /// `Directory.GetCurrentDirectory()`（多半是"我的文档"）——日志写不进去，还被吞掉。
        /// 真机表现就是"加载项连上了、但一条日志都没有"。
        /// </summary>
        static WordAddIn()
        {
            try
            {
                var root = FindRoot(System.IO.Path.GetDirectoryName(typeof(WordAddIn).Assembly.Location));
                if (root != null) Environment.SetEnvironmentVariable("OFFICEAI_ROOT", root);
            }
            catch (Exception)
            {
                // 静态构造里抛异常会让整个加载项加载失败，宁可什么也不做
            }
        }

        /// <summary>
        /// 判据在 <see cref="OfficeAI.Core.RootMarker"/>：这里**不能**调 AppPaths，
        /// 那会触发它的静态构造、把错的值固化下来。判据只有一份，Excel 侧走的是同一个。
        /// </summary>
        private static string FindRoot(string start)
        {
            var dir = new System.IO.DirectoryInfo(start);
            while (dir != null)
            {
                if (OfficeAI.Core.RootMarker.IsRoot(dir.FullName)) return dir.FullName;

                dir = dir.Parent;
            }

            return null;
        }

        private Microsoft.Office.Interop.Word.Application _app;
        private ICTPFactory _factory;
        private CustomTaskPane _ctp;
        private Timer _poll;
        private string _lastSignature;

        /// <summary>
        /// 宿主 Application。工具层直接用它，不走 <c>Marshal.GetActiveObject</c>——
        /// 后者在用户同时开了两个 Word 时会拿到别人的实例，那种错很难看出来。
        /// </summary>
        internal static dynamic App => Current?._app;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            Current = this;
            Log("on_connection", row => row["mode"] = ConnectMode.ToString());

            try
            {
                _app = (Microsoft.Office.Interop.Word.Application)Application;
                Log("word_version", row =>
                {
                    row["name"] = _app.Name;
                    row["version"] = _app.Version;
                    row["build"] = _app.Build;
                });

                // 页面可能早于「打开具体文档」就绪，用主线程 Timer 等文档窗口出现。
                // 500ms 足够，且 Tick 在主线程——建 CTP 必须在这里，不能在线程池。
                _poll = new Timer { Interval = 500 };
                _poll.Tick += (s, e) => PollDocument();
                _poll.Start();
                PollDocument();

                // 诊断桥：端口 18767（Excel 是 18766，两个宿主可以同时开）。
                // 没有它，写操作只能靠"让模型跑一遍"来验——而工具自称成功不算数。
                WordDiagEndpoint.Start();
            }
            catch (Exception ex)
            {
                Error("on_connection", ex);
            }
        }

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            Log("ctp_factory_available", row => row["has_factory"] = CTPFactoryInst != null);
            _factory = CTPFactoryInst;
            // 此刻通常还没有文档窗口，等 PollDocument 检测到再建。
        }

        /// <summary>
        /// 面板左右停靠。返回读回来的实际位置——宿主不支持时会静默忽略，
        /// 只有再读一次才知道成没成。顺带记住偏好。
        /// </summary>
        internal static string MovePane(bool toRight)
        {
            var result = OfficeAI.Core.Pane.PaneDock.Move(Current?._ctp, toRight, SetDock, GetDock);

            if (result == "left" || result == "right") OfficeAI.Core.Pane.PaneSupport.SavePaneSide(result);

            Log("move_pane", row =>
            {
                row["to"] = toRight ? "right" : "left";
                row["result"] = result;
                // RCW 的 GetType() 是 __ComObject：曾经靠它反射找 DockPosition，永远找不到，
                // 于是"不支持"是假结论。留证据，别让下一个人重犯（ADR-061）。
                row["pane_type"] = Current?._ctp?.GetType().FullName;
                row["side_now"] = PaneSide();
                try { row["restrict"] = Current?._ctp?.DockPositionRestrict.ToString(); }
                catch (Exception) { }
            });

            return result;
        }

        /// <summary>强类型写停靠（Core 里没有 Office PIA 的引用，只能由这里给）。</summary>
        private static void SetDock(object pane, int code) =>
            ((CustomTaskPane)pane).DockPosition = (MsoCTPDockPosition)code;

        /// <summary>强类型读停靠，判成败要用它，不能省。</summary>
        private static int GetDock(object pane) => (int)((CustomTaskPane)pane).DockPosition;

        internal static bool HidePane()
        {
            try
            {
                var ctp = Current?._ctp;
                if (ctp == null) return false;
                ctp.Visible = false;
                return true;
            }
            catch (Exception ex)
            {
                Error("hide_pane", ex);
                return false;
            }
        }

        internal static string PaneSide() => OfficeAI.Core.Pane.PaneDock.Side(Current?._ctp, GetDock);

        /// <summary>
        /// 面板真显示出来之后按偏好对一次侧。启动期它一直是收起的，那时设停靠会被宿主忽略
        /// （只有读回才看得出来，ADR-061 的同一课）；不支持就什么也不做。
        /// </summary>
        private static void AlignSideToPreference()
        {
            try
            {
                var want = PaneSupport.SavedPaneSide();
                if (string.Equals(PaneSide(), want, StringComparison.Ordinal)) return;

                MovePane(want == "right");
            }
            catch (Exception ex)
            {
                Error("align_side", ex);
            }
        }

        /// <summary>打开面板。已经有就直接显示；被宿主销毁过就重建。返回"面板现在可见吗"。</summary>
        internal bool ShowPane()
        {
            if (_ctp != null)
            {
                try
                {
                    _ctp.Visible = true;

                    // 设了不算数：读回来才是真的（同一个道理在停靠那边吃过亏，ADR-061）
                    var shown = _ctp.Visible;
                    Log("pane_shown", row =>
                    {
                        row["via"] = "existing";
                        row["visible"] = shown;
                    });
                    if (shown)
                    {
                        AlignSideToPreference();
                        return true;
                    }
                }
                catch (Exception ex)
                {
                    // 换文档窗口 / 用户点过 X，CTP 可能已经失效：丢掉重建，别一直往死对象里写
                    Error("show_pane_reuse", ex);
                    _ctp = null;
                }
            }

            CreatePane(true);

            var visible = false;
            try { visible = _ctp != null && _ctp.Visible; }
            catch (Exception) { }

            Log("pane_shown", row =>
            {
                row["via"] = "created";
                row["visible"] = visible;
            });

            if (visible) AlignSideToPreference();
            return visible;
        }

        /// <summary>
        /// 建面板。<paramref name="show"/> 决定建完显不显示：启动期按
        /// <see cref="PaneSupport.AutoOpenOnStart"/>（默认不显示），「打开面板」重建时为 true。
        /// </summary>
        private void CreatePane(bool show)
        {
            if (_factory == null)
            {
                Log("ctp_factory_null", null);
                return;
            }

            object parentWindow = null;
            try { parentWindow = _app.ActiveWindow; }
            catch (Exception) { }

            if (parentWindow == null)
            {
                // 没有文档窗口时建出来的 CTP 会挂在无效父窗口上（表现为"点了没反应"）
                Log("ctp_no_window", null);
                return;
            }

            try
            {
                _ctp = _factory.CreateCTP(typeof(WordPane).GUID.ToString("B"), "OfficeAI", parentWindow);
                _ctp.Width = 420;

                /* 启动期不显示（auto_open 默认关），但 CTP 照样建出来：
                 * 「打开面板」只需 Visible=true，不用走一次重建（ADR-064）。 */
                _ctp.Visible = show;

                // Word 的 CTP 在某些布局下创建后要再设一次 Width 才真生效
                _ctp.Width = 420;

                // 上次停在哪一侧，这次还用同一侧（PaneDock 会读回验证，宿主不支持就当没做）
                if (OfficeAI.Core.Pane.PaneSupport.SavedPaneSide() == "left") MovePane(false);

                Log("ctp_created", row =>
                {
                    row["visible"] = _ctp.Visible;
                    row["width"] = _ctp.Width;
                    row["control_clsid"] = typeof(WordPane).GUID.ToString("B");
                });
            }
            catch (Exception ex)
            {
                Error("create_pane", ex);
            }
        }

        private void PollDocument()
        {
            try
            {
                if (_app == null) return;

                var doc = _app.ActiveDocument;
                if (doc == null) return;

                var name = doc.Name;
                var mode = (int)doc.CompatibilityMode;
                var signature = name + "|" + mode;

                if (signature != _lastSignature)
                {
                    _lastSignature = signature;
                    Log("doc_context", row =>
                    {
                        row["name"] = name;
                        row["compatibility_mode"] = mode;
                        row["full_name"] = doc.FullName;
                    });

                    WordPane.Current?.Post(new System.Text.Json.Nodes.JsonObject
                    {
                        ["type"] = "doc_context",
                        ["name"] = name,
                        ["compatibility_mode"] = mode,
                    });
                }

                // 有文档窗口了才建面板（启动阶段 CreateCTP 会因父窗口无效失败）
                if (_ctp == null) CreatePane(OfficeAI.Core.Pane.PaneSupport.AutoOpenOnStart());
            }
            catch (COMException)
            {
                // 启动/关闭过程中没有文档属正常，不刷错误日志
            }
            catch (Exception ex)
            {
                Error("poll_document", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                if (_poll != null)
                {
                    _poll.Stop();
                    _poll.Dispose();
                    _poll = null;
                }

                if (_ctp != null)
                {
                    try { _ctp.Visible = false; } catch (Exception) { }
                    _ctp = null;
                }

                WordDiagEndpoint.Stop();

                // 编辑队列的锚点是写在文档里的书签：卸载时全撤掉，别留垃圾（ADR-052）
                WordEditQueue.ClearAll();
            }
            catch (Exception ex)
            {
                Error("on_disconnection", ex);
            }

            if (ReferenceEquals(Current, this)) Current = null;
            Log("on_disconnection", row => row["mode"] = RemoveMode.ToString());
        }

        /// <summary>
        /// 收起面板后唯一的重开入口（Word 没有 Excel 那样的 QUICK 访问工具栏按钮可用）。
        ///
        /// 与 Excel 的 Ribbon 保持同一处：**开始**选项卡（`TabHome`）里一个 `OfficeAI` 组、
        /// 一颗「打开面板」大按钮。`startFromScratch='false'` 是关键——否则会把 Word
        /// 自带的所有选项卡全拆掉，那才叫灾难。
        /// </summary>
        private const string RibbonXml =
            "<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>"
          + "<ribbon startFromScratch='false'><tabs><tab idMso='TabHome'>"
          + "<group id='officeaiGroup' label='OfficeAI'>"
          + "<button id='officeaiPane' label='打开面板' size='large' onAction='OnShowPane'"
          + " getImage='OnGetPaneImage'"
          + " screentip='打开 OfficeAI 面板'"
          + " supertip='面板被收起后，从这里重新打开（Ctrl 级入口只此一处，与 Excel 一致）'/>"
          + "</group></tab></tabs></ribbon></customUI>";

        public string GetCustomUI(string RibbonID)
        {
            // Word 真的来取 Ribbon XML 才算"按钮被加载了"——不能只看代码里写了这段字符串
            Log("ribbon_get_custom_ui", row => row["ribbon_id"] = RibbonID);
            return RibbonXml;
        }

        /// <summary>Ribbon 的「打开面板」。由 Word 通过 <see cref="IWordRibbonCallbacks"/> 的 IDispatch 调用。</summary>
        public void OnShowPane(IRibbonControl control)
        {
            try
            {
                var visible = Current?.ShowPane() ?? false;

                Log("ribbon_show_pane", row =>
                {
                    row["button"] = control?.Id;
                    row["visible"] = visible;
                });
            }
            catch (Exception ex)
            {
                // 回调里抛异常会让 Word 弹"宏/加载项错误"，用户看不懂，吞掉并留证
                Error("ribbon_show_pane", ex);
            }
        }

        /// <summary>
        /// 「打开面板」的图标：品牌标记（和页面左上角那个蓝方块同一份画法）。
        /// 没有它，Ribbon 上就是一块只有文字的空白按钮。
        /// 返回 IPictureDisp（COM 的图片类型）—— 不能返回 Bitmap，Word 认不出来。
        /// </summary>
        public object OnGetPaneImage(IRibbonControl control)
        {
            try
            {
                Log("ribbon_get_image", row => row["control"] = control?.Id);
                return OfficeAI.Core.Brand.BrandIcon.Picture(32);
            }
            catch (Exception ex)
            {
                // 画不出图标不该让按钮消失：吞掉，Word 会退化成只显示文字
                Error("ribbon_get_image", ex);
                return null;
            }
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }
        public void OnStartupComplete(ref Array custom)
        {
            Log("on_startup_complete", null);
        }

        public void OnBeginShutdown(ref Array custom)
        {
        }

        internal static void Log(string ev, Action<System.Text.Json.Nodes.JsonObject> fill) =>
            PaneLog.Write("word", "word-addin-probe.jsonl", ev, fill);

        internal static void Error(string where, Exception ex) =>
            PaneLog.Error("word", "word-addin-probe.jsonl", where, ex);
    }
}
