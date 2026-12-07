using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// xll 一加载就把 CTP 建好，但**默认不显示**（用户 2026-11-27 要求：打开 Excel 先看表格）。
    /// 要不要自动弹由 <c>users/pane-layout.json</c> 的 <c>auto_open</c> 决定，
    /// 界面 ⋯ 菜单里那颗开关读写它；无论开不开，Ribbon「打开面板」永远是硬入口。
    /// </summary>
    public class AddIn : IExcelAddIn
    {
        internal static CustomTaskPane Pane;

        private const int PaneWidth = 420;

        /// <summary>
        /// 重建次数上限。用户反复点按钮时，如果重建仍然打不开，就说明问题不在
        /// 「CTP 废了」这一层，继续重建只会一直造 WebView2，不如停下来留证据。
        /// </summary>
        private static int _rebuilds;

        private static Timer _retryTimer;
        private static int _retryCount;

        public void AutoOpen()
        {
            Diag.Write("auto_open", row => row["clr"] = Environment.Version.ToString());

            /* 对外接口先把端口开起来：命令行 / MCP 要靠它判断"加载项在不在"，
             * 而它不依赖窗口，越早越好。监听失败只记日志，不影响窗格。 */
            ExcelDiagEndpoint.Start();

            /* AutoOpen 这一刻 Excel 可能还没有活动窗口 —— 实测 parent_hwnd 拿到 0。
             * 此时 CreateCTP 会把窗格挂到一个不显示的宿主窗口上：CTP 自己的
             * Visible 读回来是 true、宽高也正常，但屏幕上根本没有，用户点一百次
             * 「打开面板」也看不见，且全程不报错。
             * 排到 Excel 空闲的宏里再建，那时窗口一定存在。 */
            ExcelAsyncUtil.QueueAsMacro(CreatePaneOnIdle);
        }

        private static void CreatePaneOnIdle()
        {
            try
            {
                if (Pane != null) return;

                // 启动那一刻按偏好决定显不显示：默认关，点了「打开面板」才出来（ADR-064）
                Pane = CreatePane("auto_open", OfficeAI.Core.Pane.PaneSupport.AutoOpenOnStart());
                if (Pane == null) ScheduleRetry();
            }
            catch (Exception ex)
            {
                Diag.Error("auto_create", ex);
            }
        }

        /// <summary>
        /// 窗口还没就绪时的兜底。Excel 冷启动时可能连工作簿都没有（`ActiveWindow` 为 null），
        /// 而 CTP 必须挂在窗口上，所以只能等——1 秒一次，最多 2 分钟，用户打开文件的
        /// 那几秒正好覆盖。
        /// <para>
        /// 不用 <c>QueueAsMacro</c> 连排：那会在同一轮空闲里瞬间烧完，等于没等。
        /// </para>
        /// </summary>
        private static void ScheduleRetry()
        {
            if (_retryTimer != null) return;

            _retryTimer = new Timer { Interval = 1000 };
            _retryTimer.Tick += (sender, args) =>
            {
                _retryCount++;

                if (Pane == null && _retryCount <= 120)
                {
                    Pane = CreatePane("retry", OfficeAI.Core.Pane.PaneSupport.AutoOpenOnStart());
                }

                if (Pane != null || _retryCount > 120)
                {
                    _retryTimer.Stop();
                    _retryTimer.Dispose();
                    _retryTimer = null;

                    Diag.Write("ctp_retry_stop", row =>
                    {
                        row["ok"] = Pane != null;
                        row["tries"] = _retryCount;
                    });
                }
            };

            _retryTimer.Start();
        }

        /// <summary>
        /// 建窗格。<paramref name="show"/> 决定建完是否显示：
        /// 启动期走偏好（默认 false），「打开面板」重建时必须 true——
        /// 否则重建出来的面板照样不显示，按钮就永远点不出来。
        ///
        /// <para>
        /// parent 显式传当前活动窗口：Excel-DNA 的 <c>CreateCustomTaskPane(type, title)</c>
        /// 内部传的是 <c>Type.Missing</c>，由 Excel 自己挑宿主窗口；挑中一个不显示的窗口时，
        /// <c>Visible = true</c> 会**静默失效**（不抛异常、读回来还是 true，就是看不见）。
        /// 显式给 ActiveWindow 才是能对着查的写法。
        /// </para>
        /// </summary>
        private static CustomTaskPane CreatePane(string tag, bool show)
        {
            try
            {
                object parent = Type.Missing;
                var hwnd = 0;

                try
                {
                    // ExcelDnaUtil.Application 的静态类型是 object：必须先转 dynamic 才能取属性。
                    dynamic app = ExcelDnaUtil.Application;
                    dynamic window = app.ActiveWindow;
                    if (window != null)
                    {
                        parent = window;
                        hwnd = Convert.ToInt32(window.Hwnd);
                    }
                }
                catch (Exception)
                {
                    // 极早期启动时可能还没有窗口：退回 Type.Missing，让 Excel 自己挑。
                }

                /* 拿不到活动窗口就**不要建**：Excel 会挑一个不显示的宿主窗口，
                 * 建出来的窗格永远看不见而且没有任何报错。
                 * 交给调用方（AutoOpen 的重试计时器 / ShowPane）等窗口就绪再来。 */
                if (parent == Type.Missing)
                {
                    // 重试期间不必每次都记 —— 2 分钟能写出 120 行噪音。
                    if (tag != "retry" || _retryCount <= 1 || _retryCount % 20 == 0)
                    {
                        Diag.Write("ctp_no_window", row => row["tag"] = tag);
                    }

                    return null;
                }

                var pane = CustomTaskPaneFactory.CreateCustomTaskPane(
                    typeof(PaneControl), "OfficeAI", parent);

                if (pane == null)
                {
                    // factory 拿不到时 Excel-DNA 也返回 null（它的注册被拦时走的就是这条）。
                    Diag.Write("ctp_null", row => row["tag"] = tag);
                    return null;
                }

                pane.Width = PaneWidth;

                /* 启动期不显示，但仍把 CTP 建出来：这样「打开面板」只需 Visible=true，
                 * 不用等一轮重建（也避开"没窗口时建出来的面板挂错宿主"那条坑）。
                 * 读回来记日志——设了不算数是本项目的老毛病。 */
                pane.Visible = show;

                // 上次放哪一侧，这次还放哪一侧。放到 CTP 建好之后做：
                // 建之前设停靠会被 CreateCustomTaskPane 的默认值覆盖掉。
                var savedSide = OfficeAI.Core.Pane.PaneSupport.SavedPaneSide();
                if (savedSide == "left") MovePane(false);

                Diag.Write("ctp_created", row =>
                {
                    row["tag"] = tag;
                    row["visible"] = pane.Visible;
                    row["width"] = pane.Width;
                    row["height"] = pane.Height;
                    row["parent_hwnd"] = hwnd;
                });

                return pane;
            }
            catch (Exception ex)
            {
                // 这里不能冒出去，否则 xll 加载直接失败。
                Diag.Error("ctp_create", ex);
                return null;
            }
        }

        /// <summary>
        /// 面板左右停靠（界面右上角那颗按钮）。**返回读回来的实际位置**——
        /// 宿主不支持时会静默忽略，只有再读一次才看得见。同时记住偏好，下次开面板用同一侧。
        /// </summary>
        internal static string MovePane(bool toRight)
        {
            var result = OfficeAI.Core.Pane.PaneDock.Move(Pane, toRight, SetDock, GetDock);

            if (result == "left" || result == "right")
            {
                OfficeAI.Core.Pane.PaneSupport.SavePaneSide(result);
            }

            Diag.Write("move_pane", row =>
            {
                row["to"] = toRight ? "right" : "left";
                row["result"] = result;
                // 曾经的"永远是 unsupported"就是这里看不见类型造成的：RCW 是 __ComObject。
                // 留一行证据，下次再怀疑"宿主不支持"时先看它。
                row["pane_type"] = Pane?.GetType().FullName;
                row["side_now"] = PaneSide();
            });

            return result;
        }

        /// <summary>强类型写停靠（Core 里没有 Excel-DNA 的引用，只能由这里给）。</summary>
        private static void SetDock(object pane, int code) =>
            ((CustomTaskPane)pane).DockPosition = (MsoCTPDockPosition)code;

        /// <summary>强类型读停靠，判成败要用它，不能省。</summary>
        private static int GetDock(object pane) => (int)((CustomTaskPane)pane).DockPosition;

        /// <summary>收起面板（Ribbon 的「打开面板」再点出来）。</summary>
        internal static bool HidePane()
        {
            try
            {
                if (Pane == null) return false;
                Pane.Visible = false;
                return true;
            }
            catch (Exception ex)
            {
                Diag.Error("hide_pane", ex);
                return false;
            }
        }

        internal static string PaneSide() => OfficeAI.Core.Pane.PaneDock.Side(Pane, GetDock);

        /// <summary>
        /// 面板可见后按偏好对一次侧。启动期不可见，<c>DockPosition</c> 设了也会被宿主忽略，
        /// 只有真的显示出来再读回才对得上（ADR-064）；不支持就什么也不做。
        /// </summary>
        private static void AlignSideToPreference()
        {
            try
            {
                var want = OfficeAI.Core.Pane.PaneSupport.SavedPaneSide();
                if (string.Equals(PaneSide(), want, StringComparison.Ordinal)) return;

                MovePane(want == "right");
            }
            catch (Exception ex)
            {
                Diag.Error("align_side", ex);
            }
        }

        internal static void ShowPane()
        {
            try
            {
                var pane = Pane;

                if (pane != null)
                {
                    var wasVisible = pane.Visible;
                    pane.Visible = true;

                    // 关键判据都记下来：出问题时一眼能看出是"挂错窗口"还是"对象废了"。
                    var ctpHwnd = 0;
                    try
                    {
                        dynamic host = pane.Window;
                        if (host != null) ctpHwnd = Convert.ToInt32(host.Hwnd);
                    }
                    catch (Exception)
                    {
                        // 宿主窗口已经没了的话，这里就会抛 —— 本身就是证据。
                    }

                    var activeHwnd = 0;
                    try
                    {
                        dynamic app = ExcelDnaUtil.Application;
                        dynamic window = app.ActiveWindow;
                        if (window != null) activeHwnd = Convert.ToInt32(window.Hwnd);
                    }
                    catch (Exception)
                    {
                    }

                    var visibleAfter = pane.Visible;
                    var width = pane.Width;
                    var height = pane.Height;

                    Diag.Write("pane_shown", row =>
                    {
                        row["was_visible"] = wasVisible;
                        row["visible_after"] = visibleAfter;
                        row["width"] = width;
                        row["height"] = height;
                        row["ctp_window_hwnd"] = ctpHwnd;
                        row["active_hwnd"] = activeHwnd;
                        row["rebuilds"] = _rebuilds;
                    });

                    /* 用户点了「打开面板」，但**只有真的打不开**才值得重建：
                     *   a) CTP 挂在另一个窗口上（和 ActiveWindow 的 HWND 不一致）
                     *   b) 设完读回来还是 false，或者尺寸归零
                     * 满足这两条说明 Excel 已经把窗格从宿主窗口上摘掉了，重复设 Visible
                     * 一辈子也没用，只能重建。
                     *
                     * 刻意**不**把「设之前就已经是 true」当判据：面板正常显示时用户
                     * 点一下按钮也会命中，那会把好面板拆了重造（闪一下 + WebView2 重开）。
                     * 「被关掉再点开」那种情况 wasVisible 本来就是 false，直接设回去就行。 */
                    var wrongWindow = ctpHwnd != 0 && activeHwnd != 0 && ctpHwnd != activeHwnd;
                    var broken = !visibleAfter || width <= 0 || height <= 0;

                    if (!wrongWindow && !broken)
                    {
                        /* 面板这次才真正显出来：启动期它一直是收起的，那时设停靠会静默失效，
                         * 所以偏好要在这里补一次（ADR-064）。 */
                        AlignSideToPreference();
                        return;
                    }

                    if (_rebuilds >= 5)
                    {
                        Diag.Write("pane_rebuild_giveup", row => row["rebuilds"] = _rebuilds);
                        return;
                    }

                    _rebuilds++;
                    try
                    {
                        pane.Delete();
                    }
                    catch (Exception ex)
                    {
                        Diag.Error("ctp_delete", ex);
                    }
                }

                Pane = CreatePane("recreate", true);
            }
            catch (Exception ex)
            {
                Diag.Error("show_pane", ex);
            }
        }

        public void AutoClose()
        {
            Diag.Write("auto_close", null);
            ExcelDiagEndpoint.Stop();
        }
    }

    /// <summary>Home 选项卡上的最小 Ribbon：一个按钮，点开面板。</summary>
    public class Ribbon : ExcelRibbon
    {
        public override string GetCustomUI(string RibbonID)
        {
            // Excel 真的来取 Ribbon XML 才说明按钮被加载了 —— 不能只看代码里写了 XML。
            Diag.Write("ribbon_get_custom_ui", row => row["ribbon_id"] = RibbonID);
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>"
                 + "<ribbon startFromScratch='false'><tabs><tab idMso='TabHome'>"
                 + "<group id='officeaiGroup' label='OfficeAI'>"
                 + "<button id='officeaiPane' label='打开面板' size='large' onAction='OnShowPane'"
                 + " getImage='GetPaneImage'/>"
                 + "</group></tab></tabs></ribbon></customUI>";
        }

        public void OnShowPane(IRibbonControl control)
        {
            AddIn.ShowPane();
        }

        /// <summary>按钮图标：品牌标记，画法与页面 <c>.panel-mark</c> 同一份（Word 侧共用）。</summary>
        public object GetPaneImage(IRibbonControl control)
        {
            try
            {
                Diag.Write("ribbon_get_image", row => row["control"] = control?.Id);
                return OfficeAI.Core.Brand.BrandIcon.Picture(32);
            }
            catch (Exception ex)
            {
                // 画不出图标不该让按钮消失：Excel 会退化成只显示文字
                Diag.Error("ribbon_get_image", ex);
                return null;
            }
        }
    }
}
