using System;
using System.Collections.Generic;
using System.Globalization;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Text.Json.Nodes;
using ExcelDna.Integration;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Core;
using OfficeAI.Core.Chat;
using OfficeAI.Core.Model;
using OfficeAI.Core.Pane;
using OfficeAI.Core.Skills;

namespace OfficeAI.ExcelAddIn
{
    [ComVisible(true)]
    public interface IPaneControl
    {
    }

    /// <summary>
    /// CTP 的 ActiveX 宿主控件。net472 也会走这一段，但 .NET 6+ 才强制需要
    /// [ComDefaultInterface]——统一写上，两个运行时都安全（探针里已验证）。
    /// </summary>
    [ComVisible(true)]
    [ComDefaultInterface(typeof(IPaneControl))]
    public class PaneControl : UserControl, IPaneControl
    {
        internal static PaneControl Current;

        private readonly WebView2 _web;
        private SynchronizationContext _ui;
        private int _errorShown;

        /// <summary>
        /// 看门狗：Office 那行「OfficeAI　⌄　✕」标题栏的收放（见 <see cref="PaneChrome"/>）。
        /// Excel 换侧/改宽/DPI 变化会把它重新摆出来，所以每 700ms 对一次状态。
        /// </summary>
        private System.Windows.Forms.Timer _chrome;

        /// <summary>上一次的结论，只在变化时落日志。</summary>
        private string _chromeState;

        public PaneControl()
        {
            Current = this;
            Size = new Size(420, 640);
            BackColor = Color.White;
            _web = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_web);
            _web.WebMessageReceived += OnWebMessage;
            Load += OnLoad;
        }

        /// <summary>
        /// 面板被重建时旧控件必须真释放：WebView2 不 Dispose 会一直占着
        /// <c>%LOCALAPPDATA%\OfficeAI.ExcelAddIn\wv2</c> 和浏览器进程，
        /// 用户反复点「打开面板」就越堆越多。
        /// </summary>
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (ReferenceEquals(Current, this)) Current = null;

                StopChromeWatch();

                try
                {
                    _web.Dispose();
                }
                catch (Exception)
                {
                    // 已经释放过了，无所谓。
                }
            }

            base.Dispose(disposing);
        }

        /// <summary>
        /// 收掉 Office 自带的标题栏，让面板顶部只剩页面自己的那一行（与 Word 同一份逻辑）。
        /// 失败不抛：界面退回双行，功能不受影响。
        /// </summary>
        private void StartChromeWatch()
        {
            if (_chrome != null) return;

            _chrome = new System.Windows.Forms.Timer { Interval = 700 };
            _chrome.Tick += (sender, args) => SyncChrome();
            _chrome.Start();
            SyncChrome();
        }

        private void StopChromeWatch()
        {
            if (_chrome != null)
            {
                _chrome.Stop();
                _chrome.Dispose();
                _chrome = null;
            }

            // 销毁前把标题栏放回去：藏着的窗口留给 Excel 会让它按错误尺寸排下一次
            try
            {
                if (IsHandleCreated) PaneChrome.Restore(Handle);
            }
            catch (Exception)
            {
                // 窗格正在拆除时窗口可能已经没了
            }
        }

        private void SyncChrome()
        {
            try
            {
                if (!IsHandleCreated) return;

                var state = PaneChrome.Apply(Handle, out var detail);
                if (string.Equals(state, _chromeState, StringComparison.Ordinal)) return;

                _chromeState = state;
                Diag.Write("pane_chrome", row =>
                {
                    row["state"] = state;
                    row["detail"] = detail;
                });
            }
            catch (Exception ex)
            {
                Diag.Error("pane_chrome", ex);
            }
        }

        private async void OnLoad(object sender, EventArgs args)
        {
            _ui = SynchronizationContext.Current;

            // 先把 Office 那行标题栏收掉再开始加载页面：晚一步用户就会看到两行 "OfficeAI"
            StartChromeWatch();

            try
            {
                // WebView2 的缓存也留在包内（users\wv2）：整个项目目录拷走就把状态一起带走，
                // 不在 %LOCALAPPDATA% 里留几十 MB 的残渣。
                var udf = Path.Combine(AppPaths.DataDir, "wv2");
                Directory.CreateDirectory(udf);

                _web.CreationProperties = new CoreWebView2CreationProperties { UserDataFolder = udf };
                await _web.EnsureCoreWebView2Async();

                var core = _web.CoreWebView2;
                core.NavigationCompleted += (s, e) => Diag.Write("navigation_completed", row =>
                {
                    row["is_success"] = e.IsSuccess;
                    row["status"] = e.WebErrorStatus.ToString();
                });

                var webDir = PaneSupport.FindWebDir();
                core.SetVirtualHostNameToFolderMapping(
                    "appassets.local", webDir, CoreWebView2HostResourceAccessKind.Allow);

                Diag.Write("webview2_ready", row =>
                {
                    row["host"] = "appassets.local";
                    row["web_dir"] = webDir;
                    row["runtime_version"] = core.Environment.BrowserVersionString;
                });

                core.Navigate(PageUrl());
            }
            catch (Exception ex)
            {
                Diag.Error("webview2_init", ex);
            }
        }

        /// <summary>
        /// 把工具调用 marshal 回 Excel 主线程。ChatRunner 在 <c>await</c> 之后可能已经在线程池上，
        /// 而 Excel 的 COM 对象是 STA，跨线程摸它会直接抛异常（D7）。
        /// 这里不做"能不能执行"的判断——那是工具自己的失败语义（回 need_confirm / invalid_range 给模型）。
        /// </summary>
        private ToolEnvelope OnExcelThread(ToolCall call)
        {
            if (InvokeRequired)
            {
                return (ToolEnvelope)Invoke(new Func<ToolEnvelope>(() => ExcelTools.Execute(call)));
            }

            return ExcelTools.Execute(call);
        }

        /// <summary>
        /// 对话主流程：冻结选区 → agent 循环 → 写日志 → 记历史。
        ///
        /// 窗格消息和 <c>POST /chat</c> 都走它：两条入口必须是同一段代码，
        /// 否则"脚本验过的"和"用户用的"会慢慢变成两个东西。
        ///
        /// 参数里那三个委托都是为了这件事：COM 是 STA，
        /// <paramref name="runOnExcel"/> 负责把"冻结/解冻选区"送回主线程，
        /// <paramref name="onExcelThread"/> 负责工具调用。窗格路径传的是"就地执行"，
        /// HTTP 路径传的是 <see cref="ExcelThread.Run{T}"/>——**不能反过来**：
        /// 窗格本来就在 UI 线程，用 QueueAsMacro 再 Wait 会自己等自己。
        /// </summary>
        /// <summary>
        /// 当前工作簿的身份键（ADR-048）。未保存时 COM 给的是 `Book1`，没有目录——
        /// 它就是这个工作簿在本次会话里的名字，用它当键；另存为后靠 <see cref="TakeDocKey"/> 迁移。
        /// **必须在 Excel 主线程调用。**
        /// </summary>
        private static string CurrentDocKey()
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic book = app.ActiveWorkbook;
                if (book == null) return null;

                var full = Convert.ToString(book.FullName, CultureInfo.InvariantCulture);
                return string.IsNullOrWhiteSpace(full) ? null : full;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static string _lastDocKey;

        /// <summary>
        /// 取当前文档键，并处理"未保存 → 另存为"：旧键不是绝对路径、新键是，
        /// 说明这次保存给了它真身份，把临时会话搬到新路径下（目标已有则合并）。
        /// **必须在 Excel 主线程调用。**
        /// </summary>
        private static string TakeDocKey()
        {
            var current = CurrentDocKey();
            var previous = _lastDocKey;
            _lastDocKey = current;

            if (previous != null && current != null
                && !string.Equals(previous, current, StringComparison.OrdinalIgnoreCase)
                && !Path.IsPathRooted(previous) && Path.IsPathRooted(current))
            {
                PaneSupport.RebindHistory(previous, current);
            }

            return current;
        }

        /// <summary>面板消息可能在后台线程到达；读 <c>ActiveWorkbook</c> 必须回 UI 线程。</summary>
        internal static string SafeTakeDocKey()
        {
            var pane = Current;
            if (pane == null || !pane.InvokeRequired) return TakeDocKey();
            return (string)pane.Invoke(new Func<string>(TakeDocKey));
        }

        internal static async Task<JsonObject> RunChatCoreAsync(
            string text,
            string context,
            Func<ToolCall, ToolEnvelope> onExcelThread,
            Action<Action> runOnExcel,
            bool regen = false,
            string userMeta = null)
        {
            /* 选区在发送这一刻钉住：模型跑的时候用户点了别处，
             * 后面 read_selection 也不会漂到新位置去。 */
            runOnExcel(() => ExcelTools.FreezeSelection());

            // 会话跟着工作簿走（ADR-048）：发送这一刻就定下是哪个簿，整轮都用它，
            // 免得中途切换工作簿把回答写进另一个簿的会话。
            string docKey = null;
            runOnExcel(() => docKey = TakeDocKey());

            /* 「重新生成」：先把上一对问答删掉再跑（ADR-054）。删在加载历史**之前**，
             * 否则模型这一轮还会看到那条被替换掉的回答。 */
            if (regen) PaneSupport.DropLastTurn(docKey);

            JsonObject chat;
            try
            {
                chat = await ChatProbe.RunChatAsync(
                    text, PaneSupport.LoadHistory(docKey, ConversationStore.PromptTurns), context, onExcelThread,
                    onStep: step =>
                    {
                        /* 步骤实时推给页面：它先画成「处理中…」，执行完再换勾/叉。
                         * 不走流式——我们不是流式协议，但"每一步做完立刻看得见"是能做到的。 */
                        var pane = Current;
                        pane?.Post(new JsonObject
                        {
                            ["type"] = "step",
                            ["step"] = PaneSupport.StepJson(step),
                        });

                        return Task.CompletedTask;
                    });
            }
            finally
            {
                runOnExcel(() => ExcelTools.ClearFrozenSelection());
            }

            var ok = chat["ok"]?.GetValue<bool>() == true;
            var replyText = chat["reply"]?.GetValue<string>() ?? string.Empty;

            Diag.Write("chat_reply", row =>
            {
                row["ok"] = ok;
                row["tool_calls"] = chat["tool_calls"]?.DeepClone();
                row["steps"] = chat["steps"]?.DeepClone();
                row["elapsed_ms"] = chat["elapsed_ms"]?.DeepClone();
                row["model_ms"] = chat["model_ms"]?.DeepClone();
                row["tool_ms"] = chat["tool_ms"]?.DeepClone();
                row["cache_hit_tokens"] = chat["cache_hit_tokens"]?.DeepClone();
                row["cache_miss_tokens"] = chat["cache_miss_tokens"]?.DeepClone();
                // 步骤轨迹与用量也落日志：验收脚本靠它核对"界面显示的 N 个步骤"是不是真跑过 N 次
                row["trace_count"] = chat["trace"] is JsonArray trace ? trace.Count : 0;
                row["prompt_tokens"] = chat["prompt_tokens"]?.DeepClone();
                row["completion_tokens"] = chat["completion_tokens"]?.DeepClone();
                row["text"] = replyText.Length > 200 ? replyText.Substring(0, 200) : replyText;
            });

            /* 回退点（ADR-054）：先数「这一轮是第几个 assistant」，再写历史——
             * 写完之后再数会多算 1，按钮就挂到上一条气泡上去了。
             * Excel 的退法是 journal 倒序快照回写，不需要指纹（快照本身就是精确内容）。 */
            var turn = PaneSupport.NextAssistantIndex(docKey);
            var rollback = ok
                ? PaneSupport.RememberRollback(
                    docKey, turn, "excel", chat["write_batches"] as JsonArray ?? new JsonArray(), 0, null)
                : null;

            if (ok) PaneSupport.AppendHistory(docKey, text, replyText, userMeta);

            chat["ok"] = ok;
            chat["reply"] = replyText;
            if (rollback is not null) chat["rollback"] = rollback;
            return chat;
        }

        /// <summary>
        /// 给 <c>POST /chat</c> 的入口：HTTP 连接线程阻塞等结果，COM 调用一律排队到 Excel 主线程。
        /// 存在理由：没有它就只能靠人点界面跑一次任务，"步数有没有降"没法自己验。
        /// </summary>
        internal static JsonObject RunChatForBridge(string text) =>
            RunChatCoreAsync(
                    text,
                    ExcelThread.Run(() => BuildContext()),
                    call => ExcelThread.Run(() => ExcelTools.Execute(call)),
                    work => ExcelThread.Run(() =>
                    {
                        work();
                        return 0;
                    }))
                .GetAwaiter()
                .GetResult();

        /// <summary>
        /// 直接跑一次工具并压成紧凑 JSON。**同步**——工具本身是 COM 调用，这里就在主线程。
        /// 只给诊断用：让验收脚本能拿工具的原始 detail 去和 COM 独立读回的值对账。
        /// </summary>
        /// <summary>
        /// 加载哪个页面。默认是**对话页**（用户真正用的那个）；验收脚本把
        /// <c>OFFICEAI_PAGE=probe</c> 设上，就回到探针页跑自动化判据。
        /// `?r=ticks` 是必需的：静态文件走 no-store，但 WebView2 仍可能复用旧文档。
        /// </summary>
        private static string PageUrl()
        {
            var page = Environment.GetEnvironmentVariable("OFFICEAI_PAGE");
            var isProbe = string.Equals(page, "probe", StringComparison.OrdinalIgnoreCase);

            var url = "https://appassets.local/" + (isProbe ? "index.html" : "app.html");
            var query = "r=" + DateTime.UtcNow.Ticks;

            var autotest = Environment.GetEnvironmentVariable("OFFICEAI_AUTOTEST");
            if (!isProbe && !string.IsNullOrWhiteSpace(autotest))
            {
                query = "autotest=" + Uri.EscapeDataString(autotest) + "&" + query;
            }

            // 调试用：让页面直接开到某个界面（目前只有 model = 模型与接口）。
            // 模态框是浮层，截不到它就没法确认样式；靠人点又没法自动化。
            var ui = Environment.GetEnvironmentVariable("OFFICEAI_UI");
            if (!isProbe && !string.IsNullOrWhiteSpace(ui))
            {
                query = "ui=" + Uri.EscapeDataString(ui) + "&" + query;
            }

            return url + "?" + query;
        }

        /// <summary>
        /// 拼给模型的现场信息：**先现场，再附件**。
        ///
        /// 现场这一段以前是缺的：提示词里写着"见下面的当前上下文"，实际只有附件清单。
        /// 模型开局根本不知道用户开着哪张表、选中了什么，只能先 list_sheets 再 read_range
        /// ——这就是"40 步里一半在读表"的直接原因之一。
        ///
        /// 这里只给**一行**（活动表 + 尺寸 + 选区），成本一次 COM 调用；
        /// 要看全簿的表清单和表头让模型自己调 get_workbook_context，别每轮都替它算。
        /// </summary>
        internal static string BuildContext(string scopeAddress = null)
        {
            var parts = new List<string>();
            var scene = SceneContext(scopeAddress);
            if (scene is not null) parts.Add(scene);

            var files = AttachmentContext();
            if (files is not null) parts.Add(files);

            return parts.Count == 0 ? null : string.Join("\n\n", parts);
        }

        private static string SceneContext(string scopeAddress = null)
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic sheet = app.ActiveSheet;
                if (sheet is null) return null;

                var text = new System.Text.StringBuilder();
                text.AppendLine("## 当前现场");

                dynamic used = sheet.UsedRange;
                var rows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
                var cols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);
                var address = ExcelTools.Str(used.Address).Replace("$", string.Empty);

                text.AppendLine("活动工作表：" + ExcelTools.Str(sheet.Name)
                    + "（已用区域 " + address + "，" + rows + " 行 × " + cols + " 列）");

                try
                {
                    /* 「重新生成」复用上一轮那一刻的选区（ADR-054）：
                     * 那时用户选的可能是别处，重读当前选区会让模型对着另一块回答。 */
                    if (!string.IsNullOrWhiteSpace(scopeAddress))
                    {
                        text.AppendLine("当前选区：" + scopeAddress);
                    }
                    else
                    {
                        dynamic selection = app.Selection;
                        if (selection is not null)
                        {
                            var picked = ExcelTools.Str(selection.Address).Replace("$", string.Empty);
                            if (picked.Length > 0) text.AppendLine("当前选区：" + picked);
                        }
                    }
                }
                catch (Exception)
                {
                    // 选中图表/形状时没有 Address，算"没有选区"
                }

                text.Append("用户说「这个表 / 这张表」就是上面这张；要看整个工作簿有哪些表、表头是什么，调 get_workbook_context。");
                return text.ToString();
            }
            catch (Exception ex)
            {
                Diag.Error("scene_context", ex);
                return null;
            }
        }

        /// <summary>附件段从 Core/Attachments 出，Word 侧调的是同一个方法（ADR-051）。</summary>
        private static string AttachmentContext() => ExcelTools.Files.Context();

        /// <summary>
        /// 内置技能 + `users/skills/` 里的文件技能。
        ///
        /// 内置这份是 **Excel 话术**（讲表、讲列、讲公式），Word 那份讲段落与样式——所以内置
        /// 由宿主给；扫描目录、解析 front matter、坏文件跳过这些逻辑在 <see cref="PaneSupport"/>，
        /// 两个宿主共用一份。
        /// </summary>
        internal static JsonArray BuildSkills() => PaneSupport.BuildSkills(new[]
        {
            new PaneSupport.BuiltinSkill("check", "表格体检",
                "检查当前工作表有没有问题：公式错误、残留占位符（待定/TBD/???）、格式不统一、列宽不够。"
                + "先只列出问题清单和位置，不要改。"),
            new PaneSupport.BuiltinSkill("summary", "生成汇总表",
                "把当前工作表的数据汇总成一张新表：按（这里填分组依据，比如「项目」）分组求和。"
                + "先读表看清列名和数据类型，再新建工作表写进去。"),
            new PaneSupport.BuiltinSkill("format", "统一格式",
                "把当前选区整理成统一格式：表头加粗、数字保留两位小数、列宽调到合适、去掉多余空行。"
                + "改完用 check_workbook 检查一遍。"),
            new PaneSupport.BuiltinSkill("formula", "补公式",
                "把选中的区域按已有规律补成公式（不要写死数值）。先看两行确认规律，再批量写。"),
            new PaneSupport.BuiltinSkill("explain", "解释这张表",
                "用三句话说清这张表在记什么：每列是什么含义、数据粒度、有没有明显异常。不要改任何东西。"),
        });

        private static string ReadActiveA1() => ReadCell("A1");

        private static string ReadCell(string address)
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic sheet = app.ActiveSheet;
                return ExcelTools.Str(sheet.Range[address].Value2);
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }

        private static JsonObject RunTool(string name, string argsJson)
        {
            var envelope = ExcelTools.Execute(new ToolCall("probe-" + name, name, argsJson));
            var node = new JsonObject { ["ok"] = envelope.Ok };

            if (envelope.Ok)
            {
                node["detail"] = envelope.Detail?.DeepClone();
            }
            else
            {
                node["code"] = envelope.Code;
                node["message"] = envelope.Message;
                // 失败也要带 detail：need_fix 的具体原因在 detail.failures 里
                if (envelope.Detail != null) node["detail"] = envelope.Detail.DeepClone();
            }

            return node;
        }

        private void Post(JsonObject msg)
        {
            var json = msg.ToJsonString(OfficeAI.Core.CoreJson.Options);
            Action send = () =>
            {
                try
                {
                    var core = _web.CoreWebView2;
                    if (core == null) return;
                    core.PostWebMessageAsJson(json);
                }
                catch (Exception ex)
                {
                    Diag.Error("post_webmessage", ex);
                }
            };

            try
            {
                if (_ui != null) _ui.Post(_ => send(), null);
                else if (IsHandleCreated) BeginInvoke(send);
                else send();
            }
            catch (Exception ex)
            {
                Diag.Error("post_dispatch", ex);
            }
        }

        /// <summary>
        /// 诊断端点用：把一段 JSON 当作**页面发来的 WebMessage** 注入（ADR-054 收尾）。
        /// 与 Word 侧同一份做法：执行页面里那句 <c>window.chrome.webview.postMessage(...)</c>，
        /// 不绕开 <see cref="OnWebMessage"/>、不另写分支实现。
        /// </summary>
        internal static bool InjectWebMessage(string json)
        {
            var pane = Current;
            if (pane == null || string.IsNullOrWhiteSpace(json)) return false;

            var script = "window.chrome.webview.postMessage(" + json + ");";
            Action send = () =>
            {
                try
                {
                    var core = pane._web.CoreWebView2;
                    if (core == null) return;
                    _ = core.ExecuteScriptAsync(script);
                }
                catch (Exception ex)
                {
                    Diag.Error("inject_webmessage", ex);
                }
            };

            try
            {
                if (pane._ui != null) { pane._ui.Post(_ => send(), null); return true; }
                if (pane.IsHandleCreated) { pane.BeginInvoke(send); return true; }
                return false;
            }
            catch (Exception ex)
            {
                Diag.Error("inject_dispatch", ex);
                return false;
            }
        }

        private async void OnWebMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            JsonObject msg;
            string type;
            try
            {
                msg = JsonNode.Parse(e.WebMessageAsJson) as JsonObject;
                type = msg?["type"]?.GetValue<string>() ?? string.Empty;
            }
            catch (Exception ex)
            {
                Diag.Error("bad_webmessage", ex);
                return;
            }

            try
            {
                switch (type)
                {
                    case "page_ready":
                        Diag.Write("page_ready", row =>
                        {
                            row["href"] = msg["href"]?.GetValue<string>();
                            row["ready_state"] = msg["ready_state"]?.GetValue<string>();
                        });
                        Post(new JsonObject
                        {
                            ["type"] = "host_hello",
                            ["host"] = "excel",
                            ["tfm"] = "net472",
                            // 面板当前停靠：界面据此把按钮提示写成"移到左侧 / 移到右侧"
                            ["pane_side"] = AddIn.PaneSide(),
                            // 启动行为（ADR-064）：页面照这份真值显示开关，不在 HTML 里写死
                            ["auto_open"] = PaneSupport.AutoOpenOnStart(),
                        });
                        break;

                    case "chat":
                        {
                            // 用户真正用的那条路：一句话进 → agent 循环（读表/改表）→ 一句话出
                            var text = msg["text"]?.GetValue<string>() ?? string.Empty;
                            if (string.IsNullOrWhiteSpace(text)) break;

                            /* 重新生成（ADR-054）：沿用发出那一刻的选区，重读当前选区会让
                             * 模型对着另一块区域回答——"再答一次"和"再问一遍"是两件事。 */
                            var regen = msg["regen"]?.GetValue<bool>() == true;
                            var scope = msg["scope"] as JsonObject;
                            var scopeAddress = scope?["a1"]?.GetValue<string>();

                            /* 发出那一刻的选区/附件快照（ADR-054）：只进历史文件给气泡回显，
                             * 不进 context——模型上下文另有 BuildContext 一条路，别混。 */
                            var userMeta = msg["meta"] is JsonObject meta ? meta.ToJsonString() : null;

                            var chat = await RunChatCoreAsync(
                                text,
                                BuildContext(regen ? scopeAddress : null),
                                OnExcelThread,
                                work => work(),
                                regen,
                                userMeta);
                            var ok = chat["ok"]?.GetValue<bool>() == true;
                            var replyText = chat["reply"]?.GetValue<string>() ?? string.Empty;

                            Post(new JsonObject
                            {
                                ["type"] = ok ? "chat_reply" : "error",
                                ["text"] = replyText,
                                ["message"] = ok
                                    ? replyText
                                    : (chat["error"]?.GetValue<string>() ?? replyText ?? "模型调用失败"),
                                ["tool_calls"] = chat["tool_calls"]?.DeepClone(),
                                ["steps"] = chat["steps"]?.DeepClone(),
                                // 步骤轨迹 + token 用量：界面右上角的「已完成 · N 个步骤」与 ↑↓ chip
                                ["trace"] = chat["trace"]?.DeepClone(),
                                ["prompt_tokens"] = chat["prompt_tokens"]?.DeepClone(),
                                ["completion_tokens"] = chat["completion_tokens"]?.DeepClone(),
                                // 「已应用 N 项修改 [撤销]」：哪几批落了盘、改了几项、快照是否被截断
                                ["write_batches"] = chat["write_batches"]?.DeepClone(),
                                ["applied_ops"] = chat["applied_ops"]?.DeepClone(),
                                ["overwrote"] = chat["overwrote"]?.DeepClone(),
                                ["undo_truncated"] = chat["undo_truncated"]?.DeepClone(),
                                // 截断警告（ADR-054 收尾）：页面据此弹「采用 / 放弃」卡片
                                ["warnings"] = chat["warnings"]?.DeepClone(),
                                // 消息工具栏的「回滚」凭据（ADR-054）：有可退的改动才带
                                ["rollback"] = chat["rollback"]?.DeepClone(),
                                ["out_of_steps"] = chat["out_of_steps"]?.DeepClone(),
                                ["elapsed_ms"] = chat["elapsed_ms"]?.DeepClone(),
                                ["model_ms"] = chat["model_ms"]?.DeepClone(),
                                ["tool_ms"] = chat["tool_ms"]?.DeepClone(),
                            });
                            break;
                        }

                    case "model_get":
                        Post(PaneSupport.BuildModelPayload());
                        break;

                    case "attach":
                        {
                            var name = msg["name"]?.GetValue<string>() ?? "未命名";
                            var content = msg["text"]?.GetValue<string>() ?? string.Empty;

                            /* 上限卡在 500k 字符：WebMessage 要把它 JSON 序列化后整段搬过来，
                             * 再大就明显卡顿。而 read_attachment 本来就是分页读的，
                             * 真需要更多内容，让用户截取需要的那段比传 10MB 更实用。 */
                            if (content.Length > Attachments.MaxWireChars)
                            {
                                Post(new JsonObject
                                {
                                    ["type"] = "attach_error",
                                    ["name"] = name,
                                    ["message"] = $"「{name}」太长（{content.Length} 字符），上限 {Attachments.MaxWireChars}。"
                                        + "先截取需要的那一段再附加。",
                                });
                                break;
                            }

                            var saved = ExcelTools.Files.Save(name, content);

                            Diag.Write("attach_saved", row =>
                            {
                                row["id"] = saved.Id;
                                row["name"] = saved.Name;
                                row["chars"] = saved.Chars;
                            });

                            Post(new JsonObject
                            {
                                ["type"] = "attach_ok",
                                ["id"] = saved.Id,
                                ["name"] = saved.Name,
                                ["chars"] = saved.Chars,
                                ["count"] = ExcelTools.Files.List().Count,
                                ["item"] = saved.ToJson(),
                            });
                            break;
                        }

                    case "attach_clear":
                        ExcelTools.Files.Clear();
                        Diag.Write("attach_clear", null);
                        Post(new JsonObject { ["type"] = "attach_cleared" });
                        break;

                    /* 附件 chip 上的 ×：真删落盘文件（Core/Attachments.Remove），
                     * 否则界面说不显示了、系统提示的附件清单里还列着，模型照样去读。 */
                    case "attach_remove":
                        {
                            var id = msg["id"]?.GetValue<string>() ?? string.Empty;
                            var removed = ExcelTools.Files.Remove(id);
                            Post(new JsonObject
                            {
                                ["type"] = "attach_removed",
                                ["id"] = id,
                                ["ok"] = removed,
                                ["count"] = ExcelTools.Files.List().Count,
                            });
                            break;
                        }

                    case "attach_list":
                        Post(new JsonObject
                        {
                            ["type"] = "attachments",
                            ["items"] = ExcelTools.Files.ToJsonArray(),
                        });
                        break;

                    /* 选区 chip 的数据（ADR-051）。页面低频轮询，不在模型跑的时候拉：
                     * 那时选区已经被 FreezeSelection 钉住，屏幕上的 chip 也不该跟着用户乱点变。
                     * 只读 COM，不激活任何单元格——「不抢用户选区」这条一直有效。 */
                    case "selection_get":
                        {
                            var payload = ExcelTools.DescribeSelection();
                            payload["type"] = "selection";
                            Post(payload);
                            break;
                        }

                    /* 答复里点了位置引用：跳过去。**不回包**——导航没有界面状态要更新，
                     * 多发一条消息只会让前端多写一个空分支。失败进日志。 */
                    case "goto":
                        {
                            var target = msg["address"]?.ToString();
                            /* 不加 Task.Run：这段跑在 WebMessage 回调里，本来就在 Excel 主线程。
                             * COM 是 STA，丢去线程池会直接 RPC_E_WRONG_THREAD。 */
                            var nav = ExcelTools.NavigateTo(target);

                            Diag.Write("pane_goto", row =>
                            {
                                row["address"] = target;
                                row["result"] = nav;
                            });

                            break;
                        }

                    case "skill_import":
                        {
                            var fileName = msg["name"]?.ToString();
                            var content = msg["text"]?.ToString();

                            var imported = SkillStore.Import(AppPaths.DataDir, fileName, content);

                            Diag.Write("skill_import", row =>
                            {
                                row["ok"] = imported.Ok;
                                row["name"] = imported.Name;
                                row["file"] = imported.Path;
                            });

                            Post(new JsonObject
                            {
                                ["type"] = "skill_imported",
                                ["ok"] = imported.Ok,
                                ["name"] = imported.Name,
                                ["message"] = imported.Message,
                                ["skills"] = imported.Ok ? BuildSkills() : null,
                            });

                            break;
                        }

                    case "skill_delete":
                        {
                            var target = msg["id"]?.ToString();
                            var removed = SkillStore.Delete(AppPaths.DataDir, target);

                            Diag.Write("skill_delete", row =>
                            {
                                row["ok"] = removed;
                                row["id"] = target;
                            });

                            Post(new JsonObject
                            {
                                ["type"] = "skill_deleted",
                                ["ok"] = removed,
                                ["skills"] = BuildSkills(),
                            });

                            break;
                        }

                    case "skills_get":
                        Post(new JsonObject
                        {
                            ["type"] = "skills",
                            ["skills"] = BuildSkills(),
                        });
                        break;

                    case "model_save":
                        {
                            try
                            {
                                PaneSupport.Models.Save(PaneSupport.ParseModelPatch(msg));
                            }
                            catch (Exception ex)
                            {
                                Diag.Error("model_save", ex);
                                Post(new JsonObject
                                {
                                    ["type"] = "model_error",
                                    ["message"] = ex.Message,
                                });
                                break;
                            }

                            // 回整份目录而不是只回"成功"：has_key 可能刚从"没填"变成"已存"，
                            // 前端拿同一份结构重铺表单，不用自己推演状态。
                            Post(PaneSupport.BuildModelPayload());
                            break;
                        }

                    case "model_test":
                        {
                            // 用 Preview 算"如果保存会用什么"——测的必须是**刚填进去的**那套，
                            // 而不是磁盘上旧的。不落盘。
                            var target = PaneSupport.Models.Preview(PaneSupport.ParseModelPatch(msg));
                            Post(await ModelProbe.TestAsync(target, CancellationToken.None));
                            break;
                        }

                    case "history_get":
                        {
                            // 按**当前工作簿**取（ADR-048）：换个簿打开面板就是另一条会话，
                            // 不会再看到上次那个簿聊的「总览」。
                            var docKey = SafeTakeDocKey();
                            var turns = new JsonArray();
                            foreach (var turn in PaneSupport.LoadHistory(docKey))
                            {
                                turns.Add(PaneSupport.HistoryTurnJson(turn));
                            }

                            Post(new JsonObject
                            {
                                ["type"] = "history",
                                ["turns"] = turns,
                                ["doc"] = docKey ?? string.Empty,
                                // 历史气泡也能挂「回滚」（ADR-054）：凭据在盘上，面板重开还在
                                ["rollbacks"] = PaneSupport.RollbacksForHistory(docKey),
                            });
                            break;
                        }

                    case "history_clear":
                        PaneSupport.ClearHistory(SafeTakeDocKey());
                        Post(new JsonObject { ["type"] = "history", ["turns"] = new JsonArray() });
                        break;

                    /* 「新对话」：另起一条会话，旧的不删（history_clear 才是销毁）。
                     * 换完必须回一条空 history —— 页面自己不猜，一切以宿主为准。 */
                    case "chat_new":
                        {
                            var docKey = SafeTakeDocKey();
                            var chatId = PaneSupport.NewChat(docKey);
                            Diag.Write("chat_new", row =>
                            {
                                row["doc"] = docKey;
                                row["chat_id"] = chatId;
                            });

                            Post(new JsonObject
                            {
                                ["type"] = "history",
                                ["turns"] = new JsonArray(),
                                ["doc"] = docKey ?? string.Empty,
                            });
                            break;
                        }

                    /* 「移到左侧 / 右侧」。返回值是**读回来的**停靠位置，页面据此更新按钮提示；
                     * 宿主不支持（返回 unsupported / failed）时也如实回，不装作成功。 */
                    case "pane_side":
                        {
                            var toRight = !string.Equals(msg["side"]?.GetValue<string>(), "left", StringComparison.OrdinalIgnoreCase);
                            var side = AddIn.MovePane(toRight);

                            Post(new JsonObject
                            {
                                ["type"] = "pane_side",
                                ["side"] = side,
                                ["requested"] = toRight ? "right" : "left",
                            });
                            break;
                        }

                    case "pane_hide":
                        Post(new JsonObject
                        {
                            ["type"] = "pane_hide",
                            ["ok"] = AddIn.HidePane(),
                        });
                        break;

                    /* 启动行为（ADR-064）：写盘后**读回**再回包。写不进去（权限/磁盘）时
                     * 读回仍是旧值，页面因此显示旧状态——不假装存下了。 */
                    case "pane_auto_open":
                        {
                            PaneSupport.SaveAutoOpenOnStart(msg["on"]?.GetValue<bool>() == true);

                            var on = PaneSupport.AutoOpenOnStart();

                            Diag.Write("pane_auto_open", row => row["on"] = on);

                            Post(new JsonObject
                            {
                                ["type"] = "pane_auto_open",
                                ["on"] = on,
                            });
                            break;
                        }

                    case "undo":
                        {
                            /* 「撤销」按钮：**直接调工具，不经过模型**。
                             * 走模型要重发整段对话（一次几秒 + 一笔钱），而且模型可能
                             * "顺手"再改点别的——撤销必须是一次确定的、只往回退的动作。
                             *
                             * 一轮可能落了多批，按从后往前的顺序退：先退最近那批，
                             * 更早的批里的地址才还成立。退不到就如实报，不假装全退了。 */
                            var ids = new JsonArray();
                            if (msg["ids"] is JsonArray given) ids = (JsonArray)given.DeepClone();
                            else if (!string.IsNullOrWhiteSpace(msg["id"]?.GetValue<string>()))
                                ids.Add(msg["id"]!.GetValue<string>());

                            var undone = 0;
                            var skipped = new JsonArray();

                            for (var i = ids.Count - 1; i >= 0; i--)
                            {
                                var id = ids[i]?.GetValue<string>();
                                if (string.IsNullOrWhiteSpace(id)) continue;

                                var args = new JsonObject { ["task_id"] = id, ["confirm"] = true };
                                var envelope = OnExcelThread(new ToolCall(
                                    "undo-" + i, "undo", args.ToJsonString()));

                                if (envelope.Ok) undone++;
                                else skipped.Add(new JsonObject
                                {
                                    ["task_id"] = id,
                                    ["code"] = envelope.Code,
                                    ["message"] = envelope.Message,
                                });
                            }

                            Diag.Write("undo_requested", row =>
                            {
                                row["asked"] = ids.Count;
                                row["undone"] = undone;
                            });

                            Post(new JsonObject
                            {
                                ["type"] = "undo_done",
                                ["ok"] = skipped.Count == 0 && undone > 0,
                                ["undone"] = undone,
                                ["skipped"] = skipped,
                            });
                            break;
                        }

                    /* 复制兜底（ADR-054）：WebView2 里 navigator.clipboard 要用户手势 +
                     * 安全上下文，拿不到时页面会退到这里。宿主编程一定能写剪贴板，
                     * 但不能假装成功——写不了就记日志，界面那边已经先按"已复制"给了反馈，
                     * 这条路径只在极端情况下走（页面自己会先试标准 API）。 */
                    case "copy":
                        {
                            var text = msg["text"]?.GetValue<string>() ?? string.Empty;
                            if (string.IsNullOrEmpty(text)) break;

                            try
                            {
                                Clipboard.SetText(text);
                            }
                            catch (Exception ex)
                            {
                                Diag.Error("copy_to_clipboard", ex);
                            }
                            break;
                        }

                    /* 消息工具栏的「回滚」（ADR-054）：退到**这一轮之前**。
                     * 动作与 undo 是同一套（journal 倒序快照回写），差别在凭据从盘上取——
                     * 所以面板关掉再打开，那个「回滚」按钮还能按（undo 按钮只在当轮有效）。 */
                    case "rollback":
                        {
                            var turn = msg["turn"]?.GetValue<int>() ?? -1;
                            var chatId = PaneSupport.ChatIdFor(SafeTakeDocKey());
                            var point = PaneSupport.Rollbacks.For(chatId, turn);

                            var undone = 0;
                            var skipped = new JsonArray();

                            if (point is null || point.Ids.Count == 0)
                            {
                                skipped.Add(new JsonObject
                                {
                                    ["message"] = "这个回退点已经失效了——可能退过了，或者当时没有留下可退的凭据",
                                });
                            }
                            else
                            {
                                for (var i = point.Ids.Count - 1; i >= 0; i--)
                                {
                                    var id = point.Ids[i];
                                    var args = new JsonObject { ["task_id"] = id, ["confirm"] = true };
                                    var envelope = OnExcelThread(new ToolCall(
                                        "rollback-" + i, "undo", args.ToJsonString()));

                                    if (envelope.Ok) undone++;
                                    else skipped.Add(new JsonObject
                                    {
                                        ["task_id"] = id,
                                        ["code"] = envelope.Code,
                                        ["message"] = envelope.Message,
                                    });
                                }

                                // 退成功就把这个点及之后作废：被丢掉的未来不该还能点
                                if (skipped.Count == 0 && undone > 0)
                                    PaneSupport.Rollbacks.DropFrom(chatId, turn);
                            }

                            Diag.Write("rollback_requested", row =>
                            {
                                row["turn"] = turn;
                                row["asked"] = point?.Ids.Count ?? 0;
                                row["undone"] = undone;
                            });

                            Post(new JsonObject
                            {
                                ["type"] = "rollback_done",
                                ["ok"] = skipped.Count == 0 && undone > 0,
                                ["turn"] = turn,
                                ["undone"] = undone,
                                ["message"] = skipped.Count == 0 && undone > 0
                                    ? "已回滚到这一轮之前"
                                    : "回滚没做成，详情见下",
                                ["skipped"] = skipped,
                            });
                            break;
                        }

                    case "autotest_done":
                        // 对话页的自动化验收：把结果落进日志，脚本读日志判定
                        Diag.Write("autotest_done", row =>
                        {
                            row["tool_calls"] = msg["tool_calls"]?.DeepClone();
                            row["text"] = msg["text"]?.DeepClone();
                        });
                        break;

                    case "core_probe":
                        var result = CoreProbe.Run();
                        result["type"] = "core_probe_result";
                        Diag.Write("core_probe_result", row =>
                        {
                            foreach (var pair in result)
                            {
                                if (pair.Key == "type") continue;
                                row[pair.Key] = pair.Value?.DeepClone();
                            }
                        });
                        Post(result);
                        break;

                    case "chat_probe":
                        {
                            JsonObject chatResult;
                            try
                            {
                                chatResult = await ChatProbe.RunAsync(OnExcelThread);
                            }
                            catch (Exception ex)
                            {
                                Diag.Error("chat_probe_outer", ex);
                                chatResult = new JsonObject
                                {
                                    ["ok"] = false,
                                    ["reason"] = "exception",
                                    ["error"] = ex.Message,
                                };
                            }

                            chatResult["type"] = "chat_probe_result";
                            Diag.Write("chat_probe_result", row =>
                            {
                                foreach (var pair in chatResult)
                                {
                                    if (pair.Key == "type") continue;
                                    row[pair.Key] = pair.Value?.DeepClone();
                                }
                            });
                            Post(chatResult);
                            break;
                        }

                    case "tool_probe":
                        {
                            // 直接跑工具、把 detail 原样回传：验收脚本要用 COM 独立读回对账。
                            // 走模型那条路验不出"工具读得对不对"——模型答对可能只是碰巧。
                            var probes = new JsonObject();
                            probes["read_used_range"] = RunTool("read_used_range", "{}");
                            probes["read_range"] = RunTool("read_range", "{\"address\":\"D1:F2\"}");
                            probes["get_cell_meta"] = RunTool("get_cell_meta", "{\"address\":\"D1:F2\"}");
                            probes["get_layout"] = RunTool("get_layout", "{\"max_cols\":10}");
                            // check_workbook 用验收脚本预埋的两张表做校准：
                            // dirty 六类问题各一处、clean 必须零问题（不误报才算对）
                            // 诊断用：单独读一次 C 列元数据，确认"整块读 NumberFormatLocal"是否可用
                            probes["meta_dirty_c"] = RunTool(
                                "get_cell_meta", "{\"sheet\":\"__check_dirty\",\"address\":\"C1:C3\"}");
                            probes["check_dirty"] = RunTool("check_workbook", "{\"sheet\":\"__check_dirty\"}");
                            probes["check_clean"] = RunTool("check_workbook", "{\"sheet\":\"__check_clean\"}");

                            probes["type"] = "tool_probe_result";
                            Diag.Write("tool_probe_result", row =>
                            {
                                foreach (var pair in probes)
                                {
                                    if (pair.Key == "type") continue;
                                    row[pair.Key] = pair.Value?.DeepClone();
                                }
                            });
                            Post(probes);
                            break;
                        }

                    case "ops_probe":
                        {
                            // 四步验 apply_ops 的硬规则：
                            // 预演不改动 / 真实执行改动 / 覆盖直接放行（ADR-049）/ 形状不符要拒
                            var ops = new JsonObject();

                            /* 预演必须显式传 dry_run=true：apply_ops 的默认是**执行**（ADR-025）。
                             * 这里原来漏了这个字段，于是"预演"一直在真写——两条断言
                             * （dry_flagged / dry_left_untouched）从来不可能成立，
                             * 而脚本只在整体 PASS/FAIL 里露一行，很容易当成环境问题跳过。 */
                            ops["dry"] = RunTool("apply_ops",
                                "{\"dry_run\":true,\"ops\":[{\"op\":\"set_values\",\"address\":\"A1:B2\","
                                + "\"values\":[[\"甲\",\"乙\"],[\"丙\",\"丁\"]]}]}");

                            // 预演之后立刻读一次：dry_run 说过不改动，就必须真的没动
                            ops["dry_left_a1"] = ReadActiveA1();

                            ops["real"] = RunTool("apply_ops",
                                "{\"dry_run\":false,\"ops\":[{\"op\":\"set_values\",\"address\":\"A1:B2\","
                                + "\"values\":[[\"甲\",\"乙\"],[\"丙\",\"丁\"]]}]}");

                            /* 覆盖已有内容**不再要 confirm**，直接写。
                             * 原来这里分两次调（先被 need_confirm 挡一次、再带 confirm 写一次），
                             * 闸门拆掉后第一次就该成功，两次合一，改成验"直接写了 + 回包认了覆盖"。 */
                            ops["overwrite_direct"] = RunTool("apply_ops",
                                "{\"dry_run\":false,\"ops\":[{\"op\":\"set_values\",\"address\":\"A1:B2\","
                                + "\"values\":[[\"戊\",\"己\"],[\"庚\",\"辛\"]]}]}");

                            ops["shape_mismatch"] = RunTool("apply_ops",
                                "{\"ops\":[{\"op\":\"set_values\",\"address\":\"A1:C3\","
                                + "\"values\":[[\"1\",\"2\"],[\"3\",\"4\"]]}]}");

                            ops["type"] = "ops_probe_result";
                            Diag.Write("ops_probe_result", row =>
                            {
                                foreach (var pair in ops)
                                {
                                    if (pair.Key == "type") continue;
                                    row[pair.Key] = pair.Value?.DeepClone();
                                }
                            });
                            Post(ops);
                            break;
                        }

                    case "write_probe":
                        {
                            // P3 的核心：模型自己决定用 apply_ops 改表。
                            // 判据不看模型怎么说，只看 COM 独立读回的 H1。
                            JsonObject writeResult;
                            try
                            {
                                writeResult = await ChatProbe.RunWriteAsync(OnExcelThread);
                            }
                            catch (Exception ex)
                            {
                                Diag.Error("write_probe_outer", ex);
                                writeResult = new JsonObject
                                {
                                    ["ok"] = false,
                                    ["reason"] = "exception",
                                    ["error"] = ex.Message,
                                };
                            }

                            writeResult["h1_value"] = ReadCell("H1");
                            writeResult["type"] = "write_probe_result";
                            Diag.Write("write_probe_result", row =>
                            {
                                foreach (var pair in writeResult)
                                {
                                    if (pair.Key == "type") continue;
                                    row[pair.Key] = pair.Value?.DeepClone();
                                }
                            });
                            Post(writeResult);
                            break;
                        }

                    case "ops2_probe":
                        {
                            // 后三个 op 直测：条件格式 / 筛选 / 透视表。
                            // 它们参数层次深，用模型验会把"参数写错"和"实现不对"混在一起。
                            var ops2 = new JsonObject();

                            ops2["conditional"] = RunTool("apply_ops",
                                "{\"dry_run\":false,\"ops\":[{\"op\":\"conditional_format\","
                                + "\"address\":\"A10:B10\",\"rule\":{\"type\":\"cell_value\","
                                + "\"operate\":\"greater_than\",\"formula\":\"50\","
                                + "\"fill\":\"#FFC7CE\"}}]}");

                            ops2["filter"] = RunTool("apply_ops",
                                "{\"dry_run\":false,\"ops\":[{\"op\":\"filter\","
                                + "\"sheet\":\"__filter_test\",\"address\":\"A1:B4\","
                                + "\"filter\":{\"column\":2,\"criterion1\":\">10\"}}]}");

                            ops2["pivot"] = RunTool("apply_ops",
                                "{\"dry_run\":false,\"ops\":[{\"op\":\"create_pivot\","
                                + "\"address\":\"J1\",\"name\":\"按项目汇总\","
                                + "\"source\":\"__pivot_src!A1:B4\",\"pivot_rows\":[\"项目\"],"
                                + "\"value_fields\":[{\"field\":\"工程量\",\"summarize\":\"sum\"}]}]}");

                            // 表头预检的反例：列名写错必须被拒，而不是建出一张少字段的表
                            ops2["pivot_bad_field"] = RunTool("apply_ops",
                                "{\"dry_run\":true,\"ops\":[{\"op\":\"create_pivot\","
                                + "\"address\":\"J20\",\"name\":\"错字段\","
                                + "\"source\":\"__pivot_src!A1:B4\",\"pivot_rows\":[\"不存在的列\"],"
                                + "\"value_fields\":[{\"field\":\"工程量\"}]}]}");

                            ops2["type"] = "ops2_probe_result";
                            Diag.Write("ops2_probe_result", row =>
                            {
                                foreach (var pair in ops2)
                                {
                                    if (pair.Key == "type") continue;
                                    row[pair.Key] = pair.Value?.DeepClone();
                                }
                            });
                            Post(ops2);
                            break;
                        }

                    case "throw_request":
                        Boom();
                        break;

                    default:
                        Diag.Write("unknown_webmessage", row => row["type"] = type);
                        break;
                }
            }
            catch (Exception ex)
            {
                // 工具层异常一律在这里兜住：进程内崩 = Excel 崩（P0.4 硬门槛）。
                Diag.Error("handle_webmessage:" + type, ex);
            }
        }

        private void Boom()
        {
            try
            {
                throw new InvalidOperationException("P1 骨架故意异常：工具层未兜住会带走 Excel");
            }
            catch (Exception ex)
            {
                Diag.Write("caught_exception", row =>
                {
                    row["exception_type"] = ex.GetType().FullName;
                    row["message"] = ex.Message;
                    row["stack"] = ex.ToString();
                });

                if (Interlocked.Exchange(ref _errorShown, 1) != 0) return;
                Diag.Write("error_ui_shown", row => row["once"] = true);
                Post(new JsonObject
                {
                    ["type"] = "error",
                    ["message"] = ex.Message,
                    ["stack"] = ex.ToString(),
                });
            }
        }
    }
}
