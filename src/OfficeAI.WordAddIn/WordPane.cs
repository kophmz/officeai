using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Chat;
using OfficeAI.Core.Model;
using OfficeAI.Core.Pane;

namespace OfficeAI.WordAddIn
{
    [ComVisible(true)]
    public interface IWordPane
    {
    }

    /// <summary>
    /// CTP 里的面板。<see cref="WordAddIn.CreateCTP"/> 传的就是这个类的 CLSID，
    /// 注册脚本（install.ps1）要把同一个 GUID 一起写进 CLSID。
    ///
    /// 页面与 Excel **是同一份**（app.html/app.js）：对话界面与宿主无关，
    /// 工具清单由 <c>host</c> 决定，宿主差异只在"怎么执行工具"和"现场信息是什么"。
    /// </summary>
    [ComVisible(true)]
    [Guid("8B3F5D7C-2E40-4B9F-8C3D-6E7F8A9B0C12")]
    [ComDefaultInterface(typeof(IWordPane))]
    public class WordPane : UserControl, IWordPane
    {
        internal static WordPane Current;

        private readonly WebView2 _web;
        private SynchronizationContext _ui;

        /// <summary>
        /// 看门狗：Office 那行「OfficeAI　⌄　✕」标题栏的收放（见 <see cref="PaneChrome"/>）。
        /// Office 换侧/改宽/DPI 变化会把它重新摆出来，所以每 700ms 对一次状态，不是只做一次。
        /// </summary>
        private System.Windows.Forms.Timer _chrome;

        /// <summary>上一次的结论，只在变化时落日志（否则 700ms 一行，把日志刷成噪音）。</summary>
        private string _chromeState;

        public WordPane()
        {
            Current = this;
            Size = new Size(420, 640);
            BackColor = Color.White;

            _web = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_web);
            _web.WebMessageReceived += OnWebMessage;
            Load += OnLoad;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (ReferenceEquals(Current, this)) Current = null;

                StopChromeWatch();

                try { _web.Dispose(); }
                catch (Exception) { }
            }

            base.Dispose(disposing);
        }

        /// <summary>
        /// 收掉 Office 自带的标题栏，让面板顶部只剩页面自己的那一行。
        /// 失败（宿主结构变了）不抛：界面退回双行，功能不受影响。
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

            // 面板销毁前把标题栏放回去：藏着的窗口留给 Office 会让它按错误尺寸排下一次
            try
            {
                if (IsHandleCreated) PaneChrome.Restore(Handle);
            }
            catch (Exception)
            {
                // 宿主正在卸载时窗口可能已经没了，无所谓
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
                WordAddIn.Log("pane_chrome", row =>
                {
                    row["state"] = state;
                    row["detail"] = detail;
                });
            }
            catch (Exception ex)
            {
                WordAddIn.Error("pane_chrome", ex);
            }
        }

        private async void OnLoad(object sender, EventArgs args)
        {
            _ui = SynchronizationContext.Current;

            // 先把 Office 那行标题栏收掉再开始加载页面：晚一步用户就会看到两行 "OfficeAI"
            StartChromeWatch();

            try
            {
                // 用户数据目录必须和 Excel 的分开：两个进程共用同一个 WebView2 目录会互相锁住
                var udf = Path.Combine(AppPaths.DataDir, "wv2-word");
                Directory.CreateDirectory(udf);

                _web.CreationProperties = new CoreWebView2CreationProperties { UserDataFolder = udf };
                await _web.EnsureCoreWebView2Async();

                var core = _web.CoreWebView2;
                core.NavigationCompleted += (s, e) => WordAddIn.Log("navigation_completed", row =>
                {
                    row["is_success"] = e.IsSuccess;
                    row["status"] = e.WebErrorStatus.ToString();
                });

                var webDir = PaneSupport.FindWebDir();
                core.SetVirtualHostNameToFolderMapping(
                    "appassets.local", webDir, CoreWebView2HostResourceAccessKind.Allow);

                WordAddIn.Log("webview2_ready", row =>
                {
                    row["web_dir"] = webDir;
                    row["runtime_version"] = core.Environment.BrowserVersionString;
                });

                core.Navigate("https://appassets.local/app.html?r=" + DateTime.UtcNow.Ticks);
            }
            catch (Exception ex)
            {
                WordAddIn.Error("webview2_init", ex);
            }
        }

        internal void Post(JsonObject msg)
        {
            var json = msg.ToJsonString(CoreJson.Options);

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
                    WordAddIn.Error("post_webmessage", ex);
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
                WordAddIn.Error("post_dispatch", ex);
            }
        }

        /// <summary>
        /// 诊断端点用：把一段 JSON 当作**页面发来的 WebMessage** 注入（ADR-054 收尾）。
        ///
        /// 关键是**不绕开** <see cref="OnWebMessage"/>、不另写一份分支实现：执行的正是页面里
        /// 那句 <c>window.chrome.webview.postMessage(...)</c>，所以验的是真通道
        /// （`attach` / `queue_*` / `chat` 的宿主分支终于能在真机上被驱动）。
        /// 只回「有没有派发出去」，处理结果由调用方独立读回落盘文件 / COM，不自证。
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
                    WordAddIn.Error("inject_webmessage", ex);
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
                WordAddIn.Error("inject_dispatch", ex);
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
                WordAddIn.Error("bad_webmessage", ex);
                return;
            }

            try
            {
                switch (type)
                {
                    case "page_ready":
                        WordAddIn.Log("page_ready", row =>
                        {
                            row["href"] = msg["href"]?.GetValue<string>();
                            row["ready_state"] = msg["ready_state"]?.GetValue<string>();
                        });
                        /* 面板停靠能力留痕：`pane_side` 是 C# 发给页面的契约字段，
                         * 验收脚本读日志对账，才算"宿主真的这么说了"（ADR-060/061）。
                         * **不再发 `pane_side_movable=false`**：Word 支持左停靠，真机实测
                         * `result=left`、`restrict=msoCTPDockPositionRestrictNone`。
                         * 上一轮那个"不支持"是 Core 用 `__ComObject` 反射找 DockPosition 找不到造成的假结论。 */
                        WordAddIn.Log("host_hello", row =>
                        {
                            row["pane_side"] = WordAddIn.PaneSide();
                            row["auto_open"] = OfficeAI.Core.Pane.PaneSupport.AutoOpenOnStart();
                        });
                        Post(new JsonObject
                        {
                            ["type"] = "host_hello",
                            ["host"] = "word",
                            ["tfm"] = "net472",
                            ["pane_side"] = WordAddIn.PaneSide(),
                            // 启动行为（ADR-064）：页面照真值显示开关，不在 HTML 里写死
                            ["auto_open"] = OfficeAI.Core.Pane.PaneSupport.AutoOpenOnStart(),
                        });
                        break;

                    case "chat":
                        {
                            var text = msg["text"]?.GetValue<string>() ?? string.Empty;
                            if (string.IsNullOrWhiteSpace(text)) break;

                            /* 重新生成（ADR-054）：同一句再答一次，不重问一遍。
                             * 选区用发出那一刻的快照（scope），不去读当前选区——
                             * 用户现在选着别处，重读就会让回答对着另一段文字。 */
                            var regen = msg["regen"]?.GetValue<bool>() == true;
                            var scope = msg["scope"] as JsonObject;
                            var scopeText = regen ? scope?["text"]?.GetValue<string>() : null;
                            var scopeChars = regen ? (scope?["chars"]?.GetValue<int>() ?? -1) : -1;

                            /* 发出那一刻的选区/附件快照（ADR-054）：只进历史文件给气泡回显，
                             * 不进 BuildContext——模型看的是当前文的 <sel> 段，别混成两份。 */
                            var userMeta = msg["meta"] is JsonObject meta ? meta.ToJsonString() : null;

                            // 先钉住是哪个文档，回答不能写到另一个文档的会话里
                            var docKey = WordThread.Run(() => TakeDocKey());

                            // 删在加载历史**之前**，否则这一轮还会看到那条要被替换的回答
                            if (regen) PaneSupport.DropLastTurn(docKey);

                            var chat = await RunChatCoreAsync(
                                text, WordTools.BuildContext(scopeText, scopeChars));
                            PostChat(chat, text, docKey, userMeta);
                            break;
                        }

                    case "model_get":
                        Post(PaneSupport.BuildModelPayload());
                        break;

                    case "model_save":
                        PaneSupport.Models.Save(PaneSupport.ParseModelPatch(msg));
                        Post(PaneSupport.BuildModelPayload());
                        break;

                    case "model_test":
                        {
                            var target = PaneSupport.Models.Preview(PaneSupport.ParseModelPatch(msg));
                            Post(await ModelProbe.TestAsync(target, CancellationToken.None));
                            break;
                        }

                    case "skills_get":
                        // Word 的内置技能讲段落/样式；文件技能与 Excel 共用 users/skills
                        Post(new JsonObject { ["type"] = "skills", ["skills"] = BuildSkills() });
                        break;

                    case "skill_import":
                    case "skill_delete":
                        Post(new JsonObject
                        {
                            ["type"] = "skills",
                            ["skills"] = BuildSkills(),
                            ["message"] = "这个版本还不支持在面板里管理技能，直接改 users\\skills\\ 目录",
                        });
                        break;

                    case "history_get":
                        {
                            // 按**当前文档**取（ADR-048）：换个文档打开面板就是另一条会话
                            var docKey = WordThread.Run(() => TakeDocKey());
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
                        PaneSupport.ClearHistory(WordThread.Run(() => TakeDocKey()));
                        Post(new JsonObject { ["type"] = "history", ["turns"] = new JsonArray() });
                        break;

                    /* 「新对话」：另起一条会话，旧的留在盘上；换完回空 history，页面不猜。 */
                    case "chat_new":
                        {
                            var docKey = WordThread.Run(() => TakeDocKey());
                            var chatId = PaneSupport.NewChat(docKey);
                            WordAddIn.Log("chat_new", row =>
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

                    case "pane_side":
                        {
                            var toRight = !string.Equals(msg["side"]?.GetValue<string>(), "left", StringComparison.OrdinalIgnoreCase);
                            Post(new JsonObject
                            {
                                ["type"] = "pane_side",
                                ["side"] = WordAddIn.MovePane(toRight),
                                ["requested"] = toRight ? "right" : "left",
                            });
                            break;
                        }

                    case "pane_hide":
                        Post(new JsonObject { ["type"] = "pane_hide", ["ok"] = WordAddIn.HidePane() });
                        break;

                    /* 启动行为（ADR-064）：写盘后读回再回包；写不进去时回的是旧值，不假装存下了。 */
                    case "pane_auto_open":
                        {
                            OfficeAI.Core.Pane.PaneSupport.SaveAutoOpenOnStart(msg["on"]?.GetValue<bool>() == true);

                            var on = OfficeAI.Core.Pane.PaneSupport.AutoOpenOnStart();

                            WordAddIn.Log("pane_auto_open", row => row["on"] = on);

                            Post(new JsonObject
                            {
                                ["type"] = "pane_auto_open",
                                ["on"] = on,
                            });
                            break;
                        }

                    case "undo":
                        {
                            /* 「撤销」按钮：直接调工具，不经过模型（与 Excel 侧同一套语义）。
                             * 一轮可能落了多批，从后往前退——先退最近那批，更早的批里的
                             * 段落号才还成立。退不到就如实报，不假装全退了。 */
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
                                var envelope = WordThread.Run(() => WordTools.Execute(
                                    new ToolCall("undo-" + i, "undo", args.ToJsonString())));

                                if (envelope.Ok) undone++;
                                else skipped.Add(new JsonObject
                                {
                                    ["task_id"] = id,
                                    ["code"] = envelope.Code,
                                    ["message"] = envelope.Message,
                                });
                            }

                            WordAddIn.Log("undo_requested", row =>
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

                    /* 复制兜底（ADR-054）：页面先试 navigator.clipboard，拿不到才走这里。 */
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
                                WordAddIn.Error("copy_to_clipboard", ex);
                            }
                            break;
                        }

                    /* 消息工具栏的「回滚」（ADR-054）：退到**这一轮之前**，一次退完整轮。
                     * 与 undo 的区别在判据强度——这里要求全文指纹与这一轮结束时完全一致；
                     * 中间有人动过文档就拒绝（探针实证：盲退会退掉用户自己的编辑，
                     * 而 Undo 的步数给多了会直接把文档清空）。 */
                    case "rollback":
                        {
                            var turn = msg["turn"]?.GetValue<int>() ?? -1;
                            var docKey = WordThread.Run(() => TakeDocKey());
                            var chatId = PaneSupport.ChatIdFor(docKey);
                            var point = PaneSupport.Rollbacks.For(chatId, turn);

                            if (point is null || point.Units <= 0 || string.IsNullOrEmpty(point.Digest))
                            {
                                Post(new JsonObject
                                {
                                    ["type"] = "rollback_done",
                                    ["ok"] = false,
                                    ["turn"] = turn,
                                    ["undone"] = 0,
                                    ["message"] = "这个回退点已经失效了——可能退过了，或者当时没记下可验证的凭据",
                                    ["skipped"] = new JsonArray
                                    {
                                        new JsonObject { ["message"] = "请在 Word 里按 Ctrl+Z 退到想要的位置" },
                                    },
                                });
                                break;
                            }

                            var envelope = WordThread.Run(() => WordOps.HostRollback(
                                point.Units, point.Digest, point.Chars, point.Paragraphs));

                            // 退成功就把这个点及之后全部作废（被丢掉的未来不该还能点）
                            if (envelope.Ok) PaneSupport.Rollbacks.DropFrom(chatId, turn);

                            WordAddIn.Log("rollback_requested", row =>
                            {
                                row["turn"] = turn;
                                row["units"] = point.Units;
                                row["ok"] = envelope.Ok;
                            });

                            var skipped = new JsonArray();
                            if (!envelope.Ok)
                                skipped.Add(new JsonObject
                                {
                                    ["code"] = envelope.Code,
                                    ["message"] = envelope.Message,
                                });

                            Post(new JsonObject
                            {
                                ["type"] = "rollback_done",
                                ["ok"] = envelope.Ok,
                                ["turn"] = turn,
                                ["undone"] = envelope.Ok ? 1 : 0,
                                ["message"] = envelope.Ok ? "已回滚到这一轮之前" : envelope.Message,
                                ["skipped"] = skipped,
                            });
                            break;
                        }

                    /* 附件管道（ADR-051）：与 Excel **同一份 Core/Attachments**，
                     * 落盘形状、上限、chip 回包、read_attachment 分页读完全一致。
                     * 以前这里直接回「不支持」，Word 用户只能把文本贴进输入框。 */
                    case "attach":
                        {
                            var name = msg["name"]?.GetValue<string>() ?? "未命名";
                            var content = msg["text"]?.GetValue<string>() ?? string.Empty;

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

                            var saved = WordTools.Files.Save(name, content);
                            WordAddIn.Log("attach_saved", row =>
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
                                ["count"] = WordTools.Files.List().Count,
                                ["item"] = saved.ToJson(),
                            });
                            break;
                        }

                    case "attach_remove":
                        {
                            var id = msg["id"]?.GetValue<string>() ?? string.Empty;
                            var removed = WordTools.Files.Remove(id);
                            Post(new JsonObject
                            {
                                ["type"] = "attach_removed",
                                ["id"] = id,
                                ["ok"] = removed,
                                ["count"] = WordTools.Files.List().Count,
                            });
                            break;
                        }

                    case "attach_clear":
                        WordTools.Files.Clear();
                        Post(new JsonObject { ["type"] = "attach_cleared" });
                        break;

                    case "attach_list":
                        Post(new JsonObject
                        {
                            ["type"] = "attachments",
                            ["items"] = WordTools.Files.ToJsonArray(),
                        });
                        break;

                    /* 选区 chip（ADR-051）：页面低频轮询，只给字数与 ≤400 字原文，
                     * 中文文案在页面写死。Word 的 COM 必须回主线程，走 WordThread.Run。 */
                    case "selection_get":
                        {
                            var scope = WordThread.Run(() => WordTools.DescribeSelection());
                            scope["type"] = "selection";
                            Post(scope);
                            break;
                        }

                    /* chip 上的 ×：把选区折叠成光标（clearScopeSelection）。
                     * 折完立刻再推一次最新选区，页面不用等下一轮轮询才收掉 chip。 */
                    case "selection_clear":
                        {
                            var scope = WordThread.Run(() =>
                            {
                                WordTools.CollapseSelection();
                                return WordTools.DescribeSelection();
                            });
                            scope["type"] = "selection";
                            Post(scope);
                            break;
                        }

                    /* 编辑队列（ADR-052）：与诊断端点 POST /queue 共用 WordEditQueue.Handle 这一份实现。
                     * 除 send 之外都是「改完立刻把最新状态推回页面」，页面不猜锚点还活不活。 */
                    case "queue_list":
                    case "queue_add":
                    case "queue_update":
                    case "queue_remove":
                    case "queue_clear":
                    case "queue_goto":
                        {
                            var payload = (JsonObject)msg.DeepClone();
                            payload["action"] = type.Substring("queue_".Length);
                            Post(WordThread.Run(() => WordEditQueue.Handle(payload)));
                            break;
                        }

                    /* 合并发送：先在宿主侧把 N 条合成**一条**请求并清掉书签，
                     * 再让页面画气泡（条数以宿主刚读回的锚点为准，页面那份可能已经过期）。 */
                    case "queue_send":
                        {
                            var payload = (JsonObject)msg.DeepClone();
                            payload["action"] = "consume";
                            var result = WordThread.Run(() => WordEditQueue.Handle(payload));
                            if (result["ok"]?.GetValue<bool>() != true)
                            {
                                Post(result);
                                break;
                            }

                            var count = result["sent_count"]?.GetValue<int>() ?? 0;
                            Post(new JsonObject
                            {
                                ["type"] = "queue_started",
                                ["count"] = count,
                                ["items"] = result["sent"]?.DeepClone(),
                            });
                            Post(result);   // 队列已清空，卡片跟着收掉

                            var docKey = WordThread.Run(() => TakeDocKey());
                            var display = msg["display"]?.GetValue<string>() ?? string.Empty;
                            if (string.IsNullOrWhiteSpace(display)) display = "批量修改 " + count + " 处";
                            var prompt = result["prompt"]?.GetValue<string>() ?? string.Empty;

                            WordAddIn.Log("queue_sent", row =>
                            {
                                row["count"] = count;
                                row["prompt_chars"] = prompt.Length;
                            });

                            /* 队列发完就清空了，条目本身是历史气泡唯一的留痕（ADR-054）：
                             * 把宿主刚读回的权威 items 存进 meta，重开面板还能看到当时改了哪几处。 */
                            var queueMeta = new JsonObject
                            {
                                ["queue"] = result["sent"]?.DeepClone() ?? new JsonArray(),
                            }.ToJsonString();

                            var chat = await RunChatCoreAsync(prompt, WordTools.BuildContext());
                            PostChat(chat, display, docKey, queueMeta);
                            break;
                        }

                    /* 修订（ADR-053）：开关、汇总条、逐条接受/拒绝。
                     * 与 POST /revisions 共用 WordRevisions.Handle 这一份——真机脚本验过的
                     * 和用户点出来的不能是两套。开关与列表都以宿主读回为准，页面不自己推。 */
                    case "revisions_get":
                    case "revisions_track":
                    case "revisions_decide":
                    case "revisions_decide_many":
                        {
                            var payload = (JsonObject)msg.DeepClone();
                            payload["action"] = type.Substring("revisions_".Length);
                            Post(WordThread.Run(() => WordRevisions.Handle(payload)));
                            break;
                        }

                    case "goto":
                        NavigateTo(msg["address"]?.GetValue<string>());
                        break;

                    default:
                        WordAddIn.Log("unknown_webmessage", row => row["type"] = type);
                        break;
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("handle_webmessage:" + type, ex);

                /* 合并发送是唯一「点完就先灰着等回执」的动作：宿主这一侧炸了，
                 * 页面会永远停在「发送中…」。如实回一条错误，让 queueSending 解锁。 */
                if (type == "queue_send")
                {
                    Post(new JsonObject
                    {
                        ["type"] = "queue_error",
                        ["ok"] = false,
                        ["message"] = "合并发送没成功：" + ex.Message,
                    });
                }
            }
        }

        /// <summary>
        /// 模型结果 → 页面事件 + 历史落盘。<c>chat</c> 与 <c>queue_send</c> 共用这一份：
        /// 合成请求和普通一句话只是「发给模型的文本」不同，回包形状必须一模一样。
        /// </summary>
        private void PostChat(JsonObject chat, string historyText, string docKey, string userMeta = null)
        {
            var ok = chat["ok"]?.GetValue<bool>() == true;
            var replyText = chat["reply"]?.GetValue<string>() ?? string.Empty;

            /* 回退点要在写历史**之前**算：这里数出来的 assistant 序号，
             * 正好是马上要追加的那一条（ADR-054）。写完之后再数就多算了 1。 */
            var turn = PaneSupport.NextAssistantIndex(docKey);
            var rollback = ok ? RememberRollback(docKey, turn, chat) : null;

            var payload = new JsonObject
            {
                ["type"] = ok ? "chat_reply" : "error",
                ["text"] = replyText,
                ["message"] = ok
                    ? replyText
                    : (chat["error"]?.GetValue<string>() ?? replyText ?? "模型调用失败"),
                ["tool_calls"] = chat["tool_calls"]?.DeepClone(),
                ["steps"] = chat["steps"]?.DeepClone(),
                ["trace"] = chat["trace"]?.DeepClone(),
                ["prompt_tokens"] = chat["prompt_tokens"]?.DeepClone(),
                ["completion_tokens"] = chat["completion_tokens"]?.DeepClone(),
                // 「已应用 N 项修改 [撤销]」：哪几批落了盘、改了几项
                ["write_batches"] = chat["write_batches"]?.DeepClone(),
                ["applied_ops"] = chat["applied_ops"]?.DeepClone(),
                ["overwrote"] = chat["overwrote"]?.DeepClone(),
                ["undo_truncated"] = chat["undo_truncated"]?.DeepClone(),
                // 截断警告（ADR-054 收尾）：页面据此弹「采用 / 放弃」卡片，不靠解析正文
                ["warnings"] = chat["warnings"]?.DeepClone(),
                ["out_of_steps"] = chat["out_of_steps"]?.DeepClone(),
                ["elapsed_ms"] = chat["elapsed_ms"]?.DeepClone(),
                ["model_ms"] = chat["model_ms"]?.DeepClone(),
                ["tool_ms"] = chat["tool_ms"]?.DeepClone(),
            };

            if (rollback is not null) payload["rollback"] = rollback;

            Post(payload);

            if (ok) PaneSupport.AppendHistory(docKey, historyText, replyText, userMeta);

            // 本轮结束：撤销单元计数归零，别让下一轮把这一轮的步数算进去
            WordThread.Run(() =>
            {
                WordOps.ResetWriteUnits();
                return 0;
            });
        }

        /// <summary>
        /// 把这一轮的「怎么退回去」记成回退点（ADR-054），并返回给页面的凭据。
        ///
        /// 只有真的落了改动才记；记的时候顺手取全文指纹——退之前要拿它比对，
        /// 指纹对不上一律拒绝（探针实证：中间夹了用户的手工编辑，按步数盲退会退掉用户的改动）。
        /// 读不到指纹就**不落点**：宁可没有按钮，也不要挂一个点下去必然失败的按钮。
        /// </summary>
        private JsonObject RememberRollback(string docKey, int turn, JsonObject chat)
        {
            var ids = new JsonArray();
            if (chat["write_batches"] is JsonArray given)
            {
                foreach (var id in given)
                {
                    if (id is not null) ids.Add(id.DeepClone());
                }
            }

            var units = WordThread.Run(() => WordOps.WriteUnits);
            if (ids.Count == 0 && units <= 0) return null;

            var snap = WordThread.Run(() => WordOps.Snapshot());
            return PaneSupport.RememberRollback(docKey, turn, "word", ids, units, snap);
        }

        /// <summary>
        /// 诊断端点用：当前文档的会话键，与面板握手时用的是同一个（ADR-048）。
        /// 走 Word 主线程，因为它要读 <c>ActiveDocument</c>。
        /// </summary>
        internal static string DocKeyForDiag() => WordThread.Run(() => TakeDocKey());

        /// <summary>Word 的"跳过去"：按段落索引选中那一段。</summary>
        private void NavigateTo(string address)
        {
            if (string.IsNullOrWhiteSpace(address)) return;

            try
            {
                dynamic app = WordAddIn.App;
                dynamic doc = app.ActiveDocument;
                if (doc == null) return;

                if (!int.TryParse(address, out var index)) return;
                if (index < 1 || index > Convert.ToInt32(doc.Paragraphs.Count, System.Globalization.CultureInfo.InvariantCulture))
                {
                    return;
                }

                doc.Paragraphs[index].Range.Select();
                WordAddIn.Log("goto", row => row["paragraph"] = index);
            }
            catch (Exception ex)
            {
                WordAddIn.Error("goto", ex);
            }
        }

        /// <summary>
        /// 一句话 → 模型 → 工具 → 回灌 → 答复。
        /// 和 Excel 走同一个 <see cref="ChatRunner"/>，只换 host（提示词与工具清单跟着换）
        /// 和 dispatch（COM 执行）。
        ///
        /// **静态的**：窗格消息和 <c>POST /chat</c> 都走它。两条入口必须是同一段代码，
        /// 否则"脚本验过的"和"用户点出来的"会慢慢变成两个东西。
        /// 现场信息由调用方给——它要 COM，必须在 UI 线程取，不能在这里 await 之后再取。
        /// </summary>
        /// <summary>
        /// 当前文档的身份键（ADR-048）。未保存时 COM 给的是 `文档1`，没有目录——
        /// 它就是这个文档在本次会话里的名字；另存为后靠 <see cref="TakeDocKey"/> 迁移。
        /// **必须在 Word 主线程调用**（<see cref="WordThread.Run{T}"/> 已处理跨线程）。
        /// </summary>
        private static string CurrentDocKey()
        {
            try
            {
                dynamic doc = WordAddIn.App?.ActiveDocument;
                if (doc == null) return null;

                var full = Convert.ToString(doc.FullName, System.Globalization.CultureInfo.InvariantCulture);
                return string.IsNullOrWhiteSpace(full) ? null : full;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static string _lastDocKey;

        /// <summary>取当前文档键，并在"未保存 → 另存为"时把临时会话搬到真实路径下。</summary>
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

        internal static async Task<JsonObject> RunChatCoreAsync(string text, string context)
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            var log = new CoreLog(AppPaths.LogDir);

            try
            {
                CoreNet.EnsureTls();

                var settings = PaneSupport.Models;
                var problem = settings.Current.Validate();
                if (problem != null)
                {
                    return new JsonObject
                    {
                        ["ok"] = false,
                        ["error"] = "模型还没配好：" + problem,
                        ["elapsed_ms"] = watch.ElapsedMilliseconds,
                    };
                }

                using (var handler = new HttpClientHandler())
                using (var http = new HttpClient(handler))
                {
                    IChatClient client = new ChatClient(settings, http, log);
                    var runner = new ChatRunner(client, WordTools.Registry, log);

                    // 会话跟着文档走（ADR-048）：这条入口同时被面板和 POST /chat 用，
                    // 所以文档键在这里取一次，整轮都用它。
                    var docKey = WordThread.Run(() => TakeDocKey());

                    var outcome = await runner.RunAsync(
                            intent: text,
                            context: context,
                            dispatch: (call, index, ct) =>
                                Task.FromResult(WordThread.Run(() => WordTools.Execute(call))),
                            onLog: message =>
                            {
                                WordAddIn.Log("tool_log", row => row["message"] = message);
                                return Task.CompletedTask;
                            },
                            ct: CancellationToken.None,
                            history: PaneSupport.LoadHistory(docKey, ConversationStore.PromptTurns),
                            host: ToolHosts.Word,
                            onStep: step =>
                            {
                                // 每一步做完立刻推给页面（沙漏 → 勾/叉），与 Excel 同一形状
                                var pane = Current;
                                pane?.Post(new JsonObject
                                {
                                    ["type"] = "step",
                                    ["step"] = PaneSupport.StepJson(step),
                                });

                                return Task.CompletedTask;
                            })
                        .ConfigureAwait(false);

                    var reply = outcome.Reply;
                    var replyText = reply.Ok
                        ? (reply.Plan is { Count: > 0 } ? string.Join("\n", reply.Plan) : "（模型没有返回内容）")
                        : (reply.Message ?? "工具链失败");

                    WordAddIn.Log("chat_reply", row =>
                    {
                        row["ok"] = reply.Ok;
                        row["tool_calls"] = outcome.ToolCalls;
                        row["steps"] = outcome.Steps;
                        row["elapsed_ms"] = watch.ElapsedMilliseconds;
                        row["model_ms"] = outcome.ModelMs;
                        row["tool_ms"] = outcome.ToolMs;
                        row["text"] = replyText.Length > 200 ? replyText.Substring(0, 200) : replyText;
                    });

                    return new JsonObject
                    {
                        ["ok"] = reply.Ok,
                        ["reply"] = replyText,
                        ["tool_calls"] = outcome.ToolCalls,
                        ["steps"] = outcome.Steps,
                        ["trace"] = PaneSupport.TraceJson(outcome.Trace),
                        ["prompt_tokens"] = outcome.PromptTokens,
                        ["completion_tokens"] = outcome.CompletionTokens,
                        // 「已应用 N 项修改 [撤销]」的数据源
                        ["write_batches"] = PaneSupport.BatchJson(outcome.WriteBatches),
                        ["applied_ops"] = outcome.AppliedOps,
                        ["overwrote"] = outcome.OverwroteOps,
                        ["undo_truncated"] = outcome.UndoTruncated,
                        ["model_ms"] = outcome.ModelMs,
                        ["tool_ms"] = outcome.ToolMs,
                        ["elapsed_ms"] = watch.ElapsedMilliseconds,
                        ["out_of_steps"] = outcome.OutOfSteps,
                        ["code"] = reply.Code,
                    };
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("chat", ex);
                return new JsonObject
                {
                    ["ok"] = false,
                    ["error"] = ex.Message,
                    ["elapsed_ms"] = watch.ElapsedMilliseconds,
                };
            }
        }

        /// <summary>
        /// 给 <c>POST /chat</c> 的入口。HTTP 连接线程等结果，任务本身丢到线程池跑——
        /// **不能在 UI 线程上同步等自己**，那会死锁。
        /// 现场信息先在 UI 线程取好（要读 ActiveDocument），再交给后台。
        /// </summary>
        internal static JsonObject RunChatForBridge(string text)
        {
            var context = WordThread.Run(() => WordTools.BuildContext());

            var task = Task.Run(() => RunChatCoreAsync(text, context));
            if (!task.Wait(TimeSpan.FromMinutes(5)))
            {
                throw new TimeoutException("对话超时（5 分钟）——模型或工具卡住了");
            }

            return task.GetAwaiter().GetResult();
        }

        /// <summary>
        /// Word 的内置技能：讲段落、样式、批注——和 Excel 那份（讲表、讲列、讲公式）不同。
        /// 扫描 users/skills 的逻辑在 PaneSupport，两边共用。
        /// </summary>
        internal static JsonArray BuildSkills() => PaneSupport.BuildSkills(new[]
        {
            new PaneSupport.BuiltinSkill("proofread", "通读并挑错",
                "通读全文，列出写错的地方：错别字、前后用词不一致、编号断号、同一件事两种说法。"
                + "先只列清单和段落号，不要改。"),
            new PaneSupport.BuiltinSkill("format", "统一格式",
                "把标题层级和正文格式统一：标题用 Heading1/2/3，正文统一字号行距，"
                + "表格前后留空。改完说明改了哪些段落。"),
            new PaneSupport.BuiltinSkill("structure", "看清结构",
                "用三句话说清这份文档的结构：几个大部分、每部分讲什么、有没有明显缺失或重复的章节。不要改。"),
            new PaneSupport.BuiltinSkill("comments", "汇总批注",
                "把文档里的批注按作者和主题归类，说清每条批注针对的是哪一段、要改什么。"),
            new PaneSupport.BuiltinSkill("toc", "检查目录",
                "检查目录与正文章节是否对得上：有没有章节没进目录、目录里有没有已经删掉的章节、页码对不对。"),
        });
    }
}
