using System;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Http;
using OfficeAI.Core.Pane;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 侧的本地诊断端点：<c>http://127.0.0.1:18767</c>（Excel 是 18766，两个宿主可以同时开）。
    ///
    /// **它不是通信通道**——页面↔加载项走 WebMessage。它只是"验收和外部调用"的入口：
    /// 没有它，写操作对不对只能靠人点界面 + 肉眼看，而工具自称成功不算数。
    /// 监听、token、HTTP 解析都在 <see cref="LocalEndpoint"/>（与 Excel 共用一份），
    /// 这里只剩"有哪些端点"。
    /// </summary>
    internal static class WordDiagEndpoint
    {
        private static LocalEndpoint _endpoint;

        public static int Port => _endpoint?.Port ?? 0;

        public static void Start()
        {
            if (_endpoint != null) return;

            _endpoint = new LocalEndpoint(
                "word-endpoint", 18767, "OFFICEAI_WORD_PORT", "word-bridge.json",
                (ev, row) => WordAddIn.Log(ev, target =>
                {
                    foreach (var pair in row) target[pair.Key] = pair.Value?.DeepClone();
                }));

            _endpoint.Start(Handle);
        }

        public static void Stop()
        {
            _endpoint?.Stop();
            _endpoint = null;
        }

        private static JsonNode Handle(EndpointRequest request)
        {
            // /ping 不要求 token（脚本用它判断"加载项在不在"），但没 token 时只说在，不回文档名
            if (request.Method == "GET" && request.Path == "/ping") return Ping(request.Authorized);

            if (!request.Authorized) return _endpoint!.Unauthorized();

            if (request.Method == "GET" && request.Path == "/tools")
            {
                return new JsonObject
                {
                    ["ok"] = true,
                    ["tools"] = WordTools.Registry.BuildFunctionSchemas(host: ToolHosts.Word),
                };
            }

            // 选区 chip 的数据源（ADR-051）：脚本拿它和 COM 的 Selection.Range.Text 对账。
            // Word 的 COM 必须回主线程，走 WordThread.Run；全程只读，不折叠、不激活。
            if (request.Method == "GET" && request.Path == "/selection")
            {
                return WordThread.Run(() => WordTools.DescribeSelection());
            }

            /* 编辑队列（ADR-052）：GET 只读拿状态，POST 走与面板 WebMessage **同一份**
             * WordEditQueue.Handle。真机脚本用它 + COM 独立读回对账，不必往 WebView2 注入脚本。 */
            if (request.Method == "GET" && request.Path == "/queue")
            {
                return WordThread.Run(() => WordEditQueue.Handle(
                    new JsonObject { ["action"] = "list" }));
            }

            if (request.Method == "POST" && request.Path == "/queue") return Queue(request.Body);

            /* 修订（ADR-053）：同样与面板 WebMessage 共用 WordRevisions.Handle。
             * GET 读状态、POST 开/关开关与逐条决定——真机脚本拿它驱动宿主代码，
             * 再用 COM 独立读回 doc.Revisions 对账，不靠工具自称。 */
            if (request.Method == "GET" && request.Path == "/revisions")
            {
                return WordThread.Run(() => WordRevisions.Handle(
                    new JsonObject { ["action"] = "get" }));
            }

            if (request.Method == "POST" && request.Path == "/revisions") return Revisions(request.Body);

            /* 回退点（ADR-054）：GET 读盘上的凭据、POST 真退一步。
             * 真机脚本靠它驱动宿主代码，再用 COM 独立读回正文对账——
             * 工具/宿主自称退成功不算数，那正是 ADR-050 栽过的地方。 */
            if (request.Method == "GET" && request.Path == "/rollbacks")
            {
                return WordThread.Run(() => new JsonObject
                {
                    ["ok"] = true,
                    ["items"] = PaneSupport.RollbacksForHistory(WordPane.DocKeyForDiag()),
                });
            }

            if (request.Method == "POST" && request.Path == "/rollback") return Rollback(request.Body);

            /* WebMessage 注入（ADR-054 收尾）：真机脚本用它驱动「页面 → 宿主」那条通道。
               不复制 OnWebMessage 的任何分支，只让页面自己把消息 post 出来。 */
            if (request.Method == "POST" && request.Path == "/pane") return Inject(request.Body);

            if (request.Method == "POST" && request.Path == "/tool") return InvokeTool(request.Body);

            if (request.Method == "POST" && request.Path == "/chat") return Chat(request.Body);

            return null;
        }

        private static JsonObject Ping(bool detailed)
        {
            var payload = new JsonObject
            {
                ["ok"] = true,
                ["app"] = "officeai-word",
                ["port"] = Port,
            };

            if (!detailed) return payload;

            var name = string.Empty;
            try
            {
                dynamic app = WordAddIn.App;
                dynamic doc = app?.ActiveDocument;
                if (doc != null) name = WordTools.Str(doc.Name);
            }
            catch (Exception)
            {
                name = string.Empty;
            }

            payload["document"] = name;
            return payload;
        }

        private static JsonObject Chat(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(System.Text.Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (System.Text.Json.JsonException ex)
            {
                return new JsonObject
                {
                    ["ok"] = false,
                    ["code"] = ErrorCodes.InvalidArgs,
                    ["message"] = "请求体不是合法 JSON：" + ex.Message,
                };
            }

            var text = payload?["message"]?.ToString();
            if (string.IsNullOrWhiteSpace(text))
            {
                return new JsonObject
                {
                    ["ok"] = false,
                    ["code"] = ErrorCodes.InvalidArgs,
                    ["message"] = "缺少 message",
                    ["fix"] = "传 {\"message\":\"把第 2 段改成更短的说法\"}",
                };
            }

            try
            {
                return WordPane.RunChatForBridge(text!);
            }
            catch (Exception ex)
            {
                WordAddIn.Error("endpoint_chat", ex);
                return new JsonObject
                {
                    ["ok"] = false,
                    ["code"] = ErrorCodes.Internal,
                    ["message"] = "对话失败：" + ex.Message,
                };
            }
        }

        /// <summary>
        /// 队列的诊断入口。动作名与 <c>queue_*</c> WebMessage 的后缀一致
        /// （<c>send</c> 在这里叫 <c>consume</c>：只合成并清空，不调模型）。
        /// </summary>
        private static JsonObject Queue(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(System.Text.Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (System.Text.Json.JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message,
                    "传 {\"action\":\"list\"}");
            }

            if (payload == null || string.IsNullOrWhiteSpace(payload["action"]?.GetValue<string>()))
            {
                return Error(ErrorCodes.InvalidArgs, "缺少 action",
                    "传 {\"action\":\"list\"} 或 {\"action\":\"add\",\"instruction\":\"改成过去时\"}");
            }

            try
            {
                return WordThread.Run(() => WordEditQueue.Handle(payload));
            }
            catch (Exception ex)
            {
                WordAddIn.Error("endpoint_queue", ex);
                return Error(ErrorCodes.Internal, "队列操作失败：" + ex.Message,
                    "先确认 Word 里的 OfficeAI 面板已经建好");
            }
        }

        /// <summary>
        /// 修订的诊断入口。动作名与 <c>revisions_*</c> WebMessage 的后缀一致：
        /// <c>get</c> / <c>track</c> / <c>decide</c>。
        /// </summary>
        private static JsonObject Revisions(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(System.Text.Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (System.Text.Json.JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message,
                    "传 {\"action\":\"get\"}");
            }

            if (payload == null || string.IsNullOrWhiteSpace(payload["action"]?.GetValue<string>()))
            {
                return Error(ErrorCodes.InvalidArgs, "缺少 action",
                    "传 {\"action\":\"get\"} / {\"action\":\"track\",\"on\":true} / "
                    + "{\"action\":\"decide\",\"mode\":\"accept\",\"index\":1}");
            }

            try
            {
                return WordThread.Run(() => WordRevisions.Handle(payload));
            }
            catch (Exception ex)
            {
                WordAddIn.Error("endpoint_revisions", ex);
                return Error(ErrorCodes.Internal, "修订操作失败：" + ex.Message,
                    "先确认 Word 里已经打开了文档、OfficeAI 面板已建好");
            }
        }

        /// <summary>
        /// <c>POST /pane</c>：把请求体原样交给页面，让它走真实的 WebMessage 通道发给宿主。
        /// 只回「有没有派发出去」——落盘 / COM 的结果由真机脚本独立读回，不自证。
        /// </summary>
        private static JsonObject Inject(byte[] body)
        {
            JsonObject msg;
            try
            {
                msg = JsonNode.Parse(System.Text.Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (System.Text.Json.JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message,
                    "传 {\"type\":\"history_get\"}");
            }

            var type = msg?["type"]?.GetValue<string>();
            if (string.IsNullOrWhiteSpace(type))
                return Error(ErrorCodes.InvalidArgs, "缺少 type", "传 {\"type\":\"history_get\"}");

            var ok = WordPane.InjectWebMessage(msg!.ToJsonString(CoreJson.Options));
            return new JsonObject
            {
                ["ok"] = ok,
                ["injected"] = ok,
                ["type"] = type,
            };
        }

        /// <summary>
        /// 回退点的诊断入口。
        ///
        /// <c>prepare=true</c> 是**真机验收夹具**，不是产品路径：面板不在场时没有 chat 收尾可用，
        /// 就用"现在这一刻"造一个回退点，等价于"这一轮刚写完的那一刻"。
        /// 产品里这一步永远是 <c>PostChat</c> 末尾的 <c>RememberRollback</c>，
        /// 两者落到同一个 <see cref="OfficeAI.Core.RollbackStore"/>。
        /// </summary>
        private static JsonObject Rollback(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(System.Text.Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (System.Text.Json.JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message,
                    "传 {\"turn\":0} 或 {\"turn\":0,\"prepare\":true,\"units\":1}");
            }

            if (payload == null)
                return Error(ErrorCodes.InvalidArgs, "缺少 turn", "传 {\"turn\":0}");

            var turn = payload["turn"]?.GetValue<int>() ?? 0;
            var prepare = payload["prepare"]?.GetValue<bool>() == true;

            try
            {
                return WordThread.Run(() =>
                {
                    var docKey = WordPane.DocKeyForDiag();

                    if (prepare)
                    {
                        var ids = payload["ids"] as JsonArray ?? new JsonArray();
                        var units = payload["units"]?.GetValue<int>() ?? 1;

                        var wire = PaneSupport.RememberRollback(
                            docKey, turn, "word", ids, units, WordOps.Snapshot());

                        if (wire == null)
                        {
                            return Error(ErrorCodes.Internal,
                                "造不出回退点：读不到文档指纹，或者这一轮没有可退的改动",
                                "先落一批改动，再试");
                        }

                        wire["ok"] = true;
                        return wire;
                    }

                    var chatId = PaneSupport.ChatIdFor(docKey);
                    var point = PaneSupport.Rollbacks.For(chatId, turn);
                    if (point is null || point.Units <= 0 || string.IsNullOrEmpty(point.Digest))
                    {
                        return Error(ErrorCodes.InvalidArgs, "没有这个回退点",
                            "先 GET /rollbacks 看有哪些");
                    }

                    var envelope = WordOps.HostRollback(
                        point.Units, point.Digest, point.Chars, point.Paragraphs);

                    if (envelope.Ok) PaneSupport.Rollbacks.DropFrom(chatId, turn);

                    return new JsonObject
                    {
                        ["ok"] = envelope.Ok,
                        ["code"] = envelope.Code,
                        ["message"] = envelope.Message,
                        ["detail"] = envelope.Detail?.DeepClone(),
                    };
                });
            }
            catch (Exception ex)
            {
                WordAddIn.Error("endpoint_rollback", ex);
                return Error(ErrorCodes.Internal, "回滚失败：" + ex.Message,
                    "先确认 Word 里有打开着的文档、OfficeAI 面板已建好");
            }
        }

        private static JsonObject InvokeTool(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(System.Text.Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (System.Text.Json.JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message, "传 {\"name\":...,\"args\":{...}}");
            }

            var name = payload?["name"]?.ToString();
            if (string.IsNullOrWhiteSpace(name))
            {
                return Error(ErrorCodes.InvalidArgs, "缺少 name", "传 {\"name\":\"read_document\",\"args\":{}}");
            }

            var argsJson = payload!["args"] is JsonNode args ? args.ToJsonString() : "{}";

            try
            {
                var envelope = WordThread.Run(() => WordTools.Execute(new ToolCall("http", name!, argsJson)));
                return (JsonObject)System.Text.Json.JsonSerializer.SerializeToNode(envelope, CoreJson.Options)!;
            }
            catch (Exception ex)
            {
                return Error(ErrorCodes.Internal, "工具没执行：" + ex.Message,
                    "面板还没建好时不能执行工具——先等 Word 里出现 OfficeAI 面板");
            }
        }

        private static JsonObject Error(string code, string message, string fix)
        {
            var payload = new JsonObject
            {
                ["ok"] = false,
                ["code"] = code,
                ["message"] = message,
            };

            if (!string.IsNullOrWhiteSpace(fix)) payload["fix"] = fix;
            return payload;
        }
    }

    /// <summary>
    /// 把工具调用送回 Word 主线程。**Word 没有 Excel-DNA 的 <c>QueueAsMacro</c>**，
    /// 所以借 CTP 控件（WinForms）的 <c>BeginInvoke</c>：它在 Word 的 STA 线程上跑，
    /// 而 HTTP 连接线程只负责等。
    ///
    /// 用 BeginInvoke + 自己等而不是 Invoke：后者没有超时，
    /// Word 被对话框挡住时会把调用方一起挂死。
    /// </summary>
    internal static class WordThread
    {
        private const int TimeoutSeconds = 60;

        public static T Run<T>(Func<T> work)
        {
            var pane = WordPane.Current;
            if (pane == null || !pane.IsHandleCreated)
            {
                throw new InvalidOperationException("面板还没建好（Word 里没出现 OfficeAI 面板）");
            }

            if (!pane.InvokeRequired) return work();

            var completion = new System.Threading.Tasks.TaskCompletionSource<T>();
            pane.BeginInvoke(new Action(() =>
            {
                try { completion.SetResult(work()); }
                catch (Exception ex) { completion.SetException(ex); }
            }));

            if (!completion.Task.Wait(TimeSpan.FromSeconds(TimeoutSeconds)))
            {
                throw new TimeoutException("Word 主线程 " + TimeoutSeconds + " 秒没响应——可能被对话框挡住了");
            }

            return completion.Task.GetAwaiter().GetResult();
        }
    }
}
