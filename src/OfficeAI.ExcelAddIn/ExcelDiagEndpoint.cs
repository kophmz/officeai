using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Core;
using OfficeAI.Core.Http;
using OfficeAI.Core.Pane;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// Excel 侧的本地诊断端点：<c>http://127.0.0.1:18766</c>。
    ///
    /// **它是验收与外部调用的入口，不是通信通道**——页面↔加载项走 WebMessage。
    /// 监听、token、HTTP 解析都在 <see cref="LocalEndpoint"/>（与 Word 共用一份），
    /// 这里只剩"有哪些端点"。
    /// </summary>
    internal static class ExcelDiagEndpoint
    {
        private static LocalEndpoint _endpoint;

        public static int Port => _endpoint?.Port ?? 0;

        public static string TokenPath => _endpoint?.TokenPath ?? string.Empty;

        public static void Start()
        {
            if (_endpoint != null) return;

            _endpoint = new LocalEndpoint(
                "excel-endpoint", 18766, "OFFICEAI_BRIDGE_PORT", "bridge.json",
                (ev, row) => Diag.Write(ev, target =>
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
            // /ping 不要求 token（CLI 用它判断"加载项在不在"），但没 token 时只说在，
            // 不回工作簿名——不然任何本机进程都能问出你开着什么文件。
            if (request.Method == "GET" && request.Path == "/ping") return Ping(request.Authorized);

            if (!request.Authorized) return _endpoint!.Unauthorized();

            switch (request.Method + " " + request.Path)
            {
                case "GET /tools":
                    return new JsonObject
                    {
                        ["ok"] = true,
                        ["tools"] = ExcelTools.Registry.BuildFunctionSchemas(host: "excel"),
                    };

                // 选区 chip 的数据源（ADR-051）。真机脚本拿它和 COM 读回的选区对账：
                // 页面显示的范围不是宿主自称，是能独立验的事实。只读，不改选区。
                case "GET /selection":
                    return ExcelTools.DescribeSelection();

                // 跳到某个地址。命令行和脚本用得上，也是验证"点链接跳转"的唯一自动化入口——
                // UDF 里改选区会被 Excel 拦掉，所以那条路不通。
                case "POST /goto":
                    return GoTo(request.Body);

                // 技能清单。技能走窗格 WebMessage，没有这条就只能靠人工点界面确认。
                case "GET /skills":
                    return new JsonObject
                    {
                        ["ok"] = true,
                        ["skills"] = PaneControl.BuildSkills(),
                    };

                case "POST /tool":
                    return JsonSerializer.SerializeToNode(InvokeTool(request.Body), CoreJson.Options);

                /* 回退点（ADR-054）：GET 读盘上的凭据、POST 真退一步。
                 * 与面板 WebMessage 走同一套动作（journal 倒序快照回写），
                 * 脚本再用 COM 读回单元格值对账——不自证。 */
                case "GET /rollbacks":
                    return new JsonObject
                    {
                        ["ok"] = true,
                        ["items"] = PaneSupport.RollbacksForHistory(PaneControl.SafeTakeDocKey()),
                    };

                case "POST /rollback":
                    return Rollback(request.Body);

                // WebMessage 注入（ADR-054 收尾）：驱动「页面 → 宿主」真通道，不复制分支实现
                case "POST /pane":
                    return Inject(request.Body);

                case "POST /chat":
                    return Chat(request.Body);

                default:
                    return null;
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

        /// <summary>
        /// <c>POST /pane</c>：把请求体原样交给页面，让它走真实的 WebMessage 通道发给宿主。
        /// 只回「有没有派发出去」——落盘 / COM 的结果由真机脚本独立读回，不自证。
        /// </summary>
        private static JsonObject Inject(byte[] body)
        {
            JsonObject msg;
            try
            {
                msg = JsonNode.Parse(Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message,
                    "传 {\"type\":\"history_get\"}");
            }

            var type = msg?["type"]?.GetValue<string>();
            if (string.IsNullOrWhiteSpace(type))
                return Error(ErrorCodes.InvalidArgs, "缺少 type", "传 {\"type\":\"history_get\"}");

            var ok = PaneControl.InjectWebMessage(msg!.ToJsonString(CoreJson.Options));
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
        /// <c>prepare=true</c> 是**真机验收夹具**：面板不在场时没有 chat 收尾可用，
        /// 就用"现在这一刻"造一个回退点。产品路径永远是 <c>RunChatCoreAsync</c> 末尾那次
        /// <c>RememberRollback</c>，两者落到同一个 <see cref="OfficeAI.Core.RollbackStore"/>。
        /// </summary>
        private static JsonObject Rollback(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (JsonException ex)
            {
                return Error(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message,
                    "传 {\"turn\":0} 或 {\"turn\":0,\"prepare\":true,\"ids\":[\"pane-...:3\"]}");
            }

            if (payload == null) return Error(ErrorCodes.InvalidArgs, "缺少 turn", "传 {\"turn\":0}");

            var turn = payload["turn"]?.GetValue<int>() ?? 0;
            var docKey = PaneControl.SafeTakeDocKey();
            var chatId = PaneSupport.ChatIdFor(docKey);

            if (payload["prepare"]?.GetValue<bool>() == true)
            {
                var ids = payload["ids"] as JsonArray ?? new JsonArray();
                var wire = PaneSupport.RememberRollback(docKey, turn, "excel", ids, 0, null);
                if (wire == null)
                    return Error(ErrorCodes.Internal,
                        "造不出回退点：这一轮没有可退的批", "先落一批改动，再试");

                wire["ok"] = true;
                return wire;
            }

            var point = PaneSupport.Rollbacks.For(chatId, turn);
            if (point is null || point.Ids.Count == 0)
                return Error(ErrorCodes.InvalidArgs, "没有这个回退点", "先 GET /rollbacks 看有哪些");

            var undone = 0;
            var skipped = new JsonArray();

            for (var i = point.Ids.Count - 1; i >= 0; i--)
            {
                var args = new JsonObject { ["task_id"] = point.Ids[i], ["confirm"] = true };
                var envelope = ExcelThread.Run(() => ExcelTools.Execute(
                    new ToolCall("rollback-" + i, "undo", args.ToJsonString())));

                if (envelope.Ok) undone++;
                else skipped.Add(new JsonObject
                {
                    ["task_id"] = point.Ids[i],
                    ["code"] = envelope.Code,
                    ["message"] = envelope.Message,
                });
            }

            if (skipped.Count == 0 && undone > 0) PaneSupport.Rollbacks.DropFrom(chatId, turn);

            return new JsonObject
            {
                ["ok"] = skipped.Count == 0 && undone > 0,
                ["turn"] = turn,
                ["undone"] = undone,
                ["skipped"] = skipped,
            };
        }


        private static JsonObject GoTo(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (JsonException ex)
            {
                return new JsonObject { ["ok"] = false, ["code"] = "invalid_args", ["message"] = "请求体不是合法 JSON：" + ex.Message };
            }

            var address = payload?["address"]?.ToString();
            if (string.IsNullOrWhiteSpace(address))
            {
                return new JsonObject { ["ok"] = false, ["code"] = "invalid_args", ["message"] = "缺少 address" };
            }

            var result = ExcelThread.Run(() => ExcelTools.NavigateTo(address));

            return new JsonObject
            {
                ["ok"] = result.StartsWith("ok:", StringComparison.Ordinal),
                ["result"] = result,
            };
        }

        private static JsonObject Ping(bool detailed)
        {
            var payload = new JsonObject
            {
                ["ok"] = true,
                ["app"] = "officeai",
                ["port"] = Port,
            };

            if (!detailed) return payload;

            var workbook = string.Empty;

            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic book = app.ActiveWorkbook;
                if (book is not null) workbook = ExcelTools.Str(book.Name);
            }
            catch (Exception)
            {
                workbook = string.Empty;
            }

            payload["workbook"] = workbook;
            payload["tools"] = ExcelTools.Implemented.Length;
            return payload;
        }

        private static JsonObject Chat(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (JsonException ex)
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
                    ["fix"] = "传 {\"message\":\"把每张表的列名汇总到总览表\"}",
                };
            }

            try
            {
                return PaneControl.RunChatForBridge(text!);
            }
            catch (Exception ex)
            {
                Diag.Error("endpoint_chat", ex);
                return new JsonObject
                {
                    ["ok"] = false,
                    ["code"] = ErrorCodes.Internal,
                    ["message"] = "对话失败：" + ex.Message,
                };
            }
        }

        /// <summary>执行一个工具。参数形状：<c>{"name":"read_range","args":{...}}</c>。</summary>
        private static ToolEnvelope InvokeTool(byte[] body)
        {
            JsonObject payload;

            try
            {
                payload = JsonNode.Parse(Encoding.UTF8.GetString(body ?? Array.Empty<byte>())) as JsonObject;
            }
            catch (JsonException ex)
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "请求体不是合法 JSON：" + ex.Message, "传 {\"name\":...,\"args\":{...}}");
            }

            var name = payload?["name"]?.ToString();
            if (string.IsNullOrWhiteSpace(name))
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "缺少 name", "传 {\"name\":\"read_range\",\"args\":{...}}");
            }

            var argsJson = payload!["args"] is JsonNode args ? args.ToJsonString() : "{}";

            return ExcelThread.Run(() => ExcelTools.Execute(new ToolCall("http", name!, argsJson)));
        }
    }

    /// <summary>
    /// 把工具调用送回 Excel 主线程。Excel-DNA 提供 <c>QueueAsMacro</c>，
    /// 但宏队列被对话框挡住时不能把 CLI 一起挂死，所以给 60 秒上限。
    /// </summary>
    internal static class ExcelThread
    {
        public static T Run<T>(Func<T> work)
        {
            var completion = new System.Threading.Tasks.TaskCompletionSource<T>();

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    completion.SetResult(work());
                }
                catch (Exception ex)
                {
                    completion.SetException(ex);
                }
            });

            if (!completion.Task.Wait(TimeSpan.FromSeconds(60)))
            {
                throw new TimeoutException("Excel 主线程 60 秒没有响应——可能被对话框挡住了，先在 Excel 里处理掉再重试");
            }

            return completion.Task.GetAwaiter().GetResult();
        }
    }
}
