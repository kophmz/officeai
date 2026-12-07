using System;
using System.Text;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Tools;

namespace OfficeAI.Cli
{
    /// <summary>
    /// MCP server（stdio 传输）。
    ///
    /// 为什么用 stdio 而不是 HTTP：Claude Code / Cursor / Claude Desktop 都是"起个子进程、
    /// 走 stdin/stdout 说 JSON-RPC"，这样不用在后台多养一个服务，也不用配端口。
    ///
    /// **stdout 只能有 JSON**：任何调试输出都走 stderr，否则客户端会解析失败。
    ///
    /// 只实现够用的四个方法：initialize / tools/list / tools/call / ping。
    /// 其余方法按规范回 -32601，比假装支持干净。
    /// </summary>
    internal static class Mcp
    {
        private const string ProtocolVersion = "2024-11-05";

        internal static int Run()
        {
            var stdin = Console.In;
            var stdout = Console.Out;

            // 用 UTF-8 无 BOM：带 BOM 的第一行会让部分客户端直接崩
            var utf8 = new UTF8Encoding(false);
            var writer = new System.IO.StreamWriter(Console.OpenStandardOutput(), utf8) { AutoFlush = true };
            stdout = writer;

            string line;
            while ((line = stdin.ReadLine()) is not null)
            {
                if (line.Trim().Length == 0) continue;

                JsonObject request;
                try
                {
                    request = JsonNode.Parse(line) as JsonObject;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("mcp: 收到非法 JSON：" + ex.Message);
                    continue;
                }

                if (request is null) continue;

                var id = request["id"];
                var method = request["method"]?.ToString() ?? string.Empty;

                // 通知（没有 id）不需要回包
                if (id is null && method.StartsWith("notifications/", StringComparison.Ordinal)) continue;

                JsonObject response;
                try
                {
                    var result = Dispatch(method, request["params"] as JsonObject);
                    response = new JsonObject { ["jsonrpc"] = "2.0", ["id"] = id?.DeepClone() };
                    if (result.Ok) response["result"] = result.Payload;
                    else response["error"] = new JsonObject { ["code"] = result.Code, ["message"] = result.Message };
                }
                catch (EndpointUnavailable ex)
                {
                    // 加载项不在：这不是协议错误，是按工具失败处理，让模型能看到真实原因
                    response = Error(id, -32603, ex.Message);
                }
                catch (Exception ex)
                {
                    response = Error(id, -32603, ex.Message);
                }

                stdout.WriteLine(response.ToJsonString(JsonConfig.Options));
            }

            return 0;
        }

        private static JsonObject Error(JsonNode id, int code, string message) => new()
        {
            ["jsonrpc"] = "2.0",
            ["id"] = id?.DeepClone(),
            ["error"] = new JsonObject { ["code"] = code, ["message"] = message },
        };

        private readonly struct Result
        {
            internal Result(bool ok, JsonNode payload, int code, string message)
            {
                Ok = ok;
                Payload = payload;
                Code = code;
                Message = message;
            }

            internal bool Ok { get; }

            internal JsonNode Payload { get; }

            internal int Code { get; }

            internal string Message { get; }

            internal static Result Success(JsonNode payload) => new(true, payload, 0, null);

            internal static Result Failure(int code, string message) => new(false, null, code, message);
        }

        private static Result Dispatch(string method, JsonObject parameters)
        {
            switch (method)
            {
                case "initialize":
                    return Result.Success(new JsonObject
                    {
                        ["protocolVersion"] = ProtocolVersion,
                        ["capabilities"] = new JsonObject
                        {
                            ["tools"] = new JsonObject(),
                        },
                        ["serverInfo"] = new JsonObject
                        {
                            ["name"] = "officeai",
                            ["version"] = "1.0.0",
                        },
                    });

                case "ping":
                    return Result.Success(new JsonObject());

                case "tools/list":
                    return Result.Success(new JsonObject { ["tools"] = ToolList() });

                case "tools/call":
                    return CallTool(parameters);

                default:
                    return Result.Failure(-32601, "不支持的方法：" + method);
            }
        }

        /// <summary>MCP 的 tool 形状：name / description / inputSchema（就是 function 的 parameters）。</summary>
        private static JsonArray ToolList()
        {
            var registry = ToolRegistry.CreateDefault();
            var schemas = registry.BuildFunctionSchemas(host: "excel");
            var tools = new JsonArray();

            foreach (var node in schemas)
            {
                var function = node?["function"];
                if (function is null) continue;

                tools.Add(new JsonObject
                {
                    ["name"] = function["name"]?.ToString(),
                    ["description"] = function["description"]?.ToString(),
                    ["inputSchema"] = function["parameters"]?.DeepClone() ?? new JsonObject { ["type"] = "object" },
                });
            }

            return tools;
        }

        private static Result CallTool(JsonObject parameters)
        {
            var name = parameters?["name"]?.ToString();
            if (string.IsNullOrWhiteSpace(name))
            {
                return Result.Failure(-32602, "tools/call 缺少 name");
            }

            var args = parameters["arguments"] as JsonObject ?? new JsonObject();
            var endpoint = Endpoint.Load();
            var envelope = endpoint.CallTool(name!, args);

            if (envelope is null)
            {
                return Result.Success(Content("加载项返回了空响应", true));
            }

            var ok = envelope["ok"]?.GetValue<bool>() ?? false;
            var builder = new StringBuilder();

            if (envelope["plan"] is JsonArray plan)
            {
                foreach (var line in plan) builder.AppendLine(line?.ToString());
            }

            if (!ok)
            {
                builder.Append('[').Append(envelope["code"]?.ToString() ?? "error").Append("] ")
                    .Append(envelope["message"]?.ToString() ?? "执行失败").AppendLine();

                if (envelope["suggestion"] is not null) builder.Append("→ ").AppendLine(envelope["suggestion"]?.ToString());
            }

            if (envelope["detail"] is not null)
            {
                builder.AppendLine(envelope["detail"].ToJsonString(JsonConfig.Options));
            }

            return Result.Success(Content(builder.ToString().TrimEnd(), !ok));
        }

        /// <summary>MCP 的 content 块。text 走文本；模型读到的就是这段。</summary>
        private static JsonObject Content(string text, bool isError) => new()
        {
            ["content"] = new JsonArray
            {
                new JsonObject { ["type"] = "text", ["text"] = text },
            },
            ["isError"] = isError,
        };
    }
}
