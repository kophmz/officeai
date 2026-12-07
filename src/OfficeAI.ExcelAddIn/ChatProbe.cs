using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Model;
using OfficeAI.Core.Pane;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// P2 的最小闭环：**模型自己决定调工具读表**，不再是"把 TSV 塞进提示词"。
    ///
    /// 走的是和 Bridge 完全同一个 <see cref="ChatRunner"/>（agent 循环、重试分层、声称校验、
    /// 重复调用检测全部生效），区别只在于工具由进程内 COM 执行而不是派给窗格。
    ///
    /// 端点来源：`logs/probe-model.json`（验收脚本的 mock）优先，否则
    /// <see cref="ModelConfig.FromEnvironment"/>（`~/.officeai/model.env`，即真实 DeepSeek）。
    /// 两条路共用同一份链路代码，`--real` 只是换个配置来源。
    /// </summary>
    internal static class ChatProbe
    {
        private static string ConfigPath
        {
            get { return Path.Combine(AppPaths.LogDir, "probe-model.json"); }
        }

        /// <summary>
        /// 模型要求调工具时，由调用方 marshal 回 Excel 主线程执行（COM 是 STA）。
        /// </summary>
        public static Task<JsonObject> RunAsync(Func<ToolCall, ToolEnvelope> onExcelThread) =>
            RunAsync(
                "先调用 read_selection 读取当前选区，然后用一句话说明里面有什么。"
                + "不要凭猜测回答，也不要编造没有出现的数据。",
                null, null,
                onExcelThread);

        /// <summary>
        /// 写场景：**模型自己决定用 apply_ops 改表**，不是我们替它拼参数。
        /// 这是 P3 与 P2 的分水岭——工具能写，和模型会用工具写，是两件事。
        /// </summary>
        public static Task<JsonObject> RunWriteAsync(Func<ToolCall, ToolEnvelope> onExcelThread) =>
            RunAsync(
                "在 H1 单元格写入文本「测试通过」。可以先用预演看清会改哪儿，再真正提交；"
                + "改完用一句话说明结果，不要编造没有发生的事。",
                null, null,
                onExcelThread);

        /// <summary>
        /// 对话页用：intent 就是用户原话，走同一个 agent 循环。
        /// **不做"这是测试还是真实使用"的区分**——两边跑的是同一条路径，
        /// 否则验的东西和用户用的东西就不是一个东西了。
        /// </summary>
        public static Task<JsonObject> RunChatAsync(
            string text,
            IReadOnlyList<ChatTurn> history,
            string context,
            Func<ToolCall, ToolEnvelope> onExcelThread,
            Func<AgentStep, Task> onStep = null) => RunAsync(text, history, context, onExcelThread, onStep);

        /// <summary>
        /// <paramref name="history"/> 只放**文字**：上一轮说过的话。
        /// 不带 tool_calls / tool 消息——它们必须严格配对，裁到半路就会 400。
        /// 没有历史的话，用户说"再加个边框"时模型不知道"再"指的是哪块。
        /// </summary>
        public static async Task<JsonObject> RunAsync(
            string intent,
            IReadOnlyList<ChatTurn> history,
            string context,
            Func<ToolCall, ToolEnvelope> onExcelThread,
            Func<AgentStep, Task> onStep = null)
        {
            var config = LoadProbeConfig();
            if (config == null)
            {
                return new JsonObject
                {
                    ["ok"] = false,
                    ["skipped"] = true,
                    ["reason"] = "no_probe_endpoint",
                };
            }

            var stopwatch = Stopwatch.StartNew();
            try
            {
                // 必须在任何 HttpClient 之前：net472 默认协议不含 TLS 1.2 时，
                // 报出来的是"未能创建 SSL/TLS 安全通道"，看不出是这个原因。
                CoreNet.EnsureTls();

                var log = new CoreLog(AppPaths.LogDir);

                // 先探一次端点（0 token）：模型调用失败时，日志里要能直接看出是 DNS/代理/TLS 哪一层，
                // 而不是只有一句"发送请求时出错"。
                ProbeNetwork(config);

                var settings = new ModelSettings(log, config);

                using (var handler = new HttpClientHandler())
                {
                    // loopback mock 必须直连：本机有透明代理，走代理会把 127.0.0.1 拦掉。
                    if (config.IsLocalEndpoint) handler.UseProxy = false;

                    using (var http = new HttpClient(handler))
                    {
                        IChatClient client = new ChatClient(settings, http, log);
                        var runner = new ChatRunner(client, ExcelTools.Registry, log);

                        var outcome = await runner.RunAsync(
                                intent: intent,
                                context: context,
                                dispatch: (call, index, ct) => Task.FromResult(onExcelThread(call)),
                                onLog: message =>
                                {
                                    Diag.Write("tool_log", row => { row["message"] = message; });
                                    return Task.CompletedTask;
                                },
                                ct: CancellationToken.None,
                                history: history,
                                host: ToolHosts.Excel,
                                onStep: onStep)
                            .ConfigureAwait(false);

                        stopwatch.Stop();

                        var reply = outcome.Reply;
                        var text = reply.Ok
                            ? (reply.Plan is { Count: > 0 } ? string.Join("\n", reply.Plan) : "（模型没有返回内容）")
                            : (reply.Message ?? "工具链失败");

                        return new JsonObject
                        {
                            ["ok"] = reply.Ok,
                            ["skipped"] = false,
                            ["source"] = config.IsLocalEndpoint ? "loopback_mock" : "configured",
                            ["model"] = config.Model,
                            ["reply"] = text,
                            ["tool_calls"] = outcome.ToolCalls,
                            ["steps"] = outcome.Steps,
                            // 界面上的「已完成 · N 个步骤」与用量 chip 用的就是这两项
                            ["trace"] = PaneSupport.TraceJson(outcome.Trace),
                            ["prompt_tokens"] = outcome.PromptTokens,
                            ["completion_tokens"] = outcome.CompletionTokens,
                            // 「已应用 N 项修改 [撤销]」的数据源：哪几批落了盘、改了几项、能不能撤
                            ["write_batches"] = PaneSupport.BatchJson(outcome.WriteBatches),
                            ["applied_ops"] = outcome.AppliedOps,
                            ["overwrote"] = outcome.OverwroteOps,
                            ["undo_truncated"] = outcome.UndoTruncated,
                            // 拆账：模型往返 vs 工具执行。只报总耗时没法定位是谁慢。
                            ["model_ms"] = outcome.ModelMs,
                            ["tool_ms"] = outcome.ToolMs,
                            // null = 这个供应商不给缓存字段；0 = 给了但一次没命中。两者要分清
                            ["cache_hit_tokens"] = outcome.CacheHitTokens,
                            ["cache_miss_tokens"] = outcome.CacheMissTokens,
                            ["out_of_steps"] = outcome.OutOfSteps,
                            ["code"] = reply.Code,
                            ["implemented_tools"] = new JsonArray(
                                Array.ConvertAll(ExcelTools.Implemented, t => (JsonNode)JsonValue.Create(t)!)),
                            ["elapsed_ms"] = stopwatch.ElapsedMilliseconds,
                        };
                    }
                }
            }
            catch (Exception ex)
            {
                Diag.Error("chat_probe", ex);
                return new JsonObject
                {
                    ["ok"] = false,
                    ["skipped"] = false,
                    ["reason"] = "error",
                    ["error"] = ex.Message,
                    ["elapsed_ms"] = stopwatch.ElapsedMilliseconds,
                };
            }
        }

        /// <summary>
        /// 打一次 <c>GET {base}/models</c>（0 token），把状态码或完整异常链写进日志。
        /// 存在的理由：<c>HttpRequestException.Message</c> 只有"发送请求时出错"，
        /// 内层才分得出是 DNS、代理还是 TLS —— 而这三种的修法完全不同。
        /// </summary>
        private static void ProbeNetwork(ModelConfig config)
        {
            var url = config.BaseUrl.TrimEnd('/') + "/models";

            try
            {
                using (var handler = new HttpClientHandler())
                using (var http = new HttpClient(handler))
                {
                    http.Timeout = TimeSpan.FromSeconds(15);

                    using (var request = new HttpRequestMessage(HttpMethod.Get, url))
                    {
                        if (!string.IsNullOrWhiteSpace(config.ApiKey))
                        {
                            request.Headers.Authorization =
                                new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", config.ApiKey);
                        }

                        var response = http.SendAsync(request).GetAwaiter().GetResult();
                        var status = (int)response.StatusCode;
                        Diag.Write("net_probe", row =>
                        {
                            row["url"] = url;
                            row["status"] = status;
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                var chain = new System.Text.StringBuilder();
                for (var e = ex; e != null; e = e.InnerException)
                {
                    chain.Append(e.GetType().Name).Append(": ").Append(e.Message).Append(" | ");
                }

                Diag.Write("net_probe_failed", row =>
                {
                    row["url"] = url;
                    row["error"] = chain.ToString();
                });
            }
        }

        private static ModelConfig LoadProbeConfig()
        {
            if (File.Exists(ConfigPath))
            {
                try
                {
                    var root = JsonNode.Parse(File.ReadAllText(ConfigPath)) as JsonObject;
                    var baseUrl = root?["base_url"]?.GetValue<string>();
                    if (string.IsNullOrWhiteSpace(baseUrl)) return null;

                    return new ModelConfig
                    {
                        BaseUrl = baseUrl!,
                        Model = root?["model"]?.GetValue<string>() ?? "mock-model",
                        ApiKey = root?["api_key"]?.GetValue<string>() ?? string.Empty,
                        MaxTokens = 512,
                        Temperature = 0,
                    };
                }
                catch (Exception ex)
                {
                    Diag.Error("probe_config", ex);
                    return null;
                }
            }

            // 没有 mock 配置就走正常配置（model.env / 环境变量）。
            var configured = ModelConfig.FromEnvironment();
            return configured.Validate() == null ? configured : null;
        }
    }
}
