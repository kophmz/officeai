using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Core.Model;

/// <summary>
/// 模型客户端。走 OpenAI 兼容的 <c>/chat/completions</c>——DeepSeek、vLLM、其它兼容端点共用一套代码。
///
/// 三条约定：
/// 1. **原生 function calling**（<c>tools</c> + <c>tool_choice</c>），不做"让模型输出 JSON 再解析"那种土办法——
///    后者要靠正则从自由文本里抠，语法错了只能整体重试；
/// 2. `temperature = 0`：工具调用要可复现，不要创造力；
/// 3. 错误分两类：429/5xx/网络 = 可重试；400/401/403 = 不可重试（改参数没用，得改配置）。
/// </summary>
public sealed class ChatClient(ModelSettings settings, HttpClient http, CoreLog log) : IChatClient
{
    /// <summary>
    /// 类一被碰到就把 TLS 1.2 打开。**不能放在构造函数里**——构造函数可能在线程池上跑，
    /// 而 ServicePointManager 是进程级设置，越早越稳。
    /// </summary>
    static ChatClient()
    {
        CoreNet.EnsureTls();
    }

    /// <summary>每次都是最新配置——窗格保存设置后立刻生效，不用重启。</summary>
    public ModelConfig Config => settings.Current;

    public async Task<ModelTurn> CompleteAsync(
        IReadOnlyList<ChatMessage> messages,
        JsonArray? tools,
        string? model,
        CancellationToken ct)
    {
        var cfg = Config;
        var payload = BuildPayload(cfg, messages, tools, model);
        using var request = new HttpRequestMessage(HttpMethod.Post, $"{cfg.BaseUrl}/chat/completions")
        {
            Content = new StringContent(payload.ToJsonString(CoreJson.Options), Encoding.UTF8, "application/json"),
        };

        if (cfg.HasKey)
        {
            request.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", cfg.ApiKey);
        }

        HttpResponseMessage response;
        try
        {
            response = await http.SendAsync(request, ct).ConfigureAwait(false);
        }
        catch (TaskCanceledException) when (!ct.IsCancellationRequested)
        {
            throw new ModelException("模型请求超时", retryable: true, code: "timeout");
        }
        catch (HttpRequestException ex)
        {
            throw new ModelException($"连不上模型端点：{ex.Message}", retryable: true, code: "network", inner: ex);
        }

        var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

        if (!response.IsSuccessStatusCode)
        {
            var (message, code) = ParseError(body, response.StatusCode);
            // HttpStatusCode.TooManyRequests 是 .NET Core 才有的枚举值。
            var retryable = (int)response.StatusCode == 429
                || response.StatusCode == HttpStatusCode.InternalServerError
                || response.StatusCode == HttpStatusCode.BadGateway
                || response.StatusCode == HttpStatusCode.ServiceUnavailable
                || response.StatusCode == HttpStatusCode.GatewayTimeout;

            // key 相关的错误只报"key 有问题"，绝不把 key 本身写进日志
            log.Warn("模型返回 {Status} code={Code}：{Message}", (int)response.StatusCode, code ?? string.Empty, message);
            throw new ModelException($"模型端点返回 {(int)response.StatusCode}：{message}", retryable, code);
        }

        return ParseTurn(body);
    }

    private static readonly string[] ProtectedKeys =
        ["model", "messages", "tools", "tool_choice", "stream"];

    /// <summary>把 extra_body 合并进请求体。核心字段一律忽略——宁可少一个参数，不可被悄悄改模型。</summary>
    private void MergeExtraBody(JsonObject payload, string? extraBody)
    {
        if (string.IsNullOrWhiteSpace(extraBody)) return;

        JsonObject? patch;
        try
        {
            patch = JsonNode.Parse(extraBody!) as JsonObject;
        }
        catch (JsonException ex)
        {
            // 配置非法时 Validate() 已经拦过，这里只兜底不让它炸掉整个请求
            log.Warn("extra_body 不是合法 JSON，已忽略：{Message}", ex.Message);
            return;
        }

        if (patch is null)
        {
            log.Warn("extra_body 必须是 JSON 对象，已忽略");
            return;
        }

        var skipped = new List<string>();
        foreach (var pair in patch)
        {
            var key = pair.Key;
            var value = pair.Value;
            if (ProtectedKeys.Contains(key, StringComparer.Ordinal))
            {
                skipped.Add(key);
                continue;
            }

            payload[key] = value?.DeepClone();
        }

        if (skipped.Count > 0)
        {
            log.Warn("extra_body 里这些键被忽略（会破坏表单语义）：{Keys}", string.Join(", ", skipped));
        }
    }

    private JsonObject BuildPayload(
        ModelConfig config, IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model)
    {
        var payload = new JsonObject
        {
            ["model"] = string.IsNullOrWhiteSpace(model) ? config.Model : model,
            ["messages"] = SerializeMessages(messages),
            ["temperature"] = config.Temperature,
            ["max_tokens"] = config.MaxTokens,
            ["stream"] = false,
        };

        // 默认显式关掉思考模式。三个理由，都是硬的：
        // 1) 思考模式**忽略 temperature**，而我们的工具调用必须是可复现的（温度 0 才有意义）；
        // 2) 带 tools 时官方要求把每轮的 reasoning_content 原样回传，否则 400 —— 我们没存这个字段；
        // 3) 工具调用的答案很短，思考 token 纯属花钱买延迟。
        payload["thinking"] = new JsonObject { ["type"] = "disabled" };

        // 厂商私有参数（extra_body）最后合并，所以它能覆盖上面的 thinking —— 这是有意的：
        // 用户想自己开思考模式就填 {"thinking":{"type":"enabled"}}。
        // 但核心字段不许被覆盖，否则表单里填的模型/消息会被悄悄改掉。
        MergeExtraBody(payload, config.ExtraBody);

        if (tools is { Count: > 0 })
        {
            payload["tools"] = tools.DeepClone();
            payload["tool_choice"] = "auto";
        }

        return payload;
    }

    /// <summary>
    /// 手工拼 messages：不能直接序列化 <see cref="ChatMessage"/>——
    /// snake_case 命名策略会把 <c>ToolCallId</c> 变成 <c>tool_call_id</c>（对的），
    /// 但 <c>ToolCalls</c> 里的 arguments 是**字符串**而不是对象，序列化方向必须自己控制。
    /// </summary>
    private static JsonArray SerializeMessages(IReadOnlyList<ChatMessage> messages)
    {
        var array = new JsonArray();
        foreach (var message in messages)
        {
            var node = new JsonObject { ["role"] = message.Role };

            if (message.Parts is { Count: > 0 })
            {
                // 多模态：content 是数组，图片走 image_url
                var parts = new JsonArray();
                foreach (var part in message.Parts)
                {
                    parts.Add(part.Type switch
                    {
                        "text" => new JsonObject { ["type"] = "text", ["text"] = part.Text ?? string.Empty },
                        "image_url" => new JsonObject
                        {
                            ["type"] = "image_url",
                            ["image_url"] = new JsonObject { ["url"] = part.ImageUrl },
                        },
                        _ => new JsonObject { ["type"] = "text", ["text"] = part.Text ?? string.Empty },
                    });
                }
                node["content"] = parts;
            }
            // assistant 带 tool_calls 时 content 允许为 null，其它角色必须有 content
            else if (message.Content is not null) node["content"] = message.Content;
            else if (message.Role != ChatMessage.Assistant) node["content"] = string.Empty;

            if (message.ToolCallId is not null) node["tool_call_id"] = message.ToolCallId;

            // 带 tools 时官方要求把思维链原样回传，缺了会 400
            if (message.ReasoningContent is not null) node["reasoning_content"] = message.ReasoningContent;

            if (message.ToolCalls is { Count: > 0 })
            {
                var calls = new JsonArray();
                foreach (var call in message.ToolCalls)
                {
                    calls.Add(new JsonObject
                    {
                        ["id"] = call.Id,
                        ["type"] = "function",
                        ["function"] = new JsonObject
                        {
                            ["name"] = call.Name,
                            // arguments 在协议里是 JSON **字符串**，不是对象——这里拼错是最常见的 400
                            ["arguments"] = call.ArgumentsJson,
                        },
                    });
                }
                node["tool_calls"] = calls;
            }

            array.Add(node);
        }

        return array;
    }

    public static ModelTurn ParseTurn(string body)
    {
        JsonNode? root;
        try
        {
            root = JsonNode.Parse(body);
        }
        catch (JsonException ex)
        {
            throw new ModelException($"模型返回的不是 JSON：{ex.Message}", retryable: true, code: "bad_response", inner: ex);
        }

        var message = root?["choices"]?[0]?["message"];
        if (message is null)
        {
            throw new ModelException("模型返回里没有 choices[0].message", retryable: true, code: "bad_response");
        }

        var calls = new List<ToolCall>();
        if (message["tool_calls"] is JsonArray array)
        {
            foreach (var item in array)
            {
                var id = item?["id"]?.GetValue<string>();
                var name = item?["function"]?["name"]?.GetValue<string>();
                if (id is null || name is null)
                {
                    throw new ModelException("模型返回的 tool_call 缺 id 或 name", retryable: true, code: "bad_tool_call");
                }

                // arguments 可能是对象也可能是字符串，两种都接住——不同兼容实现不一致
                var arguments = item?["function"]?["arguments"];
                var raw = arguments switch
                {
                    JsonValue v when v.TryGetValue<string>(out var text) => text,
                    null => "{}",
                    _ => arguments.ToJsonString(),
                };

                calls.Add(new ToolCall(id, name, string.IsNullOrWhiteSpace(raw) ? "{}" : raw));
            }
        }

        var content = message["content"] is JsonValue c && c.TryGetValue<string>(out var text2) ? text2 : null;
        var reasoning = message["reasoning_content"] is JsonValue rc && rc.TryGetValue<string>(out var rt) ? rt : null;

        return new ModelTurn
        {
            Content = content,
            ToolCalls = calls,
            FinishReason = root?["choices"]?[0]?["finish_reason"]?.GetValue<string>(),
            ReasoningContent = reasoning,
            PromptTokens = root?["usage"]?["prompt_tokens"]?.GetValue<int>(),
            CompletionTokens = root?["usage"]?["completion_tokens"]?.GetValue<int>(),
            CacheHitTokens = root?["usage"]?["prompt_cache_hit_tokens"]?.GetValue<int>(),
            CacheMissTokens = root?["usage"]?["prompt_cache_miss_tokens"]?.GetValue<int>(),
        };
    }

    private static (string Message, string? Code) ParseError(string body, HttpStatusCode status)
    {
        try
        {
            var root = JsonNode.Parse(body);
            var error = root?["error"];
            var message = error?["message"]?.GetValue<string>();
            var code = error?["code"]?.ToString();
            if (!string.IsNullOrWhiteSpace(message)) return (message!, code);
        }
        catch (JsonException)
        {
            // 端点返回了非 JSON 的错误页（网关/反代常见），退回到状态码
        }

        return ($"HTTP {(int)status}", null);
    }
}
