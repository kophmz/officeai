namespace OfficeAI.Contracts.Model;

/// <summary>
/// 对话消息。字段名按 OpenAI 兼容格式，DeepSeek / vLLM / 任何兼容端点通用。
/// 三种角色各自只用其中部分字段，所以这里是一个扁平 record，不为每种角色建类型——
/// 建了反而要在序列化时丢掉一堆 null。
/// </summary>
public sealed record ChatMessage
{
    public const string System = "system";
    public const string User = "user";
    public const string Assistant = "assistant";
    public const string Tool = "tool";

    public required string Role { get; init; }

    /// <summary>纯文本内容。与 <see cref="Parts"/> 二选一——有 Parts 时序列化成数组。</summary>
    public string? Content { get; init; }

    /// <summary>
    /// 多模态内容（文本 + 图片）。OpenAI 协议里 content 可以是字符串，也可以是 parts 数组。
    /// 有值时就按数组发，Content 被忽略。
    /// </summary>
    public List<ChatPart>? Parts { get; init; }

    /// <summary>assistant 消息里的工具调用。</summary>
    public List<ToolCall>? ToolCalls { get; init; }

    /// <summary>tool 消息必须带这个，指回是哪一次调用。</summary>
    public string? ToolCallId { get; init; }

    /// <summary>
    /// 思考模式下的思维链。**带 tools 请求时必须原样回传**，否则官方会返回 400。
    /// 默认不开思考模式，所以平时是 null。
    /// </summary>
    public string? ReasoningContent { get; init; }

    public static ChatMessage SystemPrompt(string content) => new() { Role = System, Content = content };

    public static ChatMessage UserSays(string content) => new() { Role = User, Content = content };

    /// <summary>一条带图的消息：文本 + 若干 data URL 图。图直接内联，不依赖模型去抓外链。</summary>
    public static ChatMessage UserSees(string text, IEnumerable<string> imageDataUrls) => new()
    {
        Role = User,
        Parts = [new ChatPart { Type = "text", Text = text },
                 .. imageDataUrls.Select(url => new ChatPart { Type = "image_url", ImageUrl = url })],
    };

    public static ChatMessage AssistantSaid(
        string? content, List<ToolCall>? toolCalls = null, string? reasoning = null) =>
        new() { Role = Assistant, Content = content, ToolCalls = toolCalls, ReasoningContent = reasoning };

    public static ChatMessage ToolResult(string callId, string content) =>
        new() { Role = Tool, ToolCallId = callId, Content = content };
}

/// <summary>多模态内容的一段。type 只有 text / image_url 两种，别的用不上。</summary>
public sealed record ChatPart
{
    public required string Type { get; init; }
    public string? Text { get; init; }

    /// <summary>图片的 data URL（data:image/png;base64,...）。</summary>
    public string? ImageUrl { get; init; }
}

/// <summary>模型要求调用一个工具。</summary>
public sealed record ToolCall(string Id, string Name, string ArgumentsJson);

/// <summary>一次模型往返的结果。</summary>
public sealed record ModelTurn
{
    public string? Content { get; init; }
    public IReadOnlyList<ToolCall> ToolCalls { get; init; } = [];
    public string? FinishReason { get; init; }

    /// <summary>思考模式的思维链；关闭思考时为空。</summary>
    public string? ReasoningContent { get; init; }

    /// <summary>DeepSeek 会在 usage 里给 prompt/completion token 数，用来盯预算。</summary>
    public int? PromptTokens { get; init; }
    public int? CompletionTokens { get; init; }

    /// <summary>
    /// 命中上下文缓存的 token 数（DeepSeek 的 <c>prompt_cache_hit_tokens</c>）。
    /// 命中部分按缓存价计费、prefill 也快得多，所以这个数直接决定"多步任务贵不贵、慢不慢"。
    /// 别的供应商不给这两个字段，那就一直是 null——**null 和 0 不是一回事**，别混。
    /// </summary>
    public int? CacheHitTokens { get; init; }

    /// <summary>没命中、要现算的 token 数（<c>prompt_cache_miss_tokens</c>）。</summary>
    public int? CacheMissTokens { get; init; }

    public bool WantsTools => ToolCalls.Count > 0;
}

/// <summary>模型调用失败。<see cref="Retryable"/> 决定要不要再试。</summary>
public sealed class ModelException(string message, bool retryable, string? code = null, Exception? inner = null)
    : Exception(message, inner)
{
    /// <summary>HTTP 429 / 5xx / 超时 = 可重试；400 / 401 / 403 = 不可重试（改参数也没用，得改配置）。</summary>
    public bool Retryable { get; } = retryable;

    public string? Code { get; } = code;
}
