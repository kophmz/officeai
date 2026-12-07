using System.ComponentModel;
using System.Text.Json.Serialization;

namespace OfficeAI.Contracts;

/// <summary>
/// 一轮对话。只有角色和文字。
///
/// 为什么历史里不带工具往返（<c>tool_calls</c> / <c>tool</c> 必须严格配对，
/// 裁到一半就 400）——那是 <see cref="OfficeAI.Core.Model.ChatRunner"/> 的规矩，
/// 这里只负责"存得下、读得回"。
/// </summary>
public sealed record ChatTurn
{
    /// <summary>user 或 assistant。其他值按 user 处理（宁可多说一句，也不要丢掉上下文）。</summary>
    [Description("user 或 assistant")]
    public required string Role { get; init; }

    public required string Content { get; init; }

    /// <summary>
    /// 会话内的序号（0 起）。ADR-048 起：一条记录 = 一行 JSONL，
    /// <c>seq</c> 单调递增，排序不依赖写入顺序。
    /// </summary>
    public int Seq { get; init; }

    /// <summary>
    /// 说话时间（UTC ISO，如 <c>2026-11-10T12:30:05.795Z</c>）。面板靠它显示
    /// 「今天 14:32 / 昨天」，也是"这条是历史还是刚说的"的唯一判据。
    /// 只给 UI，<see cref="OfficeAI.Core.Model.ChatRunner"/> 不会把它塞进模型消息。
    /// </summary>
    public string? Ts { get; init; }

    /// <summary>
    /// 发出那一刻的选区 / 附件 / 队列只读快照（JSON 字符串，ADR-054 收尾）。
    /// 只给 UI 回显历史气泡用：**不许进模型消息**——ChatRunner 组装 messages 时只用
    /// Role/Content，这里存的是界面事实，不是上下文。
    /// 存字符串而不是 JsonObject：Contracts 不依赖序列化节点的形状，
    /// jsonl 一行一个 JSON 对象，坏值在宿主侧解析失败就当没有。
    /// </summary>
    [JsonIgnore]
    public string? Meta { get; init; }

    /// <summary>计算属性，不是线上字段：写进 chat-history.json 只是噪音，回读时也会被忽略。</summary>
    [JsonIgnore]
    public bool FromAssistant => string.Equals(Role, "assistant", StringComparison.OrdinalIgnoreCase);
}
