using System.Text.Json.Nodes;

namespace OfficeAI.Contracts;

/// <summary>
/// 工具返回信封（<c>officeai-tools.md</c> 第二节）。
/// 成功与失败共用一个类型——线上就是这个形状，拆成两个类型反而要写两次判别逻辑。
/// 用工厂方法构造，禁止直接 new 出半成品。
/// </summary>
public sealed record ToolEnvelope
{
    public bool Ok { get; init; }

    // ── 成功侧 ──
    /// <summary>工具名，回显请求里的 op。</summary>
    public string? Op { get; init; }

    /// <summary>给人看的一句话列表，必须能对上用户心智（"B2:D10 ← 9 个值"）。</summary>
    public IReadOnlyList<string>? Plan { get; init; }

    /// <summary>给模型和程序看，字段名固定，不许自由发挥。</summary>
    public JsonNode? Detail { get; init; }

    // ── 失败侧 ──
    /// <summary>见 <see cref="ErrorCodes"/>。</summary>
    public string? Code { get; init; }
    public string? Message { get; init; }

    /// <summary>模型下一步该干什么。不是给人看的安慰话。</summary>
    public string? Suggestion { get; init; }

    // ── 双侧共用 ──
    /// <summary>不阻断，但模型必须转述（见 <see cref="Warnings"/>）。</summary>
    public IReadOnlyList<string>? Warnings { get; init; }

    public static ToolEnvelope Success(
        string op,
        IEnumerable<string>? plan = null,
        JsonNode? detail = null,
        IEnumerable<string>? warnings = null) => new()
        {
            Ok = true,
            Op = op,
            Plan = plan?.ToArray(),
            Detail = detail,
            Warnings = warnings?.ToArray(),
        };

    public static ToolEnvelope Failure(
        string code,
        string message,
        string? suggestion = null,
        JsonNode? detail = null,
        IEnumerable<string>? warnings = null) => new()
        {
            Ok = false,
            Code = code,
            Message = message,
            Suggestion = suggestion,
            Detail = detail,
            Warnings = warnings?.ToArray(),
        };
}
