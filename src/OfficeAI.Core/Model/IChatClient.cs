using System.Text.Json.Nodes;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Core.Model;

/// <summary>
/// 模型的最小接口。存在的唯一理由：让 agent 循环能脱离网络测 ——
/// 循环里最容易写错的是「什么时候停、失败了怎么退」，那部分和 HTTP 一点关系都没有。
/// 与 Bridge 的同名接口语义一致，搬到进程内后由 ChatClient 实现。
/// </summary>
public interface IChatClient
{
    /// <param name="model">覆盖配置里的模型名；null = 用配置的默认模型。</param>
    Task<ModelTurn> CompleteAsync(
        IReadOnlyList<ChatMessage> messages,
        JsonArray? tools,
        string? model,
        CancellationToken ct);
}
