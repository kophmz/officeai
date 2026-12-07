using OfficeAI.Contracts.Model;
using OfficeAI.Core.Model;

namespace OfficeAI.Tests;

/// <summary>
/// 历史压缩。这里最容易错的两处：切点切断了 tool 配对（下一轮 400），
/// 以及摘要失败时把历史整段丢掉（模型立刻忘了之前确认过什么）。
/// </summary>
public sealed class ContextCompactorTests
{
    /// <summary>中文 3 字节/字，凑体积最快。</summary>
    private static string Big(int chars = 4000) => new('长', chars);

    /// <summary>system + N 轮问答 + 当前提问，最后这条必须被保留（它就是用户这次要干的事）。</summary>
    private static List<ChatMessage> History(int turns, int charsPerTurn = 4000)
    {
        var list = new List<ChatMessage> { ChatMessage.SystemPrompt("系统提示词：宿主是 Excel") };
        for (var i = 0; i < turns; i++)
        {
            list.Add(ChatMessage.UserSays($"第 {i} 问：{Big(charsPerTurn)}"));
            list.Add(ChatMessage.AssistantSaid($"第 {i} 答：{Big(charsPerTurn)}"));
        }
        list.Add(ChatMessage.UserSays("当前这一问：把 B2 加粗"));
        return list;
    }

    private static Func<string, CancellationToken, Task<string?>> Fixed(string? summary, Action? onCall = null) =>
        (_, _) =>
        {
            onCall?.Invoke();
            return Task.FromResult(summary);
        };

    [Fact]
    public async Task SmallHistory_NotCompacted()
    {
        var messages = new List<ChatMessage>
        {
            ChatMessage.SystemPrompt("sys"),
            ChatMessage.UserSays("你好"),
            ChatMessage.AssistantSaid("在"),
            ChatMessage.UserSays("把 A1 改成 1"),
        };

        var result = await ContextCompactor.CompactAsync(messages, Fixed("不该被调用"), CancellationToken.None);

        Assert.False(result.Compacted);
        Assert.Same(messages, result.Messages);
        Assert.Equal(0, result.FoldedCount);
    }

    [Fact]
    public async Task LargeHistory_CompactsAndKeepsSystemAndCurrentAsk()
    {
        var messages = History(8);
        var calls = 0;

        var result = await ContextCompactor.CompactAsync(messages, Fixed("摘要正文", () => calls++), CancellationToken.None);

        Assert.True(result.Compacted);
        Assert.Equal(1, calls);
        Assert.Equal("系统提示词：宿主是 Excel", result.Messages[0].Content);
        Assert.Equal(ChatMessage.System, result.Messages[0].Role);
        Assert.Contains(result.Messages, m => m.Content?.Contains(ContextCompactor.SummaryPrefix) == true);
        Assert.Equal("当前这一问：把 B2 加粗", result.Messages[^1].Content);
        Assert.True(result.FoldedCount > 0);
        Assert.True(ContextCompactor.TotalBytes(result.Messages) < result.BeforeBytes);
    }

    [Fact]
    public async Task DigestGoesToModel_NotRawHistory()
    {
        var messages = History(8);
        string? seen = null;

        await ContextCompactor.CompactAsync(messages,
            (digest, _) => { seen = digest; return Task.FromResult<string?>("ok"); },
            CancellationToken.None);

        Assert.NotNull(seen);
        Assert.Contains("用户：", seen);
        Assert.Contains("助手：", seen);
        Assert.True(seen!.Length <= 13000, $"摘要输入不该超过上限，实际 {seen.Length}");
    }

    [Fact]
    public async Task SummaryFailure_FallsBackToMechanical_StillCompacts()
    {
        var messages = History(8);

        var result = await ContextCompactor.CompactAsync(messages, Fixed(null), CancellationToken.None);

        Assert.True(result.Compacted);
        var summary = result.Messages.First(m => m.Content?.Contains(ContextCompactor.MechanicalPrefix) == true);
        Assert.Contains("共 ", summary.Content);
        Assert.Equal("当前这一问：把 B2 加粗", result.Messages[^1].Content);
    }

    [Fact]
    public async Task SummaryThrows_FallsBackToMechanical_DoesNotFailRun()
    {
        var messages = History(8);

        var result = await ContextCompactor.CompactAsync(messages,
            (_, _) => throw new ModelException("boom", retryable: true),
            CancellationToken.None);

        Assert.True(result.Compacted);
        Assert.Contains(result.Messages, m => m.Content?.Contains(ContextCompactor.MechanicalPrefix) == true);
    }

    [Fact]
    public async Task SummaryCancelled_Propagates()
    {
        var messages = History(8);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            ContextCompactor.CompactAsync(messages,
                (_, _) => throw new OperationCanceledException(),
                CancellationToken.None));
    }

    [Fact]
    public async Task OverlongSummary_IsTruncated()
    {
        var messages = History(8);

        var result = await ContextCompactor.CompactAsync(messages, Fixed(new string('摘', 2000)), CancellationToken.None);

        var message = result.Messages.First(m => m.Content?.Contains(ContextCompactor.SummaryPrefix) == true);
        // 摘要后面可能合并了紧随的 user 消息，所以只看第一段
        var body = message.Content![(ContextCompactor.SummaryPrefix.Length + 1)..].Split("\n\n")[0];
        Assert.EndsWith("…", body);
        Assert.Equal(ContextCompactor.SummaryMaxChars + 1, body.Length);
    }

    [Fact]
    public async Task SummaryAndNextUser_AreMergedToAvoidTwoUserTurns()
    {
        var messages = History(8);

        var result = await ContextCompactor.CompactAsync(messages, Fixed("要点一"), CancellationToken.None);

        // 摘要后面紧跟的必须不是另一条 user（有的端点要求角色交替）
        for (var i = 1; i < result.Messages.Count - 1; i++)
        {
            var bothUser = result.Messages[i].Role == ChatMessage.User
                && result.Messages[i + 1].Role == ChatMessage.User;
            Assert.False(bothUser, $"第 {i} 与 {i + 1} 条都是 user");
        }
    }

    [Fact]
    public void FindCut_AlwaysLandsOnUserBoundary()
    {
        var messages = History(12, 2000);

        var cut = ContextCompactor.FindCut(messages, ContextCompactor.KeepBytes);

        Assert.True(cut > 1);
        Assert.Equal(ChatMessage.User, messages[cut].Role);
    }

    [Fact]
    public void FindCut_RefusesWhenOnlyCutWouldBreakAPair()
    {
        // 唯一靠后的"边界"是一个 assistant(tool_calls) + tool 结果，
        // 从任何位置切都会把这一对分开 —— 宁可不压。
        var messages = new List<ChatMessage>
        {
            ChatMessage.SystemPrompt("sys"),
            ChatMessage.UserSays("旧问题"),
            ChatMessage.AssistantSaid(null, [new ToolCall("c1", "read_range", "{}")]),
            ChatMessage.ToolResult("c1", Big(60000)),
            ChatMessage.UserSays("当前"),
        };

        var cut = ContextCompactor.FindCut(messages, ContextCompactor.KeepBytes);

        Assert.Equal(1, cut);
    }

    [Fact]
    public void ByteSize_CountsPartsAndToolArguments()
    {
        var withParts = ChatMessage.UserSees("看这张图", ["data:image/png;base64,AAAA"]);
        var withCalls = ChatMessage.AssistantSaid(null, [new ToolCall("c1", "write_range", "{\"range\":\"A1\"}")]);

        Assert.True(ContextCompactor.ByteSize(withParts) > "看这张图".Length);
        Assert.True(ContextCompactor.ByteSize(withCalls) > 0);
    }
}
