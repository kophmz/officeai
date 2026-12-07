using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;

namespace OfficeAI.Tests;

/// <summary>
/// 线上字段名锁定。契约是 wire format，改个大小写就是破坏性变更——
/// 这些断言是唯一能挡住"顺手重命名"的东西。
/// </summary>
public sealed class ContractJsonTests
{
    [Fact]
    public void 失败信封的字段名与省略规则()
    {
        var json = JsonConfig.Serialize(ToolEnvelope.Failure(
            ErrorCodes.NeedFix,
            "3 个 op 无法执行",
            suggestion: "按 failures 修正后重提",
            detail: new JsonObject { ["failures"] = new JsonArray() }));

        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.False(root.GetProperty("ok").GetBoolean());
        Assert.Equal("need_fix", root.GetProperty("code").GetString());
        Assert.Equal("3 个 op 无法执行", root.GetProperty("message").GetString());
        Assert.True(root.TryGetProperty("detail", out _));

        // 成功侧字段在失败信封里必须不存在，而不是存在且为 null
        Assert.False(root.TryGetProperty("plan", out _));
        Assert.False(root.TryGetProperty("op", out _));
    }

    [Fact]
    public void ChatTurn_反序列化按角色判定()
    {
        // 历史里只存"角色 + 文字"，多轮往返的工具流水不落盘（裁半路会让模型 400）。
        // FromAssistant 是计算属性：读回来的 JSON 里没有它，也得能正确判出来。
        var turn = JsonConfig.Deserialize<ChatTurn>("""{"role":"assistant","content":"已加粗 B2:B3"}""");

        Assert.NotNull(turn);
        Assert.True(turn!.FromAssistant);
        Assert.Equal("已加粗 B2:B3", turn.Content);

        var user = JsonConfig.Deserialize<ChatTurn>("""{"role":"user","content":"把 B2:B3 加粗"}""");
        Assert.False(user!.FromAssistant);
    }

    [Fact]
    public void 中文不被转义()
    {
        var json = JsonConfig.Serialize(ToolEnvelope.Success("read_range", ["读取 A1:D20，共 5 行"]));

        Assert.Contains("读取 A1:D20，共 5 行", json);
        Assert.DoesNotContain("\\u", json);
    }

    [Theory]
    [InlineData(ErrorCodes.NeedFix, true)]
    [InlineData(ErrorCodes.Busy, true)]
    [InlineData(ErrorCodes.InvalidRange, true)]
    [InlineData(ErrorCodes.Timeout, false)]
    [InlineData(ErrorCodes.CellLocked, false)]
    [InlineData(ErrorCodes.NeedConfirm, false)]
    public void 可重试判定与错误码表一致(string code, bool expected)
    {
        Assert.Equal(expected, ErrorCodes.IsRetryable(code));
        Assert.True(ErrorCodes.IsKnown(code));
    }
}
