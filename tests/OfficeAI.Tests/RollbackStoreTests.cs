using OfficeAI.Core;
using Xunit;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-054：回退点只存凭据、不存整篇快照。
///
/// 这几条钉的是**凭据的生命周期**：留几个、重开面板还在不在、回滚之后能不能再点。
/// 三条都属于「按钮上写的和实际能做到的是不是一回事」，所以宁可在这里钉死。
/// </summary>
public class RollbackStoreTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(), "officeai-rollback-tests-" + Guid.NewGuid().ToString("N"));

    private RollbackStore NewStore() => new(_root);

    private static RollbackPoint Point(int turn, params string[] ids) => new()
    {
        Turn = turn,
        Host = "excel",
        Ids = [.. ids],
        Ts = "2026-11-11T05:00:00.000Z",
    };

    public void Dispose()
    {
        try { Directory.Delete(_root, true); }
        catch (Exception) { }
    }

    [Fact]
    public void 同一轮重复记只留最新一份()
    {
        var store = NewStore();
        store.Append("c1", Point(3, "batch-a"));
        store.Append("c1", Point(3, "batch-b"));

        var points = store.List("c1");
        Assert.Single(points);
        Assert.Equal("batch-b", points[0].Ids[0]);
    }

    [Fact]
    public void 只留最近五个且丢掉最早的那个()
    {
        var store = NewStore();
        for (var turn = 0; turn < RollbackStore.MaxPoints + 2; turn++)
            store.Append("c1", Point(turn, "batch-" + turn));

        var points = store.List("c1");
        Assert.Equal(RollbackStore.MaxPoints, points.Count);
        // 最早的 0 / 1 被挤掉，剩下 2..6，顺序仍是由早到晚
        Assert.Equal(2, points[0].Turn);
        Assert.Equal(6, points[^1].Turn);
    }

    [Fact]
    public void 换一个store实例也读得回来()
    {
        NewStore().Append("c1", new RollbackPoint
        {
            Turn = 1,
            Host = "word",
            Ids = ["hu-1"],
            Units = 2,
            Digest = "abcdef0123456789",
            Chars = 120,
            Paragraphs = 7,
        });

        var back = NewStore().For("c1", 1);
        Assert.NotNull(back);
        Assert.Equal("word", back!.Host);
        Assert.Equal(2, back.Units);
        Assert.Equal("abcdef0123456789", back.Digest);
        Assert.Equal(7, back.Paragraphs);
        Assert.True(back.Reversible);
    }

    [Fact]
    public void 没有可退凭据的点不落盘()
    {
        var store = NewStore();
        store.Append("c1", new RollbackPoint { Turn = 0, Host = "word" });

        Assert.Empty(store.List("c1"));
        Assert.Null(store.For("c1", 0));
    }

    [Fact]
    public void 回滚之后该点及之后一并作废()
    {
        var store = NewStore();
        store.Append("c1", Point(0, "a"));
        store.Append("c1", Point(1, "b"));
        store.Append("c1", Point(2, "c"));

        // 退到第 1 轮之前：1 和 2 都是被丢掉的未来
        Assert.Equal(2, store.DropFrom("c1", 1));

        var left = store.List("c1");
        Assert.Single(left);
        Assert.Equal(0, left[0].Turn);
        // 再点一次不该还有东西可退
        Assert.Null(store.For("c1", 1));
    }

    [Fact]
    public void 坏文件当空而不是抛异常()
    {
        var store = NewStore();
        store.Append("c1", Point(0, "a"));

        // 断电留下半个 JSON 的等价物
        File.WriteAllText(store.PathFor("c1"), "[{\"turn\":0,\"host\":");

        Assert.Empty(store.List("c1"));
        // 还能继续用：下一次 Append 覆盖写
        store.Append("c1", Point(1, "b"));
        Assert.Single(store.List("c1"));
    }

    [Fact]
    public void 两个会话的回退点互不串()
    {
        var store = NewStore();
        store.Append("c1", Point(0, "a"));
        store.Append("c2", Point(0, "b"));

        Assert.Equal("a", store.List("c1")[0].Ids[0]);
        Assert.Equal("b", store.List("c2")[0].Ids[0]);
    }
}
