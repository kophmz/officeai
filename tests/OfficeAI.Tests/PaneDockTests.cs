using OfficeAI.Core.Pane;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-061 的防线：**停靠成败看读回来的值，不看 set 有没有抛异常**。
///
/// 这段逻辑以前藏在反射里（`pane.GetType().GetProperty("DockPosition")`），对 COM 对象
/// 永远返回 null，于是每次都判成 `unsupported`——用户点五次「移到左侧」，五次都被拒，
/// 我们据此写下了"Word 只支持右停靠"的假结论。现在读写由宿主给、判定留在 Core，
/// 就能用假 delegate 把四种结局都钉住：
/// </summary>
public sealed class PaneDockTests
{
    /// <summary>一个假的 CTP：记住"当前停在哪一侧"，可选择**静默忽略**写入。</summary>
    private sealed class FakePane
    {
        public int Code = PaneDock.Right;

        public bool IgnoreWrites;
    }

    [Theory]
    [InlineData(true, "right")]
    [InlineData(false, "left")]
    public void 停靠成功时返回读回来的那一侧(bool toRight, string expected)
    {
        var pane = new FakePane();

        var result = PaneDock.Move(
            pane,
            toRight,
            (p, code) => ((FakePane)p).Code = code,
            p => ((FakePane)p).Code);

        Assert.Equal(expected, result);
        // 读回值也对得上，才算真挪过去
        Assert.Equal(toRight ? PaneDock.Right : PaneDock.Left, pane.Code);
    }

    [Fact]
    public void 宿主静默忽略写入时判成不支持_而不是成功()
    {
        var pane = new FakePane { IgnoreWrites = true };

        var result = PaneDock.Move(
            pane,
            toRight: false,
            (p, _) => { /* 宿主收下但不改 */ },
            p => ((FakePane)p).Code);

        // 关键：set 没抛异常，但读回来还是右边 —— 必须如实说"没成"
        Assert.Equal("unsupported", result);
        Assert.Equal(PaneDock.Right, pane.Code);
    }

    [Fact]
    public void 写入抛异常时判成failed_不冒泡到界面()
    {
        var pane = new FakePane();

        var result = PaneDock.Move(
            pane,
            toRight: false,
            (_, _) => throw new InvalidOperationException("COM 挂了"),
            p => ((FakePane)p).Code);

        Assert.Equal("failed", result);
    }

    [Fact]
    public void 没有面板时判成none_不去碰空引用()
    {
        var result = PaneDock.Move(null, toRight: true, (_, _) => { }, _ => 0);

        Assert.Equal("none", result);
    }

    [Fact]
    public void 宿主没给读写能力时判成unsupported()
    {
        var result = PaneDock.Move(new FakePane(), toRight: true, null, null);

        Assert.Equal("unsupported", result);
    }

    [Theory]
    [InlineData(PaneDock.Left, "left")]
    [InlineData(PaneDock.Right, "right")]
    [InlineData(3, "other")]      // msoCTPDockPositionTop / Bottom / Floating
    public void 当前停靠映射到界面用的三个词(int code, string expected)
    {
        var result = PaneDock.Side(new FakePane { Code = code }, p => ((FakePane)p).Code);

        Assert.Equal(expected, result);
    }

    [Fact]
    public void 读不出停靠时给unknown_让界面别写提示()
    {
        var result = PaneDock.Side(new FakePane(), p => throw new InvalidOperationException("读不到"));

        Assert.Equal("unknown", result);
    }

    [Fact]
    public void 没有面板时当前停靠是none()
    {
        Assert.Equal("none", PaneDock.Side(null, null));
    }
}
