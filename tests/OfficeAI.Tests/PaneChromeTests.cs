using OfficeAI.Core.Pane;

namespace OfficeAI.Tests;

/// <summary>
/// 面板标题栏收放的算术防线。
///
/// **为什么这段要单测**：算术错一位，面板要么顶上去盖掉内容、要么留一条空白，
/// 而这两种错在真机上都不报错，只能靠眼睛发现。这里的坐标全部是**真机量出来的**
/// （Word / Excel 各一份），不是构造出来的漂亮数字：
///
/// <code>
/// Word : 帧客户区原点 (1500,180)  标题栏 (1508,187)-(1912,215) 28px  工作区 (1508,215)-(1912,1003)
/// Excel: 帧客户区原点 (1500,223)  标题栏 (1508,230)-(1912,258) 28px  工作区 (1508,258)-(1912,1003)
/// </code>
///
/// 两个宿主都是：标题栏 28px、左边 8px 内缩、工作区紧贴标题栏下沿。
/// </summary>
public sealed class PaneChromeTests
{
    /// <summary>Word 真机量的那一组。</summary>
    private static readonly PaneChrome.PaneRect WordHeader = new(1508, 187, 1912, 215);

    private static readonly PaneChrome.PaneRect WordWork = new(1508, 215, 1912, 1003);

    /// <summary>Excel 真机量的那一组（帧比 Word 低 43px，其余一致）。</summary>
    private static readonly PaneChrome.PaneRect ExcelHeader = new(1508, 230, 1912, 258);

    private static readonly PaneChrome.PaneRect ExcelWork = new(1508, 258, 1912, 1003);

    [Fact]
    public void Word_工作区上提28px并且长高28px()
    {
        Assert.True(PaneChrome.TryPlan(1500, 180, WordHeader, WordWork, out var plan));

        // 帧客户区坐标：8px 是标题栏/工作区共同的内缩，7px 是帧顶到客户区顶
        Assert.Equal(8, plan.X);
        Assert.Equal(7, plan.Y);
        Assert.Equal(404, plan.Width);
        Assert.Equal(816, plan.Height);
        Assert.Equal(28, plan.HeaderHeight);
    }

    [Fact]
    public void Excel_同一算法同一结果_与Word只差帧原点()
    {
        Assert.True(PaneChrome.TryPlan(1500, 223, ExcelHeader, ExcelWork, out var plan));

        Assert.Equal(8, plan.X);
        Assert.Equal(7, plan.Y);
        Assert.Equal(404, plan.Width);
        Assert.Equal(773, plan.Height);   // 745（工作区高）+ 28（标题栏）
        Assert.Equal(28, plan.HeaderHeight);
    }

    [Fact]
    public void 挪过之后看门狗判定不用再动_否则每700ms都会重设一遍窗口()
    {
        // 挪完的工作区：顶 == 标题栏顶（187），高度 +28
        var moved = new PaneChrome.PaneRect(1508, 187, 1912, 1003);

        Assert.False(PaneChrome.NeedsWork(WordHeader, moved, headerVisible: false));

        // 还没挪过：标题栏顶 187、工作区顶 215，差 28 —— 要动
        Assert.True(PaneChrome.NeedsWork(WordHeader, WordWork, headerVisible: false));
    }

    [Fact]
    public void 标题栏被Office重排回来时又要动一次()
    {
        // 工作区还在顶上，但 Office 把标题栏又显示出来了（换侧/改宽之后就是这样）
        var moved = new PaneChrome.PaneRect(1508, 187, 1912, 1003);

        Assert.True(PaneChrome.NeedsWork(WordHeader, moved, headerVisible: true));
    }

    [Fact]
    public void 标题栏没有高度时不做任何事()
    {
        var flat = new PaneChrome.PaneRect(1508, 187, 1912, 187);

        Assert.False(PaneChrome.TryPlan(1500, 180, flat, WordWork, out _));
    }

    [Fact]
    public void 工作区尺寸是零时不做任何事()
    {
        // 拿不到尺寸就去挪，等于把面板设成 0×0——宁可不动
        var empty = new PaneChrome.PaneRect(1508, 215, 1508, 215);

        Assert.False(PaneChrome.TryPlan(1500, 180, WordHeader, empty, out _));
    }

    [Fact]
    public void 帧原点为零时算出的就是屏幕坐标()
    {
        var header = new PaneChrome.PaneRect(0, 0, 400, 28);
        var work = new PaneChrome.PaneRect(0, 28, 400, 628);

        Assert.True(PaneChrome.TryPlan(0, 0, header, work, out var plan));

        Assert.Equal(0, plan.X);
        Assert.Equal(0, plan.Y);
        Assert.Equal(400, plan.Width);
        Assert.Equal(628, plan.Height);   // 600（工作区高）+ 28（标题栏）
    }
}
