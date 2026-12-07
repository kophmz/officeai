using OfficeAI.Core.Model;

namespace OfficeAI.Tests;

/// <summary>
/// "声称改了"的判据。单独测的理由：这条规则决定要不要多跑一轮模型，
/// 判错了用户看到的是"AI 又在瞎折腾"或者"AI 说改了其实没改"。
///
/// 正反例都是现场见过的说法，不是编出来的。
/// </summary>
public sealed class ClaimDetectorTests
{
    [Theory]
    // 最典型的空口承诺
    [InlineData("已经好了")]
    [InlineData("都已经改好了。")]
    [InlineData("已完成。")]
    [InlineData("完成了，A1 已加粗")]
    [InlineData("已经处理好了")]
    // 带具体对象的完成态
    [InlineData("我已把 B2:B3 加粗，A1 的边框也设置好了")]
    [InlineData("已写入 12 行数据，并删除了空行")]
    [InlineData("已调整为 12 字符宽")]
    [InlineData("已导出 PDF，共 3 页")]
    [InlineData("已保存")]
    [InlineData("已新建工作表「汇总」并填入内容")]
    [InlineData("我把 A 列的格式改了")]
    [InlineData("行高合并了，标题也居中了")]
    // 模型偶尔夹英文
    [InlineData("Done. A1:B2 is now bold.")]
    [InlineData("Successfully updated 12 cells")]
    [InlineData("I've modified the header row")]
    public void 声称改动的说法能被认出来(string reply) =>
        Assert.True(ClaimDetector.SaysItChanged(reply), $"应判定为声称改动：{reply}");

    [Theory]
    // 纯陈述：只报数据，没有任何"我动了它"的意思
    [InlineData("这个表有 174 行、10 列。")]
    [InlineData("A1 的值是 5，单位是 m3。")]
    [InlineData("当前活动表是「电气」，已用区域 A1:J174。")]
    // 读类完成态：做了事，但没改工作簿
    [InlineData("已读取 A1，值为 5")]
    [InlineData("已经查过了，这一列有 3 种格式")]
    [InlineData("已完成检查：发现 2 处格式不一致")]
    [InlineData("已确认 B 列全部是数字")]
    [InlineData("已经分析完了，问题集中在 I 列")]
    // 动作词出现在解释/提议里——这是最容易被误判的一类
    [InlineData("要加粗 B2:B3 才能看清")]
    [InlineData("需要先把列宽调整到 12 才能显示完整")]
    [InlineData("我可以帮你合并这几行，需要吗？")]
    [InlineData("建议删除第 90 行的重复表头")]
    // 明确否定
    [InlineData("还没改，等你确认覆盖范围")]
    [InlineData("没有完成，因为 D 列被保护了")]
    [InlineData("未修改任何内容，只是读了一遍")]
    public void 陈述与提议不算声称改动(string reply) =>
        Assert.False(ClaimDetector.SaysItChanged(reply), $"不该判定为声称改动：{reply}");

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void 空答复不算声称(string? reply) => Assert.False(ClaimDetector.SaysItChanged(reply));
}
