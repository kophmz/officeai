using System.Linq;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-044 的静态防线：Word 文末插表落点的判据与话术**只许有一份**。
///
/// 真机那半在 <c>verify_word_ops.py</c> 里用 COM 独立读回（表数 / 每张行列数 / 单元格文字 /
/// 段间分隔段落 / 一次 Undo 全退）。这里钉住三件事：
/// ① 判据本身与三轮 COM 探测的实测值一致（锚点 Information(12) 会漏判，只能用 Range.End 距离）；
/// ② <c>word_structure</c> 里的话术由真源渲染，不许留裸占位符或手写第二份；
/// ③ 这套 Word 专属话术不许漏到 Excel 侧或其它指南。
/// </summary>
public sealed class TableAnchorTests
{
    [Theory]
    // 探测实测（probe/word-com/out/probe_insert_table_com{,2,3}.py）：
    // 纯文本 / 空文档无表；表紧贴文末 end-tableEnd=1；表后一个空段落=2；表后有正文=9。
    [InlineData(0, 8, 0, false, "纯文本，无表")]
    [InlineData(0, 1, 0, false, "空文档，无表")]
    [InlineData(1, 15, 14, true, "2x2 表紧贴文末（带 values）")]
    [InlineData(1, 11, 10, true, "2x2 空表紧贴文末")]
    [InlineData(1, 12, 10, false, "表后已有一个空段落，旧写法安全")]
    [InlineData(1, 23, 14, false, "表格后有正文段落，旧写法安全")]
    [InlineData(2, 43, 42, true, "连续插第 3 张表前，最后一张仍紧贴文末")]
    [InlineData(1, 100, 20, false, "表格在文档中间，末尾是文字")]
    public void 是否需要分隔段落_与COM探测实测一致(
        int tableCount, int contentEnd, int lastTableEnd, bool expected, string caseName)
    {
        Assert.Equal(expected,
            WordTableAnchor.NeedsTrailingParagraph(tableCount, contentEnd, lastTableEnd));
        Assert.False(string.IsNullOrWhiteSpace(caseName));
    }

    [Fact]
    public void 阈值就是探测出的2_改了必须同步真机判据()
    {
        Assert.Equal(2, WordTableAnchor.TailGapThreshold);
        // 差 1 追加、差 2 不追加——正好卡在阈值两侧
        Assert.True(WordTableAnchor.NeedsTrailingParagraph(1, 15, 14));
        Assert.False(WordTableAnchor.NeedsTrailingParagraph(1, 16, 14));
    }

    [Theory]
    [InlineData(8, 7)]
    [InlineData(1, 0)]
    [InlineData(19, 18)]
    [InlineData(0, 0)]
    [InlineData(-1, 0)]
    public void 插表锚点是ContentEnd往前一格(int contentEnd, int expected)
    {
        Assert.Equal(expected, WordTableAnchor.AnchorOf(contentEnd));
    }

    [Fact]
    public void word_structure指南的插表话术来自真源且占位符已渲染()
    {
        var body = GuideCatalog.Load(["word_structure"], ToolHosts.Word, out var missing);

        Assert.Empty(missing);
        Assert.Contains(WordTableAnchor.GuideLine(), body);
        Assert.DoesNotContain(WordTableAnchor.GuideSlot, body);
        Assert.Contains("insert_table", body);
        // 旧话术不能回来：文末已有表时不再被并进上一张表
        Assert.DoesNotContain("每个场景开新文档", body);
    }

    [Fact]
    public void 占位符只在word_structure出现_其它Word指南不含这套话术()
    {
        foreach (var name in GuideCatalog.NamesFor(ToolHosts.Word).Where(n => n != "word_structure"))
        {
            var body = GuideCatalog.Load([name], ToolHosts.Word, out var missing);
            Assert.Empty(missing);
            Assert.DoesNotContain(WordTableAnchor.GuideSlot, body);
            Assert.DoesNotContain(WordTableAnchor.GuideLine(), body);
        }
    }

    [Fact]
    public void Excel侧不许出现Word插表话术()
    {
        foreach (var name in GuideCatalog.NamesFor(ToolHosts.Excel))
        {
            var body = GuideCatalog.Load([name], ToolHosts.Excel, out var missing);
            Assert.Empty(missing);
            Assert.DoesNotContain(WordTableAnchor.GuideSlot, body);
            Assert.DoesNotContain(WordTableAnchor.GuideLine(), body);
        }
    }
}
