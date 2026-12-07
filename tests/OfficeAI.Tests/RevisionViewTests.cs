using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-053 的防线：修订的类型口径与开关话术**只许有一处**。
///
/// 面板要给人看「插入 / 删除 / 格式」，而 COM 给的是 WdRevisionType 整数；
/// 这层映射一旦在宿主里手写一份、页面里再抄一份，两边必然漂——这条在本项目
/// 栽过三次（ADR-026 / 032 / 030 后记）。所以 <see cref="RevisionView"/> 是唯一出口，
/// 这些断言既钉映射本身，也钉"话术里必须说清能不能用 undo"。
/// </summary>
public sealed class RevisionViewTests
{
    [Theory]
    [InlineData(1, "insert")]   // wdRevisionInsert
    [InlineData(2, "delete")]   // wdRevisionDelete
    [InlineData(3, "format")]   // wdRevisionProperty（加粗这类 range 级格式）
    [InlineData(8, "format")]   // wdRevisionStyle
    [InlineData(10, "format")]  // wdRevisionParagraphProperty
    [InlineData(14, "delete")]  // wdRevisionMovedFrom
    [InlineData(15, "insert")]  // wdRevisionMovedTo
    [InlineData(0, "other")]
    [InlineData(99, "other")]
    public void 修订类型映射到四个语义标签(int type, string kind) =>
        Assert.Equal(kind, RevisionView.KindOf(type));

    /// <summary>
    /// 认不出的类型必须给 other，不许猜成 format：猜错会让用户以为改的是样式，
    /// 而实际上可能是表格/分节的属性变更。
    /// </summary>
    [Fact]
    public void 认不出的类型不猜成格式()
    {
        foreach (var type in new[] { 4, 5, 6, 7, 9, 16, 17, 18 })
        {
            var kind = RevisionView.KindOf(type);
            Assert.True(RevisionView.IsKnownKind(kind), $"type={type} 给出了值域外的标签 {kind}");
            Assert.Equal("other", kind);
        }
    }

    /// <summary>页面拿到的摘录就是截断后的那个字符串，用户点单条时会原样送回来做签名比对。</summary>
    [Fact]
    public void 摘录超长时截断并加省略号()
    {
        var shortText = new string('字', RevisionView.TextChars);
        Assert.Equal(shortText, RevisionView.Clip(shortText));

        var longText = new string('字', RevisionView.TextChars + 40);
        var clipped = RevisionView.Clip(longText);
        Assert.Equal(RevisionView.TextChars + 1, clipped.Length);
        Assert.EndsWith("…", clipped);

        Assert.Equal(string.Empty, RevisionView.Clip(null));
    }

    /// <summary>签名比对比摘录短——它只用来判断"还是不是原来那条"，不需要全文。</summary>
    [Fact]
    public void 签名长度小于摘录长度()
    {
        Assert.True(RevisionView.SignatureChars < RevisionView.TextChars);
        Assert.True(RevisionView.MaxItems > 0);
    }

    /// <summary>
    /// 列表上限钉死在 200
    /// （`apps/docs/src/renderer/ai/protocol.ts:785` `REVISIONS_CONTEXT_MAX = 200`）。
    /// 改这个数会直接改真机判据 `revision_cap_max_is_200` 与页面"只显示前 N 处"的提示，
    /// 所以这里钉住，别让它悄悄漂回 50。
    /// </summary>
    [Fact]
    public void 修订列表上限是两百()
    {
        Assert.Equal(200, RevisionView.MaxItems);
    }

    /// <summary>
    /// 开关话术必须说清两件事：开着时改动只是"落了修订"（不是定稿），且不能用 undo
    /// （track 批次不写 journal）。模型不知道这两条就会对用户说"已经改好了"。
    /// </summary>
    [Fact]
    public void 修订开关的话术要说清定稿与撤销()
    {
        var on = WordHostBoundaries.RevisionStateLine(true);
        Assert.Contains("修订", on);
        Assert.Contains("定稿", on);
        Assert.Contains("undo", on);

        var off = WordHostBoundaries.RevisionStateLine(false);
        Assert.Contains("直接生效", off);
        Assert.DoesNotContain("定稿", off);

        Assert.NotEqual(on, off);
    }

    /// <summary>
    /// ADR-050 拆掉 Word 的确认闸门之后，op 说明里再说"要 confirm"就是在误导模型
    /// （它会去传一个已经被删掉的字段，然后被键集合校验拒收）。
    /// 这条把旧口径挡在门外——只查 Word 侧，Excel 的 `break_links` 仍要 confirm。
    /// </summary>
    [Fact]
    public void Word侧op说明里不再提confirm()
    {
        foreach (var op in OpCatalog.Visible(ToolHosts.Word))
        {
            Assert.DoesNotContain("confirm", op.Note, StringComparison.OrdinalIgnoreCase);
        }
    }
}
