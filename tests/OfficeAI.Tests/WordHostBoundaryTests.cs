using System;
using System.Linq;
using System.Text.Json.Nodes;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-047「按 AA 收口」的静态防线：两段边界话术、页码类域值域、回包标记判据。
/// 真机那半在 <c>verify_word_ops.py</c> 场景 19，用 COM 独立读回域类型对账。
///
/// 防的还是老毛病——**一处判据、两个调用方**：边界话术进提示词、两份 Word 指南、
/// read_document 的工具 description 与发给模型的 schema；页码类域的值域 / 键名 /
/// 打标记判据进宿主读层、话术和单测。任何一处手写第二份，测试就得红。
/// </summary>
public sealed class WordHostBoundaryTests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    [Fact]
    public void 页码类域值域与回包键名只定义一份()
    {
        // 33 = wdFieldPage（页眉 PAGE），26 = wdFieldNumPages（页脚 NUMPAGES）；
        // 31 = DATE（主文档 story），不该被标成「宿主分页依赖」
        Assert.Equal(new[] { 33, 26 }, WordHostBoundaries.PageFieldTypes);
        Assert.True(WordHostBoundaries.IsPageField(33));
        Assert.True(WordHostBoundaries.IsPageField(26));
        Assert.False(WordHostBoundaries.IsPageField(31));
        Assert.False(WordHostBoundaries.IsPageField(0));

        Assert.Equal("result_unreliable", WordHostBoundaries.ResultFlag);
        Assert.Equal(WordHostBoundaries.PageFieldTypes.Length,
            WordHostBoundaries.PageFieldTypes.Distinct().Count());

        // 话术里提到标记名必须由常量拼出来，不许手写第二个名字
        Assert.Contains(WordHostBoundaries.ResultFlag, WordHostBoundaries.PageFieldLine());
    }

    [Fact]
    public void 打标记判据_宿主与测试共用这一份()
    {
        foreach (var type in WordHostBoundaries.PageFieldTypes)
        {
            var item = new JsonObject { ["type"] = type, ["result"] = "0" };
            WordHostBoundaries.MarkIfUnreliable(item, type);
            Assert.True(item[WordHostBoundaries.ResultFlag]!.GetValue<bool>());
            Assert.Equal(3, item.Count);   // 只多一个标记，不塞别的
        }

        // 非页码类域一个字段都不多：ADR-046「不取时体积不涨」的同款口径
        var date = new JsonObject { ["type"] = 31, ["result"] = "2026/11/10" };
        WordHostBoundaries.MarkIfUnreliable(date, 31);
        Assert.Null(date[WordHostBoundaries.ResultFlag]);
        Assert.Equal(2, date.Count);

        // 无条件标：result 是 1 也标，宿主什么时候分页不可控，按值判会时灵时不灵
        var one = new JsonObject { ["type"] = 33, ["result"] = "1" };
        WordHostBoundaries.MarkIfUnreliable(one, 33);
        Assert.True(one[WordHostBoundaries.ResultFlag]!.GetValue<bool>());
    }

    [Fact]
    public void Word提示词两段边界话术从真源渲染且不残留占位符()
    {
        var word = Prompts.SystemPromptWord;
        Assert.Contains(WordHostBoundaries.PageFieldLine(), word);
        Assert.Contains(WordHostBoundaries.ReviewScopeLine(), word);
        Assert.DoesNotContain(WordHostBoundaries.PageFieldSlot, word);
        Assert.DoesNotContain(WordHostBoundaries.ReviewScopeSlot, word);

        // 工具 description 里已有 PageFieldLine，但提示词正文不该重复灌第二遍
        Assert.Equal(1, CountOf(word, WordHostBoundaries.PageFieldLine()));
        Assert.Equal(1, CountOf(word, WordHostBoundaries.ReviewScopeLine()));

        // Excel 侧不许被带进来（宿主隔离，和 GuideSourceTests 同一口径）
        Assert.DoesNotContain(WordHostBoundaries.PageFieldLine(), Prompts.SystemPrompt);
        Assert.DoesNotContain(WordHostBoundaries.ReviewScopeLine(), Prompts.SystemPrompt);
    }

    [Fact]
    public void 工具description与发给模型的schema也带PAGE边界话术()
    {
        var descriptor = Registry.Find("read_document");
        Assert.NotNull(descriptor);
        Assert.Contains(WordHostBoundaries.PageFieldLine(), descriptor!.Description);

        var schema = Registry.BuildFunctionSchemas(host: ToolHosts.Word)
            .Single(n => n!["function"]!["name"]!.GetValue<string>() == "read_document");
        Assert.Contains(WordHostBoundaries.PageFieldLine(),
            schema!["function"]!["description"]!.GetValue<string>());

        // 收口不改契约：仍没有新字段；Word 工具数 9（ADR-051 起含共用的 read_attachment）
        var parameters = schema["function"]!["parameters"]!;
        Assert.Null(parameters["required"]);
        Assert.Equal(9, Registry.ForHost(ToolHosts.Word).Count);
    }

    [Fact]
    public void 两段话术只进各自那份Word指南_其余指南不许带()
    {
        foreach (var guide in OpCatalog.Guides)
        {
            var body = GuideCatalog.Load([guide.Name], guide.Host, out var missing);
            Assert.Empty(missing);

            // 误放到别的指南里的占位符不会被替换，必须被这条判据抓到
            Assert.DoesNotContain(WordHostBoundaries.PageFieldSlot, body);
            Assert.DoesNotContain(WordHostBoundaries.ReviewScopeSlot, body);

            var hasPage = body.Contains(WordHostBoundaries.PageFieldLine(), StringComparison.Ordinal);
            var hasReview = body.Contains(WordHostBoundaries.ReviewScopeLine(), StringComparison.Ordinal);
            Assert.Equal(guide.Name == "word_page", hasPage);
            Assert.Equal(guide.Name == "word_review", hasReview);
        }
    }

    private static int CountOf(string haystack, string needle)
    {
        var count = 0;
        var index = 0;
        while ((index = haystack.IndexOf(needle, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += needle.Length;
        }

        return count;
    }
}
