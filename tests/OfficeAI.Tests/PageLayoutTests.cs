using System.Reflection;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// P1 序 2「页眉 / 页面设置 / 分节」的静态防线（ADR-040）。真机那一半在 verify_word_ops.py：
/// 域代码与结果、按节的页边距、Sections.Count / Paragraphs.Count 全部 COM 独立读回。
///
/// 这里钉住三件会悄悄漂的事：
/// 1. 三个 op 只在 OpCatalog 定义一次，结构性标记 / 提示词 / 第 13 份指南 / 契约 description 同源；
/// 2. 按节定位的字段与 page_setup 值域在开流前就能挡住（节序号越界、单位写错、未知键）；
/// 3. 新指南只给 Word，且失败详情的 valid_range 带 COM 读到的真实节数。
/// </summary>
public sealed class PageLayoutTests
{
    private const string Word = ToolHosts.Word;
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private static readonly string[] NewOps =
    [
        "set_header_footer",
        "set_page_setup",
        "insert_section_break",
    ];

    private static ToolEnvelope? Bind(params JsonObject[] ops) =>
        Registry.TryBind("word_apply_ops",
            new JsonObject { ["ops"] = new JsonArray([.. ops.Select(o => (JsonNode)o)]) }, out _);

    [Fact]
    public void 三个op只在真源登记_结构性标记同源()
    {
        foreach (var name in NewOps) Assert.Contains(name, OpCatalog.Names(Word));
        foreach (var name in NewOps) Assert.Contains(name, WordApplyOpsArgs.VisibleOps);

        // 29 个 op / 模型可见 27 个（两个撤销专用 op 不开放；ADR-041 又补了批注与修订 4 个）
        Assert.Equal(29, OpCatalog.Word.Count);
        Assert.Equal(27, OpCatalog.Visible(Word).Count);

        Assert.Contains("insert_section_break", WordApplyOpsArgs.StructuralOps);
        Assert.DoesNotContain("set_header_footer", WordApplyOpsArgs.StructuralOps);
        Assert.DoesNotContain("set_page_setup", WordApplyOpsArgs.StructuralOps);
        Assert.Equal(OpCatalog.StructuralOps(Word), WordApplyOpsArgs.StructuralOps);
        Assert.Contains("insert_section_break", Prompts.WordStructuralLine());

        foreach (var name in NewOps)
        {
            Assert.Equal("word_page", OpCatalog.Word.Single(o => o.Name == name).Guide);
        }

        // 第 13 份指南只属于 Word；Excel 会话里不许出现段落/节寻址
        Assert.Equal(13, OpCatalog.Guides.Count);
        Assert.Equal(5, OpCatalog.GuidesFor(Word).Count);
        Assert.Equal(8, OpCatalog.GuidesFor(ToolHosts.Excel).Count);
        var spec = OpCatalog.FindGuide("word_page", Word);
        Assert.NotNull(spec);
        Assert.Null(OpCatalog.FindGuide("word_page", ToolHosts.Excel));

        // 字段组必须用 nameof 绑契约属性，不许手写第二份 snake_case 清单
        var fields = spec!.Fields;
        foreach (var field in new[]
        {
            nameof(WordOpItem.Section), nameof(WordOpItem.Target), nameof(WordOpItem.Kind),
            nameof(WordOpItem.LinkToPrevious), nameof(WordOpItem.Text),
            nameof(WordOpItem.PageSetup), nameof(WordOpItem.BreakType), nameof(WordOpItem.At),
        })
        {
            Assert.Contains(field, fields);
        }
    }

    [Fact]
    public void 提示词与指南覆盖新op和字段_不留旧的手写清单()
    {
        foreach (var name in NewOps)
        {
            Assert.Contains(name, Prompts.WordOpsLine());
            Assert.Contains(name, Prompts.SystemPromptWord);
        }

        Assert.Contains("页眉页脚 / 页面设置 / 分节", Prompts.SystemPromptWord);
        Assert.Contains("{PAGE}", Prompts.SystemPromptWord);
        Assert.Contains("不进 journal", Prompts.SystemPromptWord);

        var guide = GuideCatalog.Load(["word_page"], Word, out var missing);
        Assert.Empty(missing);
        foreach (var name in NewOps) Assert.Contains("`" + name + "`", guide);
        foreach (var field in new[]
        {
            "section", "target", "kind", "link_to_previous",
            "page_setup", "break_type", "at", "text",
        })
        {
            Assert.Contains("`" + field + "`", guide);
        }

        Assert.Contains("{PAGE}", guide);
        Assert.Contains("LinkToPrevious", guide);
        Assert.Contains("9999999", guide);

        var cross = GuideCatalog.Load(["word_page"], ToolHosts.Excel, out var missingCross);
        Assert.Empty(cross);
        Assert.Equal(new[] { "word_page" }, missingCross.ToArray());

        // 契约 description 会进模型 schema：漏一个 op 就是「模型看得到、工具不认」
        var description = typeof(WordOpItem).GetProperty(nameof(WordOpItem.Op))!
            .GetCustomAttribute<System.ComponentModel.DescriptionAttribute>()!.Description!;
        foreach (var name in NewOps) Assert.Contains(name, description);
    }

    [Theory]
    [InlineData("""{"op":"set_header_footer","text":"第 {PAGE} 页 / 共 {NUMPAGES} 页"}""")]
    [InlineData("""{"op":"set_header_footer","section":2,"target":"footer","kind":"first","text":"页脚"}""")]
    [InlineData("""{"op":"set_header_footer","section":2,"link_to_previous":true}""")]
    [InlineData("""{"op":"set_header_footer","text":""}""")]
    [InlineData("""{"op":"set_page_setup","section":1,"page_setup":{"left_margin":3,"right_margin":2,"orientation":"landscape","paper_size":"a4","different_first_page":true,"odd_even_headers":false}}""")]
    [InlineData("""{"op":"set_page_setup","page_setup":{"top_margin":2.5,"bottom_margin":2}}""")]
    [InlineData("""{"op":"insert_section_break"}""")]
    [InlineData("""{"op":"insert_section_break","at":3,"break_type":"continuous"}""")]
    [InlineData("""{"op":"insert_section_break","break_type":"odd_page"}""")]
    public void 合法形状放行(string json)
    {
        var op = (JsonObject)JsonNode.Parse(json)!;
        Assert.Null(Bind(op));
    }

    [Theory]
    [InlineData("""{"op":"set_header_footer","section":0,"text":"抬头"}""")]                       // 节序号 0
    [InlineData("""{"op":"set_header_footer","target":"body","text":"抬头"}""")]                   // target 非法
    [InlineData("""{"op":"set_header_footer","kind":"last","text":"抬头"}""")]                     // kind 非法
    [InlineData("""{"op":"set_header_footer","section":2,"link_to_previous":true,"text":"抬头"}""")] // 沿用还带文字
    [InlineData("""{"op":"set_header_footer"}""")]                                                // 缺 text
    [InlineData("""{"op":"set_header_footer","text":"第一行\r第二行"}""")]                          // 页眉里带换行
    [InlineData("""{"op":"set_page_setup","section":1}""")]                                      // 缺 page_setup
    [InlineData("""{"op":"set_page_setup","page_setup":{}}""")]                                  // 空对象
    [InlineData("""{"op":"set_page_setup","page_setup":{"colour":"blue"}}""")]                    // 未知键
    [InlineData("""{"op":"set_page_setup","page_setup":{"orientation":"sideways"}}""")]            // 方向非法
    [InlineData("""{"op":"set_page_setup","page_setup":{"paper_size":"A2"}}""")]                  // 纸型非法
    [InlineData("""{"op":"set_page_setup","page_setup":{"left_margin":31}}""")]                   // 厘米越界
    [InlineData("""{"op":"set_page_setup","page_setup":{"left_margin":"3"}}""")]                  // 字符串当数字
    [InlineData("""{"op":"set_page_setup","page_setup":{"different_first_page":1}}""")]           // 布尔字段给数字
    [InlineData("""{"op":"insert_section_break","break_type":"page"}""")]                        // 分节类型非法
    [InlineData("""{"op":"insert_section_break","at":0}""")]                                     // at 0
    public void 非法形状开流前被拦(string json)
    {
        var op = (JsonObject)JsonNode.Parse(json)!;
        var bad = Bind(op);

        Assert.NotNull(bad);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.True((bad.Detail?["hints"]?["available"]?["ops"]?.AsArray().Count ?? 0) >= 25,
            "失败详情要带上完整 op 清单，别让模型再猜一轮");
    }

    [Fact]
    public void 分节符是结构性op_只能一条且必须最后()
    {
        var two = Bind(
            new JsonObject { ["op"] = "insert_section_break" },
            new JsonObject { ["op"] = "insert_table_row", ["table"] = 1, ["row"] = 2 });
        Assert.NotNull(two);
        Assert.Equal(ErrorCodes.InvalidArgs, two!.Code);
        Assert.Contains("只能有一条结构性 op", two.Message);

        var outOfOrder = Bind(
            new JsonObject { ["op"] = "insert_section_break" },
            new JsonObject { ["op"] = "set_header_footer", ["text"] = "抬头" });
        Assert.NotNull(outOfOrder);
        Assert.Contains("必须放在本批最后一条", outOfOrder!.Message);

        // 非结构性 op 在前、分节符在最后，是合法的（索引按批前状态解释）
        var ok = Bind(
            new JsonObject { ["op"] = "set_header_footer", ["text"] = "抬头" },
            new JsonObject { ["op"] = "insert_section_break" });
        Assert.Null(ok);
    }

    [Fact]
    public void 失败详情的节数来自COM真值()
    {
        var withSections = FailureHints.WordRange(12, 3, 2);
        Assert.Equal("1..2", withSections["section"]!.GetValue<string>());
        Assert.Equal("1..3", withSections["table"]!.GetValue<string>());

        // 旧调用方没给节数时不硬塞一个 1..0
        Assert.False(FailureHints.WordRange(12, 3).ContainsKey("section"));

        var failure = FailureHints.Context(Word, withSections)
            .Failure("set_page_setup", 0, ErrorCodes.InvalidRange, "第 9 节不存在", null, null);
        Assert.Equal("1..2", failure["valid_range"]!["section"]!.GetValue<string>());
        Assert.Equal("word_page", failure["usage"]!["guide"]!.GetValue<string>());
    }
}
