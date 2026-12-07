using System.Linq;
using System.Text.Json.Nodes;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-046 的静态防线：`read_document` 按类别读。
/// 真机那半在 <c>verify_word_ops.py</c> 场景 19，用 COM 独立读回对账。
///
/// 防的还是老毛病——**一处判据、两个调用方**：值域清单进契约校验、工具 description、
/// 发给模型的 schema、Word 系统提示词四处；预算裁剪进宿主与测试共用的一份纯逻辑。
/// 任何一处手写第二份，测试就得红。
/// </summary>
public sealed class WordReadSectionsTests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    [Fact]
    public void 六类值域只有一份且描述从它生成()
    {
        Assert.Equal(
            new[] { "revisions", "fields", "notes", "properties", "styles", "sections" },
            WordReadSections.All);
        foreach (var name in WordReadSections.All)
        {
            Assert.Contains(name, WordReadSections.Description);
            Assert.True(WordReadSections.IsValid(name));
        }

        Assert.False(WordReadSections.IsValid("comments"));
        Assert.False(WordReadSections.IsValid(null));
        Assert.False(WordReadSections.IsValid(""));
    }

    [Fact]
    public void Word提示词里的类别清单从真源渲染()
    {
        Assert.DoesNotContain(WordReadSections.PromptSlot, Prompts.SystemPromptWord);
        Assert.Contains(WordReadSections.PromptLine(), Prompts.SystemPromptWord);
        Assert.Contains(WordReadSections.Description, Prompts.SystemPromptWord);

        // Excel 侧不许被带进来（宿主隔离，和 GuideSourceTests 同一口径）
        Assert.DoesNotContain(WordReadSections.Description, Prompts.SystemPrompt);
        Assert.DoesNotContain(WordReadSections.PromptLine(), Prompts.SystemPrompt);
    }

    [Fact]
    public void 工具description与发给模型的schema同源()
    {
        var descriptor = Registry.Find("read_document");
        Assert.NotNull(descriptor);
        Assert.Contains(WordReadSections.Description, descriptor!.Description);
        Assert.Contains(WordReadSections.PromptLine(), descriptor.Description);

        var schema = Registry.BuildFunctionSchemas(host: ToolHosts.Word)
            .Single(n => n!["function"]!["name"]!.GetValue<string>() == "read_document");
        Assert.Contains(WordReadSections.Description,
            schema!["function"]!["description"]!.GetValue<string>());

        // 新增字段不能变成必填，否则现有调用全被挡
        var parameters = schema["function"]!["parameters"]!;
        Assert.Null(parameters["required"]);
        Assert.Equal("string", parameters["properties"]!["section"]!["type"]!.GetValue<string>());
        Assert.Equal("integer", parameters["properties"]!["max_chars"]!["type"]!.GetValue<string>());
        Assert.Equal(9, Registry.ForHost(ToolHosts.Word).Count);
    }

    [Fact]
    public void 契约校验_非法类别与越界预算都挡住()
    {
        foreach (var name in WordReadSections.All)
        {
            Assert.Null(new ReadDocumentArgs { Section = name }.Validate());
        }

        // 大小写与空白归一，错误信息里的值域仍从真源出
        Assert.Null(new ReadDocumentArgs { Section = "  FIELDS " }.Validate());
        var bad = new ReadDocumentArgs { Section = "comments" }.Validate();
        Assert.NotNull(bad);
        Assert.Contains(WordReadSections.Description, bad!);

        Assert.NotNull(new ReadDocumentArgs { Section = "fields", MaxChars = 0 }.Validate());
        Assert.NotNull(new ReadDocumentArgs { Section = "fields", MaxChars = 60_001 }.Validate());
        Assert.Null(new ReadDocumentArgs { Section = "fields", MaxChars = 60_000 }.Validate());
    }

    [Fact]
    public void 不给section时wire一个字段都不多()
    {
        var plain = new ReadDocumentArgs().ToWire();
        Assert.Null(plain["section"]);
        Assert.Null(plain["max_chars"]);
        Assert.Equal(4, plain.Count);   // offset / max_paragraphs / include_tables / include_headers

        var sectioned = new ReadDocumentArgs { Section = " NOTES ", MaxChars = 500 }.ToWire();
        Assert.Equal("notes", sectioned["section"]!.GetValue<string>());
        Assert.Equal(500, sectioned["max_chars"]!.GetValue<int>());

        // 默认值只在 C# 定义一次，别在窗格侧再抄一份
        Assert.Equal(WordPaging.DefaultMaxChars,
            new ReadDocumentArgs { Section = "notes" }.ToWire()["max_chars"]!.GetValue<int>());
    }

    [Fact]
    public void 预算裁剪不破上限且给得出翻页偏移()
    {
        var items = Enumerable.Range(0, 5)
            .Select(i => new JsonObject { ["index"] = i, ["text"] = new string('x', 40) })
            .ToArray();
        var each = items[0].ToJsonString().Length;

        var clipped = WordReadSections.Clip(items, each * 2, 0);
        Assert.Equal(2, clipped.Items.Count);
        Assert.True(clipped.Truncated);
        Assert.Equal(2, clipped.NextOffset);
        Assert.True(clipped.Chars <= each * 2);

        // 第二页从 next_offset 接着读，两条合起来正好是全部
        var page2 = WordReadSections.Clip(items, each * 10, clipped.NextOffset!.Value);
        Assert.Equal(3, page2.Items.Count);
        Assert.False(page2.Truncated);
        Assert.Null(page2.NextOffset);
        Assert.Equal(2, page2.Items[0]!["index"]!.GetValue<int>());
    }

    [Fact]
    public void 预算够时不截断且空类不报错()
    {
        var items = new[] { new JsonObject { ["name"] = "a" } };
        var result = WordReadSections.Clip(items, 20_000);
        Assert.Single(result.Items);
        Assert.False(result.Truncated);
        Assert.Null(result.NextOffset);
        Assert.Equal(items[0].ToJsonString().Length, result.Chars);

        var empty = WordReadSections.Clip([], 20_000);
        Assert.Empty(empty.Items);
        Assert.Equal(0, empty.Chars);
        Assert.False(empty.Truncated);
    }

    [Fact]
    public void 内置属性白名单只定义一次且不重复()
    {
        Assert.NotEmpty(WordReadSections.BuiltInProperties);
        Assert.Equal(WordReadSections.BuiltInProperties.Length,
            WordReadSections.BuiltInProperties.Distinct().Count());
        Assert.Contains("Title", WordReadSections.BuiltInProperties);
        Assert.Contains("Author", WordReadSections.BuiltInProperties);
        // 未赋值会抛 COM 异常的那两个不许进白名单
        Assert.DoesNotContain("Last print date", WordReadSections.BuiltInProperties);
        Assert.DoesNotContain("Last save time", WordReadSections.BuiltInProperties);
    }
}
