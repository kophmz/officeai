using System.Text.Json;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using Xunit;

namespace OfficeAI.Tests;

/// <summary>
/// 目录刷新闭环的静态防线（ADR-038）。真机那一半在 verify_word_ops.py 里用 COM 独立读回对账：
/// 造脏 → check 出 suggest → 原样提交 → 目录条目数变化 → 再 check 规则消失。
///
/// 这里钉住：新 op / 规则 / 修复能力只在真源登记；suggest 能原样提交；
/// 书签命名与结构性约束开流前就拦；提示词与指南不许再写"只插不刷新"。
/// </summary>
public class TocRefreshTests
{
    private const string Word = ToolHosts.Word;

    [Fact]
    public void 目录刷新与书签只登记在真源_提示词与指南同源()
    {
        Assert.Contains("update_fields", OpCatalog.Names(Word));
        Assert.Contains("insert_bookmark", OpCatalog.Names(Word));
        Assert.Contains("update_fields", WordApplyOpsArgs.VisibleOps);
        Assert.Contains("insert_bookmark", WordApplyOpsArgs.VisibleOps);
        Assert.Contains("update_fields", WordApplyOpsArgs.StructuralOps);
        Assert.Equal(OpCatalog.StructuralOps(Word), WordApplyOpsArgs.StructuralOps);
        Assert.Contains("update_fields", Prompts.WordStructuralLine());
        Assert.Contains("update_fields", Prompts.SystemPromptWord);
        Assert.DoesNotContain("插完还是空目录", Prompts.SystemPromptWord);
        Assert.DoesNotContain("当前只插入不刷新", Prompts.SystemPromptWord);

        var guide = GuideCatalog.Load(["word_structure"], Word, out var missing);
        Assert.Empty(missing);
        Assert.Contains("`update_fields`", guide);
        Assert.Contains("`insert_bookmark`", guide);
        Assert.Contains("bookmark_name", guide);
        Assert.DoesNotContain("只插不刷新", guide);
    }

    [Fact]
    public void toc_stale的建议是一条能原样提交的零参数op()
    {
        Assert.Contains("toc_stale", CheckRules.For(Word));
        Assert.Equal("update_fields", OpCatalog.FixFor(Word, "toc_stale"));

        var suggest = CheckSuggest.Word("toc_stale", new WordOpItem { Op = "update_fields" });
        var json = suggest.ToJsonString(JsonConfig.Options);
        Assert.Equal("""{"op":"update_fields"}""", json);

        // 原样塞进 ops[]：反序列化和 Preflight 都得通，字段名不能有第二份手写表
        var op = JsonSerializer.Deserialize<WordOpItem>(json, JsonConfig.Options)!;
        var args = new WordApplyOpsArgs { Ops = [op] };
        Assert.Null(args.Validate());
        Assert.Null(args.Preflight());
    }

    [Theory]
    [InlineData("1bad")]
    [InlineData("a b")]
    [InlineData("abc-1")]
    [InlineData("")]
    public void 非法书签名开流前就被拦下(string name)
    {
        var args = new WordApplyOpsArgs
        {
            Ops = [new WordOpItem { Op = "insert_bookmark", BookmarkName = name, Paragraph = 1 }],
        };

        var bad = args.Preflight();
        Assert.NotNull(bad);
        Assert.False(bad!.Ok);
        Assert.Equal(ErrorCodes.InvalidArgs, bad.Code);
        Assert.Contains("bookmark_name", bad.Message ?? string.Empty);
    }

    [Fact]
    public void 书签缺段落被拦_中文名合法_零参数刷新放行()
    {
        var noParagraph = new WordApplyOpsArgs
        {
            Ops = [new WordOpItem { Op = "insert_bookmark", BookmarkName = "chapter_1" }],
        };
        Assert.NotNull(noParagraph.Preflight());

        var chinese = new WordApplyOpsArgs
        {
            Ops = [new WordOpItem { Op = "insert_bookmark", BookmarkName = "第一章", Paragraph = 1 }],
        };
        Assert.Null(chinese.Preflight());

        var refresh = new WordApplyOpsArgs
        {
            Ops = [new WordOpItem { Op = "update_fields" }],
        };
        Assert.Null(refresh.Validate());
        Assert.Null(refresh.Preflight());
    }

    [Fact]
    public void 刷新目录也是结构性op_和插目录不能同批()
    {
        var args = new WordApplyOpsArgs
        {
            Ops =
            [
                new WordOpItem { Op = "update_fields" },
                new WordOpItem { Op = "insert_toc" },
            ],
        };

        var bad = args.Preflight();
        Assert.NotNull(bad);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.Contains("update_fields", bad.Message ?? string.Empty);
    }
}
