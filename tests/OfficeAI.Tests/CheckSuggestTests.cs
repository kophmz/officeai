using System.Reflection;
using System.Text.Json;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Model;

namespace OfficeAI.Tests;

/// <summary>
/// 查修闭环的静态防线（ADR-035）。真机那半在 verify_*_ops.py 里用 COM 独立读回对账。
///
/// 这里钉住三件事：suggest 是**能原样提交**的 op（字段名与 schema 同源、能反序列化、
/// 过得了 Preflight）；规则与修复 op 在同一份定义里；提示词里教的用法与代码一致。
/// </summary>
public class CheckSuggestTests
{
    [Fact]
    public void Excel的suggest是一条能原样提交的op()
    {
        var node = CheckSuggest.Excel("col_too_narrow_probable", new OpItem
        {
            Op = "set_col_width",
            Sheet = "汇总",
            Columns = [3],
            Width = 18.0,
        });

        Assert.Equal("set_col_width", node["op"]!.GetValue<string>());
        Assert.Equal("汇总", node["sheet"]!.GetValue<string>());
        Assert.Equal(18.0, node["width"]!.GetValue<double>());

        // 每个字段名都要在契约的可写属性里（命名策略也用同一份 JsonConfig）
        var fields = SchemaFields(typeof(OpItem));
        foreach (var kv in node) Assert.Contains(kv.Key, fields);

        var back = JsonSerializer.Deserialize<OpItem>(node.ToJsonString(), JsonConfig.Options)!;
        Assert.Equal("set_col_width", back.Op);
        Assert.Equal(new[] { 3 }, back.Columns!.ToArray());
        Assert.Equal(18.0, back.Width);

        // 原样塞进 ops[]，工具侧的校验必须通过——这就是判据里"不经模型改写"的静态那一半
        var args = new ApplyOpsArgs { Ops = [back] };
        Assert.Null(args.Validate());
        Assert.Null(args.Preflight());
    }

    [Fact]
    public void Word的suggest是一条能原样提交的op()
    {
        var node = CheckSuggest.Word("table_too_wide", new WordOpItem
        {
            Op = "delete_table_column",
            Table = 1,
            Column = 9,
            Count = 19,
        });

        Assert.Equal("delete_table_column", node["op"]!.GetValue<string>());
        Assert.Equal(9, node["column"]!.GetValue<int>());
        Assert.Equal(19, node["count"]!.GetValue<int>());

        // 计算属性不是契约字段，不能混进 wire
        Assert.DoesNotContain("is_restore", node.Select(kv => kv.Key));

        var fields = SchemaFields(typeof(WordOpItem));
        foreach (var kv in node) Assert.Contains(kv.Key, fields);

        var back = JsonSerializer.Deserialize<WordOpItem>(node.ToJsonString(), JsonConfig.Options)!;
        var args = new WordApplyOpsArgs { Ops = [back] };
        Assert.Null(args.Validate());
        Assert.Null(args.Preflight());
    }

    [Fact]
    public void 每条登记了修复的规则_规则名与op都真实存在()
    {
        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            var rules = CheckRules.For(host);
            var names = OpCatalog.Names(host);

            foreach (var rule in OpCatalog.FixableRules(host))
            {
                Assert.Contains(rule, rules);
                var op = OpCatalog.FixFor(host, rule);
                Assert.NotNull(op);
                Assert.Contains(op, names);
            }
        }

        // 新增的这条 op 必须三条表格规则都能修（P0-2 的判据）
        Assert.Equal("delete_table_column", OpCatalog.FixFor(ToolHosts.Word, "table_too_wide"));
        Assert.Equal("delete_table_column", OpCatalog.FixFor(ToolHosts.Word, "table_col_blank"));
        Assert.Equal("delete_table_column", OpCatalog.FixFor(ToolHosts.Word, "table_sparse"));
        Assert.Equal("set_col_width", OpCatalog.FixFor(ToolHosts.Excel, "col_too_narrow_probable"));
    }

    [Fact]
    public void 规则没登记_规则与op不匹配_op不在词表_一律抛()
    {
        Assert.Throws<InvalidOperationException>(() =>
            CheckSuggest.Word("不存在的规则", new WordOpItem { Op = "set_style" }));

        Assert.Throws<InvalidOperationException>(() =>
            CheckSuggest.Word("table_too_wide", new WordOpItem { Op = "set_style", Paragraph = 1 }));

        Assert.Throws<InvalidOperationException>(() =>
            CheckSuggest.Excel("col_too_narrow_probable", new OpItem { Op = "没有这个op" }));

        // 跨宿主：Word 的规则不能拿 Excel 的 op 修
        Assert.Throws<InvalidOperationException>(() =>
            CheckSuggest.Excel("col_too_narrow_probable", new OpItem { Op = "delete_table_column" }));
    }

    [Fact]
    public void 结构性op清单只有一份_提示词与Preflight同源()
    {
        var ops = WordApplyOpsArgs.StructuralOps;
        Assert.Equal(OpCatalog.StructuralOps(ToolHosts.Word), ops);
        Assert.Contains("delete_table_column", ops);

        foreach (var op in ops) Assert.Contains(op, Prompts.SystemPromptWord);

        // 提示词里的结构性说明是生成出来的，不是手写的第二份清单
        Assert.Contains(Prompts.WordStructuralLine(), Prompts.SystemPromptWord);
    }

    [Fact]
    public void 提示词教的是真实字段_没有孤儿能力描述()
    {
        Assert.Contains("suggest", Prompts.SystemPrompt);
        Assert.Contains("suggest", Prompts.SystemPromptWord);
        Assert.Contains("ops[]", Prompts.SystemPromptWord);

        // 这三个曾经写进提示词、代码里根本没有（ADR-033 漏网），不许回来
        Assert.DoesNotContain("suggested_style_built_in", Prompts.SystemPromptWord);
        Assert.DoesNotContain("heading_number_style_mismatch", Prompts.SystemPromptWord);
        Assert.DoesNotContain("numbering_partial", Prompts.SystemPromptWord);

        // Word 提示词里不能再出现手写的 op 名单（可用 op 由 WordOpsLine 生成）
        Assert.Contains(Prompts.WordOpsLine(), Prompts.SystemPromptWord);
    }

    /// <summary>与 ToolRegistry 的反射口径一致：只认 public 可写属性，走同一套命名策略。</summary>
    private static string[] SchemaFields(Type argsType) =>
        argsType.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(p => p.CanWrite)
            .Select(p => JsonConfig.Options.PropertyNamingPolicy!.ConvertName(p.Name))
            .ToArray();
}
