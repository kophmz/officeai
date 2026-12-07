using System;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 两侧 check 的**规则名清单，只在这里定义一次**（ADR-035）。
/// 之前 Word 的规则名写死在 <c>WordCheck.cs</c> 的 detail 里，Excel 那侧连清单都没有；
/// 规则要跟修复 op 在同一份定义里配对，就必须先有这一份。
/// </summary>
public static class CheckRules
{
    public static readonly string[] Excel =
    [
        "formula_error",
        "placeholder_left",
        "inconsistent_format",
        "inconsistent_visual_format",
        "col_too_narrow_probable",
        "merged_in_table",
        // P2 体检宽度（ADR-043）：前两条是工作簿级、第三条是图表级，
        // 都不适合塞进"逐表扫 Value2"的循环里。
        "missing_sheet_ref",
        "broken_defined_name",
        "chart_range_off_data",
    ];

    public static readonly string[] Word =
    [
        "placeholder_left",
        "heading_level_skip",
        "empty_paragraph_streak",
        "font_size_variety",
        "table_too_wide",
        "table_col_blank",
        "table_sparse",
        "heading_number_level_mismatch",
        "heading_number_dup",
        "heading_number_gap",
        "toc_stale",
    ];

    public static string[] For(string host) =>
        string.Equals(host, ToolHosts.Word, StringComparison.OrdinalIgnoreCase) ? Word : Excel;

    /// <summary>check 返回给模型的 <c>detail.rules</c>。两侧都用它，不再各写一份数组。</summary>
    public static JsonArray ForJson(string host)
    {
        var array = new JsonArray();
        foreach (var rule in For(host)) array.Add(rule);
        return array;
    }

    /// <summary>
    /// 给提示词看的规则清单。**只从 <see cref="For"/> 生成**——手写第二份必然与
    /// <c>detail.rules</c> 漂（ADR-035 那次就是提示词里出现了代码里没有的孤儿字段）。
    /// </summary>
    public static string Describe(string host)
    {
        var rules = For(host);
        return rules.Length + " 条规则（" + string.Join(" / ", rules) + "）";
    }

    /// <summary>suggest 只能指向一条真实存在的规则，写错规则名要立刻炸，不能静默发出去。</summary>
    public static void AssertKnown(string host, string rule)
    {
        if (!For(host).Contains(rule, StringComparer.Ordinal))
        {
            throw new InvalidOperationException(
                $"{host} 侧没有这条 check 规则：{rule}（登记在 CheckRules.For(host)）");
        }
    }
}

/// <summary>
/// <c>check_workbook</c> / <c>check_document</c> 的 issue 里 <c>suggest</c> 的**唯一构造入口**（ADR-035）。
///
/// 两条硬规矩，都是被「同一件事两处判据」栽过之后定的：
/// 1. **不手工拼字段名**：直接把契约 record 用全项目唯一的 <see cref="JsonConfig"/> 序列化。
///    suggest 因此天然就是一条能原样塞进 <c>ops[]</c> 的 op——字段名与工具 schema 同源，
///    以后给 op 加字段 / 改字段名，check 侧一行都不用动。
/// 2. **规则与修复 op 同一份定义**：<see cref="OpCatalog.FixFor"/> 必须等于这条 op 的名字，
///    且名字必须在该宿主的封闭词表里。写错就抛，不静默产出一条修不掉的建议。
///
/// 没登记修复能力的规则不要造 suggest（例如占位文字、断号——内容得由人给）。
/// 如实说「这条要人给内容」比发一条假建议好；<c>suggest</c> 缺省就是「无自动修复」。
/// </summary>
public static class CheckSuggest
{
    /// <summary>Excel 的一条可直接提交给 <c>apply_ops</c> 的修复 op。</summary>
    public static JsonObject Excel(string rule, OpItem op) =>
        Build(ToolHosts.Excel, rule, op.Op, () => Render(op));

    /// <summary>Word 的一条可直接提交给 <c>word_apply_ops</c> 的修复 op。</summary>
    public static JsonObject Word(string rule, WordOpItem op) =>
        Build(ToolHosts.Word, rule, op.Op, () => Render(op));

    private static JsonObject Render<T>(T op) =>
        (JsonObject)JsonSerializer.SerializeToNode(op, JsonConfig.Options)!;

    private static JsonObject Build(string host, string rule, string op, Func<JsonObject> render)
    {
        CheckRules.AssertKnown(host, rule);

        if (!OpCatalog.Names(host).Contains(op, StringComparer.Ordinal))
        {
            throw new InvalidOperationException(
                $"suggest 指向了 {host} 侧不存在的 op：{op}（rule={rule}）");
        }

        var expected = OpCatalog.FixFor(host, rule);
        if (!string.Equals(expected, op, StringComparison.Ordinal))
        {
            throw new InvalidOperationException(
                $"rule={rule} 在 OpCatalog 里登记的修复 op 是 {expected ?? "（无）"}，却想发 {op}");
        }

        return render();
    }
}
