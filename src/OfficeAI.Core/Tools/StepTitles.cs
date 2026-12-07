using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Core.Tools;

/// <summary>
/// 步骤标题的**唯一真源**：工具名 → 中文标题 + 中文参数摘要，外加结果预览的排版。
///
/// <para>
/// 为什么放在 C# 而不放在页面上：页面只负责画，不负责认工具。认工具的地方一旦有两份
/// （页面一份、宿主一份），新增一个工具就会漏改一处，界面开始出现 "read_range" 这种原始名。
/// 提示词里的规则清单、`where` 值域都吃过这个亏（ADR-035 / ADR-043）。
/// </para>
/// <para>
/// 兜底文案也是中文：认不出的工具显示「调用工具 xxx」，宁可难看也不漏回英文，
/// 单测会保证每个已注册工具都有条目（认不出就是漏加，不是正常路径）。
/// </para>
/// </summary>
public static class StepTitles
{
    /// <summary>结果预览的字符上限。超过就截断——面板一屏放不下，模型也不看这段。</summary>
    public const int MaxOutputChars = 4000;

    private static readonly JsonSerializerOptions Pretty = new()
    {
        WriteIndented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    /// <summary>
    /// 描述一次工具调用。返回中文标题与参数摘要；<paramref name="argsJson"/> 坏掉也不抛，
    /// 参数摘要留空即可——步骤行不该因为一段坏 JSON 而整块消失。
    /// </summary>
    public static (string Title, string Args) Describe(string tool, string? argsJson)
    {
        JsonObject? args = null;
        try
        {
            if (!string.IsNullOrWhiteSpace(argsJson)) args = JsonNode.Parse(argsJson!) as JsonObject;
        }
        catch (JsonException)
        {
            // 坏参数由 ToolArgumentCheck 负责回执，这里只负责"别崩"
        }

        return (tool ?? string.Empty) switch
        {
            // ── Excel：读 ──
            "get_workbook_context" => ("读取工作簿信息", string.Empty),
            "list_sheets" => ("列出工作表", string.Empty),
            "read_range" => ("读取范围", Range(args)),
            "read_used_range" => ("读取已用区域", Sheet(args)),
            "read_selection" => ("读取选区", string.Empty),
            "get_cell_meta" => ("读取单元格信息", Range(args)),
            "read_formats" => ("读取格式", Range(args)),
            "get_layout" => ("读取版式", string.Empty),
            "read_sheet_features" => ("读取表设置", Sheet(args)),
            "check_workbook" => ("检查工作簿", Bool(args, "all") ? "全部工作表" : Sheet(args)),
            "find_cells" => ("查找单元格", Quote(args, "query")),
            "aggregate_range" => ("统计范围", Range(args)),
            "trace_precedents" => ("追踪引用来源", Cell(args)),
            "trace_dependents" => ("追踪引用者", Cell(args)),
            "load_guide" => ("加载指南", Guides(args)),
            "read_attachment" => ("读取附件", Str(args, "name")),
            "export_pdf" => ("导出 PDF", string.Empty),
            "export_sheet" => ("导出工作表", Sheet(args)),
            "select_range" => ("定位选区", Range(args)),
            "undo" => ("撤销上一步改动", string.Empty),

            // ── Excel：写 ──
            "apply_ops" => (Bool(args, "dry_run") ? "预演改动" : "修改表格", Ops(args)),
            "write_range" => ("写入区域", Range(args)),
            "set_formula" => ("写入公式", Range(args)),
            "clear_range" => ("清空区域", Range(args)),

            // ── Excel：外部链接 ──
            "read_links" => ("列出外部链接", string.Empty),
            "update_links" => ("刷新外部链接", Str(args, "source")),
            "break_links" => ("断开外部链接", Str(args, "source")),

            // ── Word ──
            "read_document" => ("读取文档", string.Empty),
            "read_blocks" => ("读取段落", Blocks(args)),
            "word_probe" => ("诊断当前文档", string.Empty),
            "check_document" => ("体检文档", string.Empty),
            "list_comments" => ("列出批注", string.Empty),
            "word_apply_ops" => (Bool(args, "dry_run") ? "预演改动" : "修改文档", Ops(args)),

            _ => ("调用工具 " + (tool ?? string.Empty), string.Empty),
        };
    }

    /// <summary>
    /// 把工具结果压成一段可读的中文/JSON 文本。失败侧先给一句人话，
    /// 再挂 detail——用户点开步骤是来"看它到底读了什么/报了什么"，不是来看字段名的。
    /// </summary>
    public static string Output(ToolEnvelope envelope, int maxChars = MaxOutputChars)
    {
        if (envelope == null) return string.Empty;

        var sb = new StringBuilder();

        if (!envelope.Ok)
        {
            sb.Append("失败：").Append(envelope.Message ?? envelope.Code ?? "未知错误");
            if (!string.IsNullOrWhiteSpace(envelope.Suggestion)) sb.Append("\n建议：").Append(envelope.Suggestion);
        }
        else if (envelope.Plan is { Count: > 0 })
        {
            sb.Append(string.Join("\n", envelope.Plan));
        }

        if (envelope.Detail != null)
        {
            var detail = envelope.Detail.ToJsonString(Pretty);
            if (detail.Length > 0 && detail != "{}")
            {
                if (sb.Length > 0) sb.Append("\n\n");
                sb.Append(detail);
            }
        }

        return Clip(sb.ToString(), maxChars);
    }

    private static string Clip(string text, int max)
    {
        if (string.IsNullOrEmpty(text) || text.Length <= max) return text;

        // net472 没有范围索引（s[..n] 会直接编译失败），统一用 Substring
        return text.Substring(0, max) + "\n…（已截断，共 " + text.Length + " 字符）";
    }

    // ── 参数取值：全部做"缺字段就留空"，不抛 ──

    private static string Str(JsonObject? args, string key)
    {
        try { return args?[key]?.GetValue<string>() ?? string.Empty; }
        catch (Exception) { return string.Empty; }
    }

    private static bool Bool(JsonObject? args, string key)
    {
        try { return args?[key]?.GetValue<bool>() == true; }
        catch (Exception) { return false; }
    }

    /// <summary>sheet!address 或单说 address。两个都没有时留空，界面就只显示标题。</summary>
    private static string Range(JsonObject? args)
    {
        var sheet = Str(args, "sheet");
        var address = Str(args, "address");
        if (address.Length == 0) address = Str(args, "range");
        if (sheet.Length > 0 && address.Length > 0) return sheet + "!" + address;
        return address.Length > 0 ? address : sheet;
    }

    private static string Sheet(JsonObject? args) => Str(args, "sheet");
    private static string Cell(JsonObject? args) => Str(args, "address");

    private static string Quote(JsonObject? args, string key)
    {
        var value = Str(args, key);
        return value.Length > 0 ? "「" + value + "」" : string.Empty;
    }

    private static string Guides(JsonObject? args)
    {
        try
        {
            if (args?["guides"] is not JsonArray list) return string.Empty;
            var names = list.Select(n => n?.GetValue<string>()).Where(n => !string.IsNullOrWhiteSpace(n)).ToArray();
            return string.Join("、", names);
        }
        catch (Exception)
        {
            return string.Empty;
        }
    }

    private static string Blocks(JsonObject? args)
    {
        var from = Str(args, "from");
        var to = Str(args, "to");
        if (from.Length > 0 && to.Length > 0) return "第 " + from + "~" + to + " 段";
        if (from.Length > 0) return "从第 " + from + " 段起";
        return string.Empty;
    }

    private static string Ops(JsonObject? args)
    {
        try
        {
            if (args?["ops"] is JsonArray list) return list.Count + " 条操作";
        }
        catch (Exception)
        {
            // ignore
        }

        return string.Empty;
    }
}
