using System.Text.Json.Nodes;
using OfficeAI.Core.Model;
using OfficeAI.Contracts;

namespace OfficeAI.Core.Tools;

/// <summary>
/// 读类工具的回传归一化：把窗格给的 <c>detail.values</c>（二维数组）换成 <c>tsv</c>。
///
/// 为什么在桥里做而不是让窗格直接给 TSV：
/// 1. 转义规则只有一份，不散在 JS 和 C# 两处；
/// 2. 列数上限这类保护要能加 warning，窗格只管读原始值；
/// 3. 归一化逻辑可以脱离 Excel 单测——这是 T3 能在没有窗格的情况下验完的原因。
/// </summary>
public static class ReadResult
{
    /// <summary>列数硬上限。16384 列的 TSV 一条就能把上下文窗口撑爆。</summary>
    public const int MaxCols = 256;

    private static readonly HashSet<string> ReadTools = new(StringComparer.Ordinal)
    {
        "read_range",
        "read_used_range",
        "get_cell_meta",
    };

    public static ToolEnvelope Normalize(string tool, ToolEnvelope envelope)
    {
        if (!envelope.Ok) return envelope;
        if (!ReadTools.Contains(tool)) return envelope;
        if (envelope.Detail is not JsonObject detail) return envelope;

        var values = detail["values"] as JsonArray;
        if (values is null) return envelope;

        var tsv = Tsv.FromJson(values, out var rows, out var cols);
        var warnings = envelope.Warnings?.ToList() ?? new List<string>();

        var colsTruncated = false;
        if (cols > MaxCols)
        {
            tsv = Tsv.FromJson(Truncate(values, MaxCols), out rows, out cols);
            colsTruncated = true;
            if (!warnings.Contains(Warnings.Truncated)) warnings.Add(Warnings.Truncated);
        }

        // values 不往 final 里带：TSV 已经是它的等价表示，两份一起传是纯粹的浪费
        detail.Remove("values");
        detail["rows"] = rows;
        detail["cols"] = cols;
        detail["tsv"] = tsv;
        if (colsTruncated) detail["cols_truncated"] = true;

        if (detail["truncated"] is null) detail["truncated"] = false;

        return envelope with { Detail = detail, Warnings = warnings.Count > 0 ? warnings : null };
    }

    private static JsonArray Truncate(JsonArray values, int maxCols)
    {
        var result = new JsonArray();
        foreach (var rowNode in values)
        {
            if (rowNode is not JsonArray row)
            {
                result.Add(rowNode?.DeepClone());
                continue;
            }

            var trimmed = new JsonArray();
            for (var i = 0; i < Math.Min(row.Count, maxCols); i++)
            {
                trimmed.Add(row[i]?.DeepClone());
            }
            result.Add(trimmed);
        }
        return result;
    }
}
