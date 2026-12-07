using System.Globalization;
using System.Text;
using System.Text.Json.Nodes;

namespace OfficeAI.Core.Model;

/// <summary>
/// 表格 → TSV。给模型的表格只用这一种格式（ADR-010）：CSV 要处理引号转义与逗号，
/// Markdown 表格把对齐用的空格也算进 token，只有 TSV 又省又无歧义。
///
/// 转义规则（顺序固定，反斜杠必须先转，否则 `\` + `t` 会被读成制表符）：
///   \  → \\      制表符 → \t      换行 → \n      回车 → 直接删除
/// 空串与 null 都表示"空单元格"，二者在 Excel 里本来就无法区分。
/// </summary>
public static class Tsv
{
    public static string EscapeCell(string? raw)
    {
        if (string.IsNullOrEmpty(raw)) return string.Empty;

        var sb = new StringBuilder(raw!.Length + 8);
        foreach (var ch in raw)
        {
            switch (ch)
            {
                case '\\': sb.Append(@"\\"); break;
                case '\t': sb.Append(@"\t"); break;
                case '\n': sb.Append(@"\n"); break;
                case '\r': break;                    // CRLF → 只留 \n，删掉 \r
                default: sb.Append(ch); break;
            }
        }

        return sb.ToString();
    }

    public static string FormatValue(object? value) => value switch
    {
        null => string.Empty,
        string s => EscapeCell(s),
        // Excel 显示的 TRUE/FALSE 比 1/0 更容易被模型读对
        bool b => b ? "TRUE" : "FALSE",
        // G15 = 15 位有效数字：既不会把 1234.5 写成 1234.5000000000001，也不丢常规精度
        double d => d.ToString("G15", CultureInfo.InvariantCulture),
        float f => f.ToString("G9", CultureInfo.InvariantCulture),
        decimal m => m.ToString(CultureInfo.InvariantCulture),
        DateTime dt => dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
        _ => EscapeCell(Convert.ToString(value, CultureInfo.InvariantCulture)),
    };

    public static string FromRows(IEnumerable<IEnumerable<object?>> rows)
    {
        var sb = new StringBuilder();
        foreach (var row in rows)
        {
            // net472 没有 string.Join(char, IEnumerable<string>)，用字符串分隔符版本。
            sb.Append(string.Join("\t", row.Select(FormatValue))).Append('\n');
        }
        return sb.ToString();
    }

    /// <summary>
    /// 从窗格回传的 <c>detail.values</c>（二维 JSON 数组）生成 TSV。
    /// 行宽不齐时按最宽行补空——Excel 的 values 一般整齐，但人工造的 payload 不一定。
    /// </summary>
    public static string FromJson(JsonArray? values, out int rows, out int cols)
    {
        rows = 0;
        cols = 0;
        if (values is null || values.Count == 0) return string.Empty;

        var matrix = new List<List<object?>>(values.Count);
        foreach (var rowNode in values)
        {
            var cells = new List<object?>();
            if (rowNode is JsonArray row)
            {
                foreach (var cell in row) cells.Add(ToClr(cell));
            }
            else
            {
                cells.Add(ToClr(rowNode));
            }

            matrix.Add(cells);
        }

        rows = matrix.Count;
        cols = matrix.Count == 0 ? 0 : matrix.Max(r => r.Count);

        // 补齐列数：行宽不齐时模型会按第一条行的列数去对齐，后面的行列就全错位了
        foreach (var row in matrix)
        {
            while (row.Count < cols) row.Add(null);
        }

        return FromRows(matrix);
    }

    private static object? ToClr(JsonNode? node)
    {
        if (node is null) return null;
        if (node is JsonArray or JsonObject) return node.ToJsonString();

        var value = node.AsValue();
        if (value.TryGetValue<string>(out var s)) return s;
        if (value.TryGetValue<bool>(out var b)) return b;
        if (value.TryGetValue<double>(out var d)) return d;
        if (value.TryGetValue<long>(out var l)) return l;
        return node.ToJsonString();
    }
}
