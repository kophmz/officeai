using System.Globalization;
using System.Text.Json.Nodes;
using OfficeAI.Core.Model;

namespace OfficeAI.Tests;

/// <summary>
/// TSV 是模型看表格的唯一格式（ADR-010），转义错一个字符整张表就错位。
/// 最容易被写错的两处：反斜杠的转义顺序，以及数字跟着系统区域跑（de-DE 会把 1.5 写成 1,5）。
/// </summary>
public sealed class TsvTests
{
    [Fact]
    public void 制表符与换行被转义()
    {
        Assert.Equal(@"a\tb", Tsv.EscapeCell("a\tb"));
        Assert.Equal(@"a\nb", Tsv.EscapeCell("a\nb"));
    }

    [Fact]
    public void 反斜杠必须最先转义()
    {
        // 单元格里真的有 "反斜杠 + t" 两个字面字符，不能被当成制表符
        Assert.Equal(@"a\\tb", Tsv.EscapeCell(@"a\tb"));
    }

    [Fact]
    public void 回车被删除()
    {
        Assert.Equal(@"a\nb", Tsv.EscapeCell("a\r\nb"));
        Assert.Equal("ab", Tsv.EscapeCell("a\rb"));
    }

    [Fact]
    public void 空串与null都是空单元格()
    {
        Assert.Equal(string.Empty, Tsv.FormatValue(null));
        Assert.Equal(string.Empty, Tsv.FormatValue(""));
    }

    [Fact]
    public void 布尔值用EXCEL的显示形式()
    {
        Assert.Equal("TRUE", Tsv.FormatValue(true));
        Assert.Equal("FALSE", Tsv.FormatValue(false));
    }

    [Fact]
    public void 数字不受系统区域影响()
    {
        var original = Thread.CurrentThread.CurrentCulture;
        try
        {
            // 德语区小数点用逗号：跟着区域跑的话 TSV 会被逗号污染，模型就把一个数读成两列
            Thread.CurrentThread.CurrentCulture = new CultureInfo("de-DE");

            Assert.Equal("1.5", Tsv.FormatValue(1.5));
            Assert.Equal("1234.5678", Tsv.FormatValue(1234.5678));
        }
        finally
        {
            Thread.CurrentThread.CurrentCulture = original;
        }
    }

    [Fact]
    public void 浮点噪声不泄漏到表格里()
    {
        // Excel 里 0.1+0.2 存的就是这个值；G15 让模型看到 0.3 而不是 0.30000000000000004
        Assert.Equal("0.3", Tsv.FormatValue(0.1 + 0.2));
    }

    [Fact]
    public void 从二维JSON数组生成TSV并统计行列()
    {
        var values = new JsonArray
        {
            new JsonArray { "品名", "单价", "数量" },
            new JsonArray { "螺栓", 1.5, 20 },
            new JsonArray { "垫片", 0.25, null },
        };

        var tsv = Tsv.FromJson(values, out var rows, out var cols);

        Assert.Equal(3, rows);
        Assert.Equal(3, cols);
        Assert.Equal("品名\t单价\t数量\n螺栓\t1.5\t20\n垫片\t0.25\t\n", tsv);
    }

    [Fact]
    public void 行宽不齐时补空列()
    {
        var values = new JsonArray
        {
            new JsonArray { "a", "b", "c" },
            new JsonArray { "d" },
        };

        var tsv = Tsv.FromJson(values, out var rows, out var cols);

        Assert.Equal(2, rows);
        Assert.Equal(3, cols);
        // 不补齐的话模型按第一行的列数对齐，第二条行就整体错位
        Assert.Equal("a\tb\tc\nd\t\t\n", tsv);
    }

    [Fact]
    public void 空数组不炸()
    {
        Assert.Equal(string.Empty, Tsv.FromJson(new JsonArray(), out var rows, out var cols));
        Assert.Equal(0, rows);
        Assert.Equal(0, cols);
        Assert.Equal(string.Empty, Tsv.FromJson(null, out _, out _));
    }

    [Fact]
    public void 单元格里的换行不会把行拆开()
    {
        var values = new JsonArray { new JsonArray { "第一行\n第二行", "x" } };

        var tsv = Tsv.FromJson(values, out var rows, out _);

        Assert.Equal(1, rows);                       // 仍然是 1 行
        Assert.Equal(1, tsv.Count(c => c == '\n'));  // 只有行尾那一个真换行
        Assert.Contains(@"第一行\n第二行", tsv);
    }
}
