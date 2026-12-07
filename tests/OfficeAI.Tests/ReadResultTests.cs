using System.Text.Json.Nodes;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts;

namespace OfficeAI.Tests;

/// <summary>
/// 读类结果归一化。这段逻辑不碰 Excel，所以能单测——
/// T3 的三条验收里"TSV 行列数与 Excel 一致"取决于它，"列太多"取决于它的上限保护。
/// </summary>
public sealed class ReadResultTests
{
    private static ToolEnvelope Envelope(JsonArray values) => ToolEnvelope.Success(
        "read_range",
        ["Sheet1!A1:C2 ← 2 行 × 3 列"],
        new JsonObject
        {
            ["sheet"] = "Sheet1",
            ["address"] = "A1:C2",
            ["values"] = values,
        });

    private static JsonArray TwoByThree() =>
    [
        new JsonArray { "品名", "单价", "数量" },
        new JsonArray { "螺栓", 1.5, 20 },
    ];

    [Fact]
    public void values被换成tsv并统计行列()
    {
        var result = ReadResult.Normalize("read_range", Envelope(TwoByThree()));
        var detail = (JsonObject)result.Detail!;

        Assert.True(result.Ok);
        Assert.False(detail.ContainsKey("values"));   // 两份表示一起传纯属浪费
        Assert.Equal(2, detail["rows"]!.GetValue<int>());
        Assert.Equal(3, detail["cols"]!.GetValue<int>());
        Assert.Equal("品名\t单价\t数量\n螺栓\t1.5\t20\n", detail["tsv"]!.GetValue<string>());
        Assert.False(detail["truncated"]!.GetValue<bool>());
        // sheet/address 这些窗格给的原样保留
        Assert.Equal("Sheet1", detail["sheet"]!.GetValue<string>());
    }

    [Fact]
    public void 列数超上限时截断并加warning()
    {
        var wide = new JsonArray();
        var row = new JsonArray();
        for (var i = 0; i < ReadResult.MaxCols + 40; i++) row.Add(i);
        wide.Add(row);

        var result = ReadResult.Normalize("read_range", Envelope(wide));
        var detail = (JsonObject)result.Detail!;

        // 16384 列的 TSV 一条就能把上下文窗口撑爆，必须留一道闸
        Assert.Equal(ReadResult.MaxCols, detail["cols"]!.GetValue<int>());
        Assert.True(detail["cols_truncated"]!.GetValue<bool>());
        Assert.Contains(Warnings.Truncated, result.Warnings!);
    }

    [Fact]
    public void 非读类工具原样返回()
    {
        var envelope = ToolEnvelope.Success("write_range", ["B2 ← 1"], new JsonObject { ["cells"] = 1 });

        var result = ReadResult.Normalize("write_range", envelope);

        Assert.Same(envelope, result);
    }

    [Fact]
    public void 失败信封原样返回()
    {
        var envelope = ToolEnvelope.Failure(ErrorCodes.InvalidRange, "地址越界");

        var result = ReadResult.Normalize("read_range", envelope);

        Assert.Same(envelope, result);
        Assert.Equal(ErrorCodes.InvalidRange, result.Code);
    }

    [Fact]
    public void 没有values时不动detail()
    {
        var envelope = ToolEnvelope.Success("read_range", ["空表"], new JsonObject { ["rows"] = 0 });

        var result = ReadResult.Normalize("read_range", envelope);
        var detail = (JsonObject)result.Detail!;

        Assert.False(detail.ContainsKey("tsv"));
        Assert.Equal(0, detail["rows"]!.GetValue<int>());
    }

    [Fact]
    public void 窗格自己报的分页状态不被覆盖()
    {
        var envelope = Envelope(TwoByThree()) with
        {
            Detail = new JsonObject
            {
                ["values"] = TwoByThree(),
                ["truncated"] = true,
                ["next_offset"] = 500,
            },
        };

        var result = ReadResult.Normalize("read_range", envelope);
        var detail = (JsonObject)result.Detail!;

        Assert.True(detail["truncated"]!.GetValue<bool>());
        Assert.Equal(500, detail["next_offset"]!.GetValue<int>());
    }
}
