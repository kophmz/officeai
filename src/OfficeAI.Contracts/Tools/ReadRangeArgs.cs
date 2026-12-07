using System.ComponentModel;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// <c>read_range</c>：读取区域的值。分页由 <see cref="Offset"/> + <see cref="MaxRows"/> 承担，
/// 与 T4 的其余读工具用同一套分页参数——否则模型每换一个工具就要重学一遍分页。
/// </summary>
[Tool("read_range", "读取工作表指定区域的值，返回 TSV 表格与行列数。省略地址时读整张已用区域。")]
public sealed record ReadRangeArgs : IToolArgs
{
    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("A1 表示法的区域地址，如 A1:D20 或 B2。省略时用整张已用区域。")]
    public string? Address { get; init; }

    [Description("一次最多返回多少行，默认 500，上限 5000。")]
    public int? MaxRows { get; init; }

    [Description("跳过前多少行（0 起）。上一页 truncated=true 时，把 next_offset 填到这里取下一页。")]
    public int? Offset { get; init; }

    // 分页口径统一在 Paging：四个读工具的默认值与上限只能有一份
    public int EffectiveMaxRows => Paging.Rows(MaxRows);

    public int EffectiveOffset => Paging.OffsetOf(Offset);

    public string? Validate()
    {
        if (Address is not null && Address.Trim().Length == 0)
        {
            return "address 是空串；要么省略（读已用区域），要么给 A1 表示法的地址";
        }

        return Paging.Validate(MaxRows, Offset);
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("address", Address)
        .Put("max_rows", EffectiveMaxRows)
        .Put("offset", EffectiveOffset);
}
