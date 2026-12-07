using System.ComponentModel;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 读类工具统一的分页口径（T4 要求四个读工具用同一套参数）。
/// 数字只在这里出现一次——默认 500、上限 5000 散到四个 record 里迟早会不一致。
/// </summary>
public static class Paging
{
    public const int DefaultMaxRows = 500;
    public const int HardMaxRows = 5000;
    public const int DefaultOffset = 0;

    public static int Rows(int? maxRows) => maxRows ?? DefaultMaxRows;

    public static int OffsetOf(int? offset) => offset ?? DefaultOffset;

    public static string? Validate(int? maxRows, int? offset)
    {
        if (maxRows is < 1 or > HardMaxRows)
        {
            return $"max_rows 必须在 1..{HardMaxRows} 之间，收到 {maxRows}";
        }

        if (offset is < 0)
        {
            return $"offset 不许为负，收到 {offset}";
        }

        return null;
    }
}

/// <summary>
/// <c>list_sheets</c>：先看清有哪几张表、哪张有数据、哪张是活动表。
/// 模型在不知道表名时应该先调它，而不是猜——猜错就是 <c>sheet_not_found</c> 一轮。
/// </summary>
[Tool("list_sheets", "列出工作簿里所有工作表：名称、位置、可见性、已用区域大小，并标出当前活动表。")]
public sealed record ListSheetsArgs : IToolArgs
{
    [Description("是否包含隐藏工作表，默认 true。")]
    public bool? IncludeHidden { get; init; }

    public bool EffectiveIncludeHidden => IncludeHidden ?? true;

    public string? Validate() => null;

    public JsonObject ToWire() => Wire.Obj().Put("include_hidden", EffectiveIncludeHidden);
}

/// <summary>
/// <c>read_used_range</c>：只读有值的格子，不需要先知道地址。
/// 与 <see cref="ReadRangeArgs"/> 的区别只是"不给地址"——实现上是同一条代码路径，
/// 不是另一套逻辑（窗格侧就是调 read_range 并改 op）。
/// </summary>
[Tool("read_used_range", "读取工作表整张已用区域（只算有值的格子），返回 TSV 与行列数。不知道范围时先用它。")]
public sealed record ReadUsedRangeArgs : IToolArgs
{
    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("一次最多返回多少行，默认 500，上限 5000。")]
    public int? MaxRows { get; init; }

    [Description("跳过前多少行（0 起）。上一页 truncated=true 时，把 next_offset 填到这里取下一页。")]
    public int? Offset { get; init; }

    public int EffectiveMaxRows => Paging.Rows(MaxRows);

    public int EffectiveOffset => Paging.OffsetOf(Offset);

    public string? Validate() => Paging.Validate(MaxRows, Offset);

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("max_rows", EffectiveMaxRows)
        .Put("offset", EffectiveOffset);
}

/// <summary>
/// <c>get_cell_meta</c>：读格式与公式。
/// 要判断"这格是数字还是文本""这里的格式是不是被改坏了""这格是公式还是值"，只能靠它——
/// <c>read_range</c> 只给值，看不出格式（实测 <c>numberFormat</c> 和 <c>numberFormatLocal</c>
/// 对纯数值格式返回相同串，所以这里固定用 <c>numberFormatLocal</c>，见 ADR / plan-v2 第二节）。
/// </summary>
[Tool("get_cell_meta", "读取区域内每个格子的文本、值、公式、本地数字格式。判断格式或公式时用它，不要靠 read_range 猜。")]
public sealed record GetCellMetaArgs : IToolArgs
{
    /// <summary>元数据比值啰嗦得多，默认只回 50 行。</summary>
    public const int DefaultMaxRows = 50;

    /// <summary>超过 500 行基本没人会读，也没法塞进上下文。</summary>
    public const int HardMaxRows = 500;

    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("必填。A1 表示法的区域，如 A1:D20。区域别太大，元数据是每格一条。")]
    public required string Address { get; init; }

    [Description("一次最多返回多少行，默认 50，上限 500。列数另受每页 800 格的上限约束。")]
    public int? MaxRows { get; init; }

    [Description("跳过前多少行（0 起）。上一页 truncated=true 时，把 next_offset 填到这里取下一页。")]
    public int? Offset { get; init; }

    [Description("是否附带视觉格式（加粗/斜体/字号/字色/填充/对齐/换行）。默认 true。每格只回报**非默认**的键，所以默认格式的格子不会变胖。")]
    public bool? IncludeFormat { get; init; }

    public int EffectiveMaxRows => MaxRows ?? DefaultMaxRows;

    public bool EffectiveIncludeFormat => IncludeFormat ?? true;

    public int EffectiveOffset => Paging.OffsetOf(Offset);

    public string? Validate()
    {
        if (MaxRows is < 1 or > HardMaxRows)
        {
            return $"max_rows 必须在 1..{HardMaxRows} 之间，收到 {MaxRows}";
        }

        if (Offset is < 0)
        {
            return $"offset 不许为负，收到 {Offset}";
        }

        if (Address.Trim().Length == 0)
        {
            return "address 是必填项，而且不能是空串";
        }

        return null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("address", Address)
        .Put("max_rows", EffectiveMaxRows)
        .Put("offset", EffectiveOffset)
        .Put("include_format", EffectiveIncludeFormat);
}

/// <summary>
/// <c>read_selection</c>：读用户当前选中的区域。
///
/// 用户说"把这块加粗""这几行是什么"时，地址在他脑子里，不在我们的参数里。
/// 没有这个工具就只能反问他"你要改哪一块"，一句话的事变成两轮。
/// </summary>
[Tool("read_selection", "读用户当前选中的区域（表名 + 地址 + 值）。用户说\"这块/选中这些/这里\"时先用它，不要猜地址也不要反问他。")]
public sealed record ReadSelectionArgs : IToolArgs
{
    [Description("一次最多返回多少行，默认 200，上限 2000。选区太大时只回地址并让你改用 read_range 分页。")]
    public int? MaxRows { get; init; }

    public int EffectiveMaxRows => MaxRows ?? 200;

    public string? Validate()
    {
        if (MaxRows is < 1 or > 2000)
        {
            return $"max_rows 必须在 1..2000 之间，收到 {MaxRows}";
        }

        return null;
    }

    public JsonObject ToWire() => Wire.Obj().Put("max_rows", EffectiveMaxRows);
}

/// <summary>
/// <c>get_layout</c>：表的结构与版式。
///
/// 为什么需要它：`read_range` 给的是"格子里的值"，而"这表看着花了"是**渲染层**的事——
/// 列宽挤成 `###`、备注换行被行高压住、列被隐藏、冻结没设。这些原本只能靠截图看，
/// 但截图只有可见区域、还看不清数值。列出结构就能用数据判断七八成。
/// </summary>
[Tool("get_layout", "读表的结构与版式：列宽（标出可能不足的）、异常行高（被压住的）、隐藏行列、冻结窗格、表格对象、图表、自动筛选。判断\"显示被挤压/版式不齐\"用它，比截图更准。")]
public sealed record GetLayoutArgs : IToolArgs
{
    public const int DefaultMaxCols = 64;
    public const int HardMaxCols = 256;

    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("最多回报多少列，默认 64，上限 256。")]
    public int? MaxCols { get; init; }

    public int EffectiveMaxCols => MaxCols ?? DefaultMaxCols;

    public string? Validate()
    {
        if (MaxCols is < 1 or > HardMaxCols)
        {
            return $"max_cols 必须在 1..{HardMaxCols} 之间，收到 {MaxCols}";
        }

        return null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("max_cols", EffectiveMaxCols);
}

/// <summary>
/// <c>check_workbook</c>：改完表必须跑的自动检查（ADR-012 起步，P2 / ADR-043 扩到 9 条）。
/// **规则名清单不在 attribute 里手写**：<c>ToolRegistry.CreateDefault</c> 会把
/// <c>CheckRules.Describe(excel)</c> 追加到描述里，和 <c>detail.rules</c> 同一份真源。
/// <c>col_too_narrow_probable</c> 只能是 warning——看不到 <c>###</c>，按长度估必然有误报。
/// </summary>
[Tool("check_workbook", "检查工作表并报出可修的问题。改完表一定要跑。用户说\"整个工作簿 / 所有表都查一遍\"时用 all=true，一次查完，别逐表调。")]
public sealed record CheckWorkbookArgs : IToolArgs
{
    public const int DefaultMaxRows = 2000;
    public const int HardMaxRows = 20000;

    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    /// <summary>
    /// 查全部**可见**工作表。刻意做成显式开关，而不是"省略 sheet 就查全部"——
    /// 现有模型已经学会"省略 sheet = 活动表"，改默认含义会让它突然把 7 张表都查一遍。
    /// 隐藏表跳过：那是中间计算，用户看的是可见的那几张，查它只产生噪音。
    /// </summary>
    [Description("true = 检查全部可见工作表（用户说\"整个工作簿\"时用）。和 sheet 互斥，同时给时 all 优先。")]
    public bool? All { get; init; }

    [Description("跳过前多少行（0 起），超大表分批检查用。")]
    public int? Offset { get; init; }

    [Description("一次最多检查多少行，默认 2000，上限 20000。")]
    public int? MaxRows { get; init; }

    public int EffectiveOffset => Paging.OffsetOf(Offset);

    public int EffectiveMaxRows => MaxRows ?? DefaultMaxRows;

    public string? Validate()
    {
        if (MaxRows is < 1 or > HardMaxRows)
        {
            return $"max_rows 必须在 1..{HardMaxRows} 之间，收到 {MaxRows}";
        }

        return Offset is < 0 ? $"offset 不许为负，收到 {Offset}" : null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("all", All)
        .Put("max_rows", EffectiveMaxRows)
        .Put("offset", EffectiveOffset);
}

/// <summary>
/// <c>read_attachment</c>：分页读附件的提取文本。
/// 由加载项进程本地读文件（ADR-032 后已无 Bridge / Office.js 沙箱，也不存在派给窗格这一层）。
/// **两个宿主共用**：附件落在 Core/Attachments 的同一份目录里，Word 侧从 ADR-051 起也能读，
/// 别给它另造一个 word_read_attachment（同一件事两份契约必然漂）。
/// </summary>
[Tool("read_attachment", "读用户拖进来的附件内容。长文件分页读：结果会给 total_chars 与 next_offset，翻页就把 offset 设成 next_offset。回答涉及时先读，不要从文件名猜内容。",
    Host = ToolHosts.Any)]
public sealed record ReadAttachmentArgs : IToolArgs
{
    [Description("附件 id 或文件名，从附件列表里抄。")]
    public required string Attachment { get; init; }

    [Description("从第几个字符开始读，0 起。翻页时用上一页返回的 next_offset。")]
    public int? Offset { get; init; }

    [Description("这一页最多读多少字符，默认 24000，上限 24000。")]
    public int? MaxChars { get; init; }

    public string? Validate() => Offset is < 0 ? $"offset 不许为负，收到 {Offset}" : null;

    public JsonObject ToWire() => Wire.Obj()
        .Put("attachment", Attachment)
        .Put("offset", Offset ?? 0)
        .Put("max_chars", MaxChars ?? 24000);
}

/// <summary>
/// <c>export_pdf</c>：让 Office 用 COM 把当前工作簿直接导出成 PDF 文件。
/// 只产文件、不产图——模型看不到画面，看效果的是用户本人（ADR-037）。
/// </summary>
[Tool("export_pdf", "把当前工作簿导出成 PDF 存到本机 data/exports 下，返回文件路径。只给路径、不返回图片；用户要自己看效果时用它，别拿它核对排版。")]
public sealed record ExportPdfArgs : IToolArgs
{
    [Description("文件名（不含路径），省略则用 工作簿名-时间戳.pdf。")]
    public string? FileName { get; init; }

    public string? Validate()
    {
        if (FileName is null) return null;
        if (FileName.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) >= 0)
        {
            return "file_name 只能是文件名，不许带路径或非法字符";
        }

        return FileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ? null : "file_name 必须以 .pdf 结尾";
    }

    public JsonObject ToWire() => Wire.Obj().Put("file_name", FileName);
}
