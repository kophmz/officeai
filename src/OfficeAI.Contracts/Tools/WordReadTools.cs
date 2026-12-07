using System.ComponentModel;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// Word 侧的读层。设计：「文档块列表」——
/// **段落索引就是寻址单位**（1-based），模型永远不猜位置——和 Excel 用 A1 地址是同一件事。
///
/// 为什么要一次性给"块列表 + 统计 + 表格 + 页眉页脚 + 选区"：
/// 少给一样，模型就得多跑一轮；而 Word 的每一轮都要过一遍 COM 桥，比 Excel 贵。
/// </summary>
public static class WordPaging
{
    public const int DefaultMaxParagraphs = 200;
    public const int HardMaxParagraphs = 2000;

    /// <summary>单次 read_blocks 回多少字符。整篇几万字塞进上下文等于把预算烧光。</summary>
    public const int DefaultMaxChars = 20_000;
    public const int HardMaxChars = 60_000;

    public static string? Validate(int? maxParagraphs, int? offset)
    {
        if (maxParagraphs is < 1 or > HardMaxParagraphs)
        {
            return $"max_paragraphs 必须在 1..{HardMaxParagraphs} 之间，收到 {maxParagraphs}";
        }

        return offset is < 0 ? $"offset 不许为负，收到 {offset}" : null;
    }
}

/// <summary>
/// <c>read_document</c>：Word 的"看一眼"。给段落块列表（索引|样式|预览）、全文统计、
/// 表格清单、页眉页脚、当前选区。
/// </summary>
[Tool("read_document",
    "读当前 Word 文档：段落块列表（1-based 索引|样式|内容预览）、全文统计、表格清单、页眉页脚、当前选区。改文档之前先调它。",
    Host = ToolHosts.Word)]
public sealed record ReadDocumentArgs : IToolArgs
{
    [Description("跳过前多少段（0 起）。上一页返回 truncated=true 时把 next_offset 填这里。")]
    public int? Offset { get; init; }

    [Description("一次最多回多少段，默认 200，上限 2000。")]
    public int? MaxParagraphs { get; init; }

    [Description("是否带表格清单（行×列、首行预览），默认 true。")]
    public bool? IncludeTables { get; init; }

    [Description("是否带页眉页脚文本，默认 true。")]
    public bool? IncludeHeaders { get; init; }

    /// <summary>
    /// 按类别只读一类（ADR-046）。值域只在 <see cref="WordReadSections.All"/> 定义；
    /// 不给就是原来的文档概要，回包一个字段都不多——「不取时体积不涨」是硬判据。
    /// </summary>
    [Description("只回一类信息时给：可选值见工具描述里的清单。一次只取一类；不给就是原来的文档概要。")]
    public string? Section { get; init; }

    [Description("按类别读时最多回多少字符，默认 20000，上限 60000；超了截断并给 next_offset。")]
    public int? MaxChars { get; init; }

    public int EffectiveOffset => Offset ?? 0;

    public int EffectiveMaxParagraphs => MaxParagraphs ?? WordPaging.DefaultMaxParagraphs;

    public bool EffectiveIncludeTables => IncludeTables ?? true;

    public bool EffectiveIncludeHeaders => IncludeHeaders ?? true;

    public string? EffectiveSection =>
        string.IsNullOrWhiteSpace(Section) ? null : Section!.Trim().ToLowerInvariant();

    public int EffectiveMaxChars => MaxChars ?? WordPaging.DefaultMaxChars;

    public string? Validate()
    {
        var baseError = WordPaging.Validate(MaxParagraphs, Offset);
        if (baseError is not null) return baseError;

        var section = EffectiveSection;
        if (section is not null && !WordReadSections.IsValid(section))
        {
            return WordReadSections.InvalidMessage(section);
        }

        if (MaxChars is < 1 or > WordPaging.HardMaxChars)
        {
            return $"max_chars 必须在 1..{WordPaging.HardMaxChars} 之间，收到 {MaxChars}";
        }

        return null;
    }

    public JsonObject ToWire()
    {
        var wire = Wire.Obj()
            .Put("offset", EffectiveOffset)
            .Put("max_paragraphs", EffectiveMaxParagraphs)
            .Put("include_tables", EffectiveIncludeTables)
            .Put("include_headers", EffectiveIncludeHeaders);

        // 没给 section 时 wire 一个字段都不多（"不取时体积不涨"从入参就开始算）。
        if (EffectiveSection is { } section)
        {
            wire["section"] = section;
            wire["max_chars"] = EffectiveMaxChars;
        }

        return wire;
    }
}

/// <summary>
/// <c>read_blocks</c>：按段落索引读全文。
/// 存在的理由和 read_blocks 一样——块列表里的预览是截断的，
/// **凭截断的预览去改写会丢内容**，而这正是模型最爱犯的错。
/// </summary>
[Tool("read_blocks",
    "按段落索引读全文（1-based）。给 paragraphs 列表，或 from/to 区间。块列表里的预览是截断的，要改写某段之前先用它读全。",
    Host = ToolHosts.Word)]
public sealed record ReadBlocksArgs : IToolArgs
{
    [Description("要读的段落索引（1-based），例如 [3,4,5]。与 from/to 二选一。")]
    public List<int>? Paragraphs { get; init; }

    [Description("区间起点（1-based，含）。配合 to 使用。")]
    public int? From { get; init; }

    [Description("区间终点（1-based，含）。")]
    public int? To { get; init; }

    [Description("最多回多少字符，默认 20000，上限 60000。超了会截断并给 next_from。")]
    public int? MaxChars { get; init; }

    public int EffectiveMaxChars => MaxChars ?? WordPaging.DefaultMaxChars;

    /// <summary>展开成要读的段落号；两种寻址都没给就是 invalid_args。</summary>
    public List<int> ResolveIndexes()
    {
        // Enumerable.Order() 是 .NET 7+；net472 用 OrderBy，语义一致。
        if (Paragraphs is { Count: > 0 })
        {
            return Paragraphs.Where(p => p >= 1).Distinct().OrderBy(p => p).ToList();
        }

        if (From is > 0 && To is > 0 && To >= From)
        {
            // 上限保护：from=1,to=999999 会构造一个巨大的列表，白白吃内存
            var take = Math.Min(To.Value - From.Value + 1, WordPaging.HardMaxParagraphs);
            return [.. Enumerable.Range(From.Value, take)];
        }

        return [];
    }

    public string? Validate()
    {
        if (MaxChars is < 1 or > WordPaging.HardMaxChars)
        {
            return $"max_chars 必须在 1..{WordPaging.HardMaxChars} 之间，收到 {MaxChars}";
        }

        if (Paragraphs is { Count: > 0 } && (From is not null || To is not null))
        {
            return "paragraphs 与 from/to 只能二选一，别同时给";
        }

        return ResolveIndexes().Count == 0
            ? "要么给 paragraphs（如 [3,4]），要么给 from + to（都 >= 1 且 to >= from）"
            : null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("paragraphs", ResolveIndexes())
        .Put("max_chars", EffectiveMaxChars);
}

/// <summary>
/// <c>word_probe</c>：现场诊断（COM 版）。
///
/// 纯 COM 加载项没有 API 版本矩阵可问，这里回报的是**这台 Word 实际有什么**：
/// 版本 / 是否开着文档 / 目录、批注、域、节是否可用、段落数，
/// 以及 ADR-041 新增的批注数、修订数与文档级 TrackRevisions 开关。
/// 模型拿它判断"这个对象在不在"，排查时也不用再猜宿主形态。
/// </summary>
[Tool("word_probe",
    "现场诊断：返回当前 Word 的版本、是否打开文档、目录/批注/域/节是否可用、段落数，"
    + "以及 comment_count / revision_count / track_revisions（文档是否开着修订）等实际状态。"
    + "不确定某个对象在不在、或工具报错要查宿主时先调它。纯 COM 加载项，不提供 API 版本矩阵。",
    Host = ToolHosts.Word)]
public sealed record WordProbeArgs : IToolArgs
{
    public string? Validate() => null;

    public JsonObject ToWire() => Wire.Obj();
}

/// <summary>
/// <c>check_document</c>：Word 版体检。和 Excel 的 <c>check_workbook</c> 同一个分工——
/// **这里只报"哪里不像话"，不替用户决定改不改**。
///
/// 存在的理由：改完文档说"弄好了"没有可观测的判据。占位文字还在、标题跳级、
/// 正文出现五种字号，这些模型改完自己是看不见的（它读的是文本，不是版式）。
/// </summary>
[Tool("check_document",
    "体检当前 Word 文档：残留占位文字、标题跳级、连续空段落、同级标题对齐不一致、正文字号种类过多；"
    + "表格部分查列数过多、整列空白、空格子过多；编号部分查多级编号却用正文样式、同级重号、断号、乱序。"
    + "改完文档收尾之前跑一遍。检查编号要给足 max_paragraphs（断号可能落在最后几章）。",
    Host = ToolHosts.Word)]
public sealed record CheckDocumentArgs : IToolArgs
{
    [Description("最多扫多少段，默认 500，上限 2000。超了会截断并给 next_offset。")]
    public int? MaxParagraphs { get; init; }

    public int EffectiveMaxParagraphs => MaxParagraphs ?? 500;

    public string? Validate() => MaxParagraphs is < 1 or > 2000
        ? $"max_paragraphs 必须在 1..2000 之间，收到 {MaxParagraphs}"
        : null;

    public JsonObject ToWire() => Wire.Obj().Put("max_paragraphs", EffectiveMaxParagraphs);
}

/// <summary>
/// <c>list_comments</c>：读批注。
///
/// 为什么读和写走两个地方：真机实测**批注只挂在 range 上**——`range.insertComment` 有、
/// `body.insertComment` 没有；而读取只有集合 `document.comments`。
/// 换句话说"加"和"看"是两套 API，少接一边就是"能加但看不见自己加了什么"。
/// </summary>
[Tool("list_comments",
    "列出文档里的批注（内容、作者、时间、是否已解决）。用户问「有多少条批注 / 谁提了什么意见」时用它。",
    Host = ToolHosts.Word)]
public sealed record ListCommentsArgs : IToolArgs
{
    [Description("最多回多少条，默认 50，上限 500。")]
    public int? MaxItems { get; init; }

    public int EffectiveMaxItems => MaxItems ?? 50;

    public string? Validate() => MaxItems is < 1 or > 500
        ? $"max_items 必须在 1..500 之间，收到 {MaxItems}"
        : null;

    public JsonObject ToWire() => Wire.Obj().Put("max_items", EffectiveMaxItems);
}
