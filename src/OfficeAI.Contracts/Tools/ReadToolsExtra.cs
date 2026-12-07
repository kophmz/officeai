using System;
using System.ComponentModel;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// <c>load_guide</c>：按需加载操作指南。
///
/// 为什么需要它：op 词表已经 50+，字段定义与"该选哪个 op"的判据全塞进系统提示词
/// 会到 15k token/轮，而且每条都被压缩到只剩字段名。拆分之后 base 提示词只留目录
/// （一句话说明这份指南管什么），模型真要做那类事之前再把整份取进来。
///
/// 由加载项进程本地执行：指南是磁盘/程序集里的 markdown，页面里没有这种东西。
/// **两个宿主共用**（<see cref="ToolHosts.Any"/>），但目录按 host 分发——
/// Excel 里读不到 Word 的指南，反过来也一样。
///
/// [Tool] 的 description 只能是常量，所以运行时的可用名字清单由
/// <c>ToolRegistry.CreateDefault</c> 用 <c>GuideCatalog.ToolDescription()</c> 覆盖，
/// 不在 attribute 里再手写一份目录。
/// </summary>
[Tool("load_guide", "加载操作指南（guides 传名字数组，一次最多 6 份）。op 的字段定义、取值规则、常见错误都在指南里；可用名字按宿主分发，见系统提示词里的目录。只读、只回答问题不动表时不用加载。", Host = ToolHosts.Any)]
public sealed record LoadGuideArgs : IToolArgs
{
    [Description("要加载的指南名数组，如 [\"writing\"]、[\"formatting\",\"layout\"]。")]
    public required List<string> Guides { get; init; }

    public string? Validate()
    {
        if (Guides is null || Guides.Count == 0) return "guides 不能为空";
        if (Guides.Count > 6) return "一次最多加载 6 份指南；先取最相关的那一份";
        return null;
    }

    public JsonObject ToWire()
    {
        var array = new JsonArray();
        foreach (var guide in Guides) array.Add(guide);

        // 不写成 Wire.Obj()["guides"] = array：赋值表达式的值是被赋的数组，不是 JsonObject。
        var wire = Wire.Obj();
        wire["guides"] = array;
        return wire;
    }
}

/// <summary>
/// <c>get_workbook_context</c>：一次看清整本工作簿。
///
/// **返回一段文本，不是 JSON**——省 token，模型也直接读得懂。
/// 它的定位不是"读数据"，是**回答"这簿里有什么"**，让模型别再用十来步 read_range 去摸。
/// 我们多加了一条它没有的东西：活动表的表头列名（我们的 op 大量按列名寻址，
/// 而它在内存里有 sheetId，读一次很便宜，我们读一次就要一轮）。
/// </summary>
[Tool("get_workbook_context", "一次看清整本工作簿：有哪些表、各表已用区域多大、活动表是哪张、活动表的表头列名、当前选区。开新任务、或不知道有哪些表哪些列时**先调它**，不要逐张 read_range 去摸。数据规模问题（多少行、多少条记录）直接用它给的区域大小回答。")]
public sealed record GetWorkbookContextArgs : IToolArgs
{
    /// <summary>表头最多取这么多列：再宽的表，列名本身也读不完。</summary>
    public const int MaxHeaderColumns = 40;

    [Description("是否带活动表的表头列名，默认 true。")]
    public bool? Headers { get; init; }

    public bool EffectiveHeaders => Headers ?? true;

    public string? Validate() => null;

    public JsonObject ToWire()
    {
        var wire = Wire.Obj();
        wire["headers"] = EffectiveHeaders;
        return wire;
    }
}

/// <summary>
/// <c>select_range</c>：选中并滚动到目标区域，让用户当场看见。
///
/// 单独做成工具的理由不是"操作工作簿"，而是**让改动可见**：模型改完之后
/// 用户还得自己找改了哪里。它同时是一个可被校验的动作——答复里说"已选中 / 已定位"
/// 时，必须真的调过它。
/// </summary>
[Tool("select_range", "选中一块区域并把视图滚动过去，用户能立刻看到你说的是哪一块。改完告诉用户\"看这几格\"时用它，不要只报地址。")]
public sealed record SelectRangeArgs : IToolArgs
{
    [Description("要选中的区域，A1 记法，可带表名如 \"汇总!B2:D20\"。")]
    public required string Address { get; init; }

    [Description("工作表名；address 里带了表名就可以省略。")]
    public string? Sheet { get; init; }

    public string? Validate() => string.IsNullOrWhiteSpace(Address) ? "address 不能为空" : null;

    public JsonObject ToWire() => Wire.Obj().Put("address", Address).Put("sheet", Sheet);
}

/// <summary>
/// <c>find_cells</c> 的 <c>where</c> 值域（P2 / ADR-043）。
/// **只在这里定义一次**：契约校验、工具 description、提示词、指南、测试都取它，
/// 手写第二份值域就是又一次 ADR-035 式的漂移。
/// </summary>
public static class FindCellsWhere
{
    public static readonly string[] All = ["formula", "error", "empty", "number", "text"];

    public static string Description => string.Join(" / ", All);

    public static bool IsValid(string value) => Array.IndexOf(All, value) >= 0;
}

/// <summary>
/// <c>find_cells</c>：跨表查找。为什么不让模型自己 read_range 找：
/// 7 张表逐张读一遍就是 7 步预算，而且大表根本读不完。
/// P2 起还能按单元格**类型**精筛（<c>where</c>）或只探规模（<c>stats</c>），
/// 这两种模式不需要 query——规模探查尤其不许把整片内容塞进上下文。
/// </summary>
[Tool("find_cells", "在工作表或整个工作簿里查找内容，返回命中的 表名/地址/值。支持纯文本、正则、只看错误值；也可用 where 按单元格类型精筛，或 stats=true 只回各类数量、不回单元格内容。用户说\"找一下哪里有 XX\"或\"这表里有多少公式/空值\"时用它，不要逐张表 read_range。")]
public sealed record FindCellsArgs : IToolArgs
{
    /// <summary>一次最多回这么多条：再多模型也看不过来，而且真正的答案通常在前几条。</summary>
    public const int MaxMatches = 200;

    /// <summary>用 where 或 stats=true 时可以省略；纯查找模式必填（见 <see cref="Validate"/>）。</summary>
    [Description("要找的内容。query_type=regex 时按正则解释；用 where 或 stats=true 时可以省略。")]
    public string? Query { get; init; }

    [Description("只查这一张表；省略则查整个工作簿。")]
    public string? Sheet { get; init; }

    [Description("匹配方式：text（默认，包含即可）/ exact（整格相等）/ regex（正则）/ errors（只找错误值）。")]
    public string? QueryType { get; init; }

    [Description("按单元格类型精筛：formula（有公式）/ error（错误值）/ empty（空格）/ number（数字）/ text（文本）。给了它就不必给 query。")]
    public string? Where { get; init; }

    [Description("true = 只回各类型单元格的数量与扫描规模，items 为空；用户问\"有多大 / 有多少公式 / 多少空格\"时用它，别把内容读进上下文。")]
    public bool? Stats { get; init; }

    [Description("是否区分大小写，默认 false。")]
    public bool? MatchCase { get; init; }

    [Description("最多返回多少条，默认 50，上限 200。")]
    public int? MaxResults { get; init; }

    public string EffectiveQueryType =>
        string.IsNullOrWhiteSpace(QueryType) ? "text" : QueryType!.Trim().ToLowerInvariant();

    public string? EffectiveWhere =>
        string.IsNullOrWhiteSpace(Where) ? null : Where!.Trim().ToLowerInvariant();

    public bool EffectiveStats => Stats ?? false;

    public int EffectiveMaxResults => RangeCheck.Clamp(MaxResults ?? 50, 1, MaxMatches);

    public string? Validate()
    {
        var where = EffectiveWhere;
        var modeOnly = where is not null || EffectiveStats;

        if (!modeOnly && string.IsNullOrWhiteSpace(Query))
        {
            return "query 不能为空（用 where 或 stats=true 时可以省略）";
        }

        if (where is not null && !FindCellsWhere.IsValid(where))
        {
            return "where 只能是 " + FindCellsWhere.Description;
        }

        if (EffectiveQueryType is not ("text" or "exact" or "regex" or "errors"))
        {
            return "query_type 只能是 text / exact / regex / errors";
        }

        if (EffectiveQueryType == "regex" && !string.IsNullOrWhiteSpace(Query))
        {
            try
            {
                _ = System.Text.RegularExpressions.Regex.Match(string.Empty, Query!);
            }
            catch (ArgumentException ex)
            {
                return "正则写错了：" + ex.Message;
            }
        }

        return null;
    }

    public JsonObject ToWire()
    {
        var wire = Wire.Obj()
            .Put("query", Query)
            .Put("sheet", Sheet)
            .Put("query_type", EffectiveQueryType)
            .Put("max_results", EffectiveMaxResults)
            .Put("where", EffectiveWhere);
        wire["match_case"] = MatchCase ?? false;
        wire["stats"] = EffectiveStats;
        return wire;
    }
}

/// <summary>
/// <c>read_sheet_features</c>：读工作表上的"非单元格内容"现状——条件格式、数据验证、
/// 定义名称、冻结、隐藏、图形、页面设置。
///
/// 为什么必须有：改之前不看清现状，`clear` 一次就把用户设的条件格式全清了；
/// 而 get_layout 只给尺寸，check_workbook 只报问题，都答不了"现在有没有筛选/验证/名称"。
/// </summary>
[Tool("read_sheet_features", "读工作表已有的设置：条件格式规则、数据验证、定义的名称、冻结窗格、隐藏行列、图形图片、筛选、页面设置。要清理或修改这些设置之前先读，别盲改用户现成的东西。")]
public sealed record ReadSheetFeaturesArgs : IToolArgs
{
    [Description("要读哪张表；省略则读活动表。")]
    public string? Sheet { get; init; }

    [Description("是否包含图形/图片/批注这类对象信息，默认 true。")]
    public bool? IncludeObjects { get; init; }

    public string? Validate() => null;

    public JsonObject ToWire()
    {
        var wire = Wire.Obj().Put("sheet", Sheet);
        wire["include_objects"] = IncludeObjects ?? true;
        return wire;
    }
}

/// <summary>
/// <c>aggregate_range</c>：在宿主里算好再回一个数。
///
/// 为什么不让模型自己算：500 行求和要先把 500 行塞进上下文（约占 3k token），
/// 然后模型口算——两位小数一多就容易算错，用户还查不出来。
/// </summary>
[Tool("aggregate_range", "对一块区域做统计，直接返回结果：sum / avg / count / counta / min / max / median / distinct / stdev。用户问合计、平均、有多少个不重复时用它，不要 read_range 一大片自己算。")]
public sealed record AggregateRangeArgs : IToolArgs
{
    /// <summary>支持的汇总方式。校验与描述共用这一份。</summary>
    public static readonly string[] Functions =
    [
        "sum", "avg", "count", "counta", "min", "max", "median", "distinct", "stdev",
    ];

    [Description("统计区域，A1 记法，可带表名。")]
    public required string Address { get; init; }

    [Description("按哪一列分组，列号 1-based（相对区域第一列）。省略则整块汇总。")]
    public int? GroupByColumn { get; init; }

    [Description("只统计数值列？默认 true（文本、空格跳过）。counta / distinct 不受影响。")]
    public bool? NumericOnly { get; init; }

    [Description("要算的汇总方式数组，如 [\"sum\",\"avg\"]。省略按 sum。")]
    public List<string>? Ops { get; init; }

    [Description("最多回多少个分组，默认 30。分组太多说明该用透视表。")]
    public int? MaxGroups { get; init; }

    [Description("顺带回几个最常见的值（含出现次数），默认 10，上限 50；给 0 不要。回答「有哪些供应商 / 哪类最多」时用它，比逐行读省得多。")]
    public int? TopValues { get; init; }

    public IReadOnlyList<string> EffectiveOps => Ops is null || Ops.Count == 0 ? ["sum"] : Normalized();

    public bool EffectiveNumericOnly => NumericOnly ?? true;

    public int EffectiveMaxGroups => RangeCheck.Clamp(MaxGroups ?? 30, 1, 200);

    public int EffectiveTopValues => RangeCheck.Clamp(TopValues ?? 10, 0, 50);

    private List<string> Normalized()
    {
        var list = new List<string>();
        foreach (var op in Ops!)
        {
            var name = (op ?? string.Empty).Trim().ToLowerInvariant();
            if (name.Length > 0) list.Add(name);
        }

        return list;
    }

    public string? Validate()
    {
        if (string.IsNullOrWhiteSpace(Address)) return "address 不能为空";

        foreach (var op in EffectiveOps)
        {
            if (Array.IndexOf(Functions, op) < 0)
            {
                return "不支持的汇总方式：" + op + "；可用 " + string.Join(" / ", Functions);
            }
        }

        return GroupByColumn is < 1 ? "group_by_column 是 1-based，不能小于 1" : null;
    }

    public JsonObject ToWire()
    {
        var array = new JsonArray();
        foreach (var op in EffectiveOps) array.Add(op);

        var wire = Wire.Obj()
            .Put("address", Address)
            .Put("group_by_column", GroupByColumn);
        wire["ops"] = array;
        wire["numeric_only"] = EffectiveNumericOnly;
        wire["max_groups"] = EffectiveMaxGroups;
        wire["top_values"] = EffectiveTopValues;
        return wire;
    }
}

/// <summary>
/// <c>export_sheet</c>：把**一张工作表**单独存成 xlsx 或 csv。
///
/// 和 <c>export_pdf</c> 的分工：那个是"整本给人看"，这个是"把这一张摘出来单独给"。
/// 用户说"把这个表单独发我 / 存一份 Excel"时用它，不用另建工作簿手抄一遍。
/// </summary>
[Tool("export_sheet", "把某一张工作表单独导出成 .xlsx 或 .csv 存到 users/exports 下，返回文件路径。用户说\"把这个表单独存一份/导出来给我\"时用它。当前工作簿不受影响。")]
public sealed record ExportSheetArgs : IToolArgs
{
    [Description("要导出的工作表名；省略则用活动表。")]
    public string? Sheet { get; init; }

    [Description("导出格式：xlsx（默认）或 csv。csv 只保留当前值，公式会变成数值。")]
    public string? Format { get; init; }

    [Description("文件名，可省略（默认用工作表名）。加不加扩展名都行。")]
    public string? FileName { get; init; }

    public string EffectiveFormat =>
        string.IsNullOrWhiteSpace(Format) ? "xlsx" : Format!.Trim().ToLowerInvariant();

    public string? Validate()
    {
        if (EffectiveFormat is not ("xlsx" or "csv")) return "format 只能是 xlsx 或 csv";

        if (FileName is null) return null;

        return FileName.IndexOfAny(['/', '\\', ':', '*', '?', '"', '<', '>', '|']) >= 0
            ? "file_name 只能是文件名，不许带路径或非法字符"
            : null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("format", EffectiveFormat)
        .Put("file_name", FileName);
}

/// <summary><c>trace_precedents</c>：这个格子的公式引用了谁。</summary>
[Tool("trace_precedents", "查一个格子的公式引用了哪些格（上游），并给出它们当前的值。用户问\"这个数是怎么算出来的 / 引了哪些数据\"时用它。")]
public sealed record TracePrecedentsArgs : IToolArgs
{
    [Description("目标格子，如 \"汇总!D10\"。")]
    public required string Address { get; init; }

    [Description("最多展开几层，默认 1，上限 3。")]
    public int? Depth { get; init; }

    public int EffectiveDepth => RangeCheck.Clamp(Depth ?? 1, 1, 3);

    public string? Validate() => string.IsNullOrWhiteSpace(Address) ? "address 不能为空" : null;

    public JsonObject ToWire()
    {
        var wire = Wire.Obj().Put("address", Address);
        wire["depth"] = EffectiveDepth;
        return wire;
    }
}

/// <summary><c>trace_dependents</c>：谁引用了这个格子（改它会影响谁）。</summary>
[Tool("trace_dependents", "查有哪些格子的公式引用了目标格（下游）。用户问\"改这里会影响哪些数 / 谁在用这一列\"时用它，改数据前用它评估影响面。")]
public sealed record TraceDependentsArgs : IToolArgs
{
    [Description("目标格子，如 \"明细!C5\"。")]
    public required string Address { get; init; }

    [Description("限定在哪张表里找；省略则在整本工作簿里找。")]
    public string? Sheet { get; init; }

    [Description("最多返回多少条，默认 50，上限 200。")]
    public int? MaxResults { get; init; }

    public int EffectiveMaxResults => RangeCheck.Clamp(MaxResults ?? 50, 1, 200);

    public string? Validate() => string.IsNullOrWhiteSpace(Address) ? "address 不能为空" : null;

    public JsonObject ToWire()
    {
        var wire = Wire.Obj()
            .Put("address", Address)
            .Put("sheet", Sheet);
        wire["max_results"] = EffectiveMaxResults;
        return wire;
    }
}

/// <summary>
/// <c>read_formats</c>：只读格式，只回"确实设过格式"的格。
///
/// 与 get_cell_meta 的分工：那个连值一起回，适合"这几格到底是什么"；
/// 这个在"照 A 列的格式把 B 列也设成这样"时用，避免把几十行值也读回来。
/// </summary>
[Tool("read_formats", "读区域的格式（加粗/斜体/字号/字色/填充/数字格式/对齐/边框），只回设过格式的格子。用户说\"照这里的格式来\"时先读它，再照抄到目标区域。")]
public sealed record ReadFormatsArgs : IToolArgs
{
    [Description("区域，A1 记法，可带表名。")]
    public required string Address { get; init; }

    [Description("最多细查多少格，默认 200，上限 1000。超过就自己缩小区间。")]
    public int? MaxCells { get; init; }

    public int EffectiveMaxCells => RangeCheck.Clamp(MaxCells ?? 200, 1, 1000);

    public string? Validate() => string.IsNullOrWhiteSpace(Address) ? "address 不能为空" : null;

    public JsonObject ToWire()
    {
        var wire = Wire.Obj().Put("address", Address);
        wire["max_cells"] = EffectiveMaxCells;
        return wire;
    }
}

/// <summary>net472 没有 Math.Clamp（.NET Core 2.0+ 才有），这里给个等价物。</summary>
internal static class RangeCheck
{
    internal static int Clamp(int value, int min, int max) => value < min ? min : value > max ? max : value;
}
