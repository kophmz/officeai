using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 提交模式（ADR-007）。**用枚举，不用两个 bool**——
/// `atomic` + `each_own_undo` 这种组合从类型层面就不存在，不需要运行时校验。
/// </summary>
public enum CommitModes
{
    /// <summary>整批合成一条撤销（`Excel.run({mergeUndoGroup:true})`）。默认。</summary>
    Atomic,

    /// <summary>逐条执行，各自一条撤销。显式降级，不是"失败后的兜底"。</summary>
    BestEffort,
}

/// <summary>
/// 需要区分错误码的校验。
/// <see cref="IToolArgs.Validate"/> 只能返回一句话（一律 `invalid_args`），
/// 但"调了会清空用户撤销栈的 op"必须报 `op_rejected` 而不是"参数不合法"——
/// 两者对模型的意义完全不同：前者是"别试了"，后者是"改参数再试"。
/// </summary>
public interface IPreflightArgs
{
    ToolEnvelope? Preflight();
}

/// <summary>排序键。<c>col</c> 是区域内的相对列号（1-based），不是工作表列号。</summary>
public sealed record SortKey
{
    [Description("按区域内第几列排序，1-based（1 = 区域最左边那列）。")]
    public required int Col { get; init; }

    [Description("asc 或 desc，默认 asc。")]
    public string? Order { get; init; }

    public bool Ascending => Order is not "desc";
}

/// <summary>
/// 一个 op。词表是封闭集合，字段按 op 取用（不用 oneOf：一个扁平 record 就够了，
/// 反射生成的 schema 才能只有一个来源）。
/// </summary>
public sealed record OpItem
{
    /// <summary>create_pivot 支持的汇总方式。校验与描述共用这一份，别写两处。</summary>
    public static readonly string[] PivotSummaries = ["sum", "avg", "count", "max", "min"];

    [Description("操作名。支持：set_values / set_formulas / set_cell / fill_range / copy_range / move_range / convert_to_values / clear / insert_rows / delete_rows / insert_cols / delete_cols / set_row_height / set_rows_hidden / set_cols_hidden / create_sheet / rename_sheet / delete_sheet / move_sheet / copy_sheet / set_sheet_hidden / protect_sheet / set_number_format / merge / unmerge / format_range / set_col_width / freeze_panes / sort / remove_duplicates / find_replace / filter / set_filter_criteria / clear_filter / create_table / add_table_row / delete_table_row / delete_table / create_chart / edit_chart / delete_visual / add_sparkline / add_shape / create_pivot / refresh_pivot / conditional_format / clear_conditional_formats / set_data_validation / set_hyperlink / set_note / add_defined_name / delete_defined_name / set_page_setup。create_sheet 与写它可以放同一批，但 create_sheet 必须排在前面。")]
    public required string Op { get; init; }

    [Description("A1 记法区域，跨表写 \"Sheet1!B2:D10\"；省略表名用活动表。插删行列时不填它，改填 sheet+at+count。")]
    public string? Address { get; init; }

    [Description("工作表名。address 没带表名时的目标表；插删行列、rename_sheet、freeze_panes 时必填。")]
    public string? Sheet { get; init; }

    [Description("set_values 用：二维值数组，行数列数必须与 address 一致。null 表示该格置空。")]
    public List<List<JsonNode?>>? Values { get; init; }

    [Description("set_formulas 用：二维公式数组，每格以 = 开头，形状必须与 address 一致。")]
    public List<List<string>>? Formulas { get; init; }

    [Description("clear 用：contents（默认，只清内容）/ formats（只清格式）/ all（都清）。")]
    public string? What { get; init; }

    [Description("insert_rows / delete_rows / insert_cols / delete_cols 用：从第几行（列）开始，1-based。")]
    public int? At { get; init; }

    [Description("insert_rows / delete_rows / insert_cols / delete_cols 用：插入或删除多少行（列）。")]
    public int? Count { get; init; }

    [Description("create_sheet / rename_sheet 用：工作表名。")]
    public string? Name { get; init; }

    [Description("create_sheet 用：start / end（默认 end）。")]
    public string? Position { get; init; }

    [Description("set_number_format 用：本地化格式串，如 #,##0.00。format_range 用：格式对象 {bold, italic, fontSize, fontColor, fill, hAlign, vAlign, wrapText, border}。border 形如 {\"edges\":\"all|outside|inside\", \"style\":\"thin|medium|thick|dashed|dotted|double|none\", \"color\":\"#000000\"}，也可以直接给字符串 \"all\"。")]
    public JsonNode? Format { get; init; }

    [Description("merge 用：true 时按行合并（每行各自合并），默认 false 整块合并。")]
    public bool? Across { get; init; }

    [Description("set_col_width 用：要设宽度的列号数组，1-based。")]
    public List<int>? Columns { get; init; }

    [Description("set_col_width 用：字符宽度，如 12。")]
    public double? Width { get; init; }

    [Description("freeze_panes 用：冻结前多少行。0 表示不冻结行。")]
    public int? Rows { get; init; }

    [Description("freeze_panes 用：冻结前多少列。0 表示不冻结列。")]
    public int? Cols { get; init; }

    [Description("sort 用：排序键数组，按顺序生效（第一个为主键）。")]
    public List<SortKey>? Keys { get; init; }

    [Description("sort / remove_duplicates 用：首行是否是表头（表头不参与排序/去重），默认 false。")]
    public bool? HasHeader { get; init; }

    [Description("find_replace 用：要查找的文本（必填，不能是空串）。")]
    public string? Find { get; init; }

    [Description("find_replace 用：替换成什么。空串表示删除匹配内容。")]
    public string? Replace { get; init; }

    [Description("find_replace 用：是否区分大小写，默认 false。")]
    public bool? MatchCase { get; init; }

    [Description("find_replace 用：是否整格完全匹配，默认 false（部分匹配，cat 会匹配 caterpillar）。")]
    public bool? CompleteMatch { get; init; }

    [Description("filter 用：筛选条件对象 {column(1-based 区域内列号), criterion1(如 \">50\" 或 \"=*s\"), criterion2?, operator?(and|or)}。")]
    public JsonNode? Filter { get; init; }

    [Description("create_table 用：内置表格样式名，形如 TableStyleMedium2。不传则用 Excel 默认。")]
    public string? Style { get; init; }

    [Description("create_chart 用：图表类型，如 ColumnClustered / BarClustered / Line / Pie / Doughnut / Area / Scatter。")]
    public string? ChartType { get; init; }

    [Description("create_chart 用：数据系列按行还是按列，rows / columns / auto（默认 auto）。")]
    public string? SeriesBy { get; init; }

    [Description("conditional_format 用：规则对象。cell_value 用 {type:「cell_value」, operate:「greater_than」, formula, formula2?, fill?, font_color?}；contains_text 用 {type:「contains_text」, operate:「contains」, text, fill?, font_color?}。")]
    public JsonNode? Rule { get; init; }

    // ── create_pivot 用 ──────────────────────────────────────
    // 字段一律用**列名**（源数据第一行的文字），不用列号：模型看得懂"工程量"，
    // 看不懂"第 4 列"；列号一旦猜错，建出来的透视表字段是错的却不报错。

    [Description("create_pivot 用：源数据区域，必须含表头，如 \"工程量!A1:D200\"。fill_range / copy_range / move_range 用：源区域，如 \"B2\" 或 \"A1:C10\"。")]
    public string? Source { get; init; }

    [Description("fill_range / copy_range / move_range 用：目标左上角（也可以给与源同形状的整块区域）。复制/移动时源与目标不许重叠。")]
    public string? Target { get; init; }

    [Description("fill_range / copy_range / move_range 用：源区域所在的工作表名（省略则与 sheet 同表）。")]
    public string? SourceSheet { get; init; }

    [Description("set_cell 用：要写入的值（字符串/数字/布尔/null）。以 = 开头按公式写。单个格子用它比 values 省事。")]
    public JsonNode? Value { get; init; }

    [Description("set_cell / set_values / set_formulas 用：写前对账——目标格当前值必须等于它才写，否则返 conflict 且不改。用户可能在你读完之后手工改过格子，靠它避免静默覆盖。")]
    public JsonNode? ExpectedValue { get; init; }

    [Description("set_cell / set_formulas 用：写前对账（公式版）。目标格当前公式必须逐字等于它才写。")]
    public string? ExpectedFormula { get; init; }

    [Description("set_note 用：单元格批注文字（空串表示删除批注）。set_hyperlink 用：链接显示文字，省略则显示 URL。")]
    public string? Text { get; init; }

    [Description("set_hyperlink 用：链接地址，如 https://example.com 或 工作表名!A1。")]
    public string? Url { get; init; }

    [Description("set_rows_hidden / set_cols_hidden 用：true 隐藏，false 显示。省略按 true。")]
    public bool? Hidden { get; init; }

    [Description("set_row_height 用：行高（磅）。")]
    public double? Height { get; init; }

    [Description("protect_sheet 用：保护密码，可省略（省略则无密码保护）。")]
    public string? Password { get; init; }

    [Description("set_data_validation 用：验证规则对象 {kind:「list|whole|decimal|date|text_length」, formula1, formula2?, operator?, allow_blank?, prompt?}。下拉框用 kind:list 且 formula1 给 \"选项A,选项B\" 或 \"=来源区域\"。")]
    public JsonNode? Validation { get; init; }

    [Description("set_page_setup 用：打印设置对象 {orientation:「portrait|landscape」, paper_size?, fit_to_width?, print_area?, print_titles?, margins?}。")]
    public JsonNode? PageSetup { get; init; }

    [Description("edit_chart 用：要改的项 {title?, chart_type?, series_by?, show_legend?, legend_position?}。")]
    public JsonNode? Chart { get; init; }

    [Description("add_table_row / delete_table_row / delete_table 用：表格对象名（省略则用 address 所在的那张表）。")]
    public string? Table { get; init; }

    [Description("add_defined_name / delete_defined_name 用：定义的名称。add 时配合 refers_to 指定引用。")]
    public string? RefersTo { get; init; }

    [Description("create_pivot 用：放到「行」上的字段名数组，如 [\"项目\"]。")]
    public List<string>? PivotRows { get; init; }

    // 下面两个字段名不能叫 columns / values：set_col_width 已经占了 Columns（List<int>），
    // set_values 占了 Values（二维数组）。同一个 record 里同名属性只能有一个，
    // 换个名字比让契约含糊强——描述里已经写明它们是给 create_pivot 用的。

    [Description("create_pivot 用：放到「列」上的字段名数组，一般留空。")]
    public List<string>? PivotColumns { get; init; }

    [Description("create_pivot 用：值字段数组，如 [{\"field\":\"工程量\",\"summarize\":\"sum\"}]。")]
    public List<PivotValue>? ValueFields { get; init; }

    [Description("create_pivot 用：放到「筛选」上的字段名数组，一般留空。")]
    public List<string>? Filters { get; init; }
}

/// <summary>透视表的一个值字段：对哪一列、怎么汇总。</summary>
public sealed record PivotValue
{
    [Description("列名（源数据表头之一）。")]
    public required string Field { get; init; }

    [Description("汇总方式：sum（默认）/ avg / count / max / min。")]
    public string? Summarize { get; init; }

    // net472 引用程序集缺 [NotNullWhen]，这里用 ! 明说"判空之后非空"（不改运行时语义）。
    public string EffectiveSummarize => string.IsNullOrWhiteSpace(Summarize) ? "sum" : Summarize!.Trim().ToLowerInvariant();
}

/// <summary>
/// <c>apply_ops</c>：一批写操作的提交。整个项目的技术心脏。
///
/// 三条硬规则（ADR-007 / ADR-008 / ADR-025）：
/// 1. 规划与执行走**同一条**代码路径——先整批 planOps，再按 plan 写。
///    另写一份"预估逻辑"迟早和真实执行分叉，那种预演比没有更危险。
/// 2. `dry_run` 默认 **false**：规划阶段本来就是"什么都不动"，所以不需要模型多跑一趟。
///    规划失败 → atomic 整批不执行（零落盘）；会覆盖已有内容 → need_confirm 先问人。
///    安全网在工具内部，不在"模型很乖地先预演一次"上。
/// 3. `dry_run=true` 保留给"用户想先看看会改哪些格子"——只看 plan，一个格子都不动。
/// </summary>
[Tool("apply_ops", "按顺序执行一批写操作（只允许写，读操作不许放进批里）。提交前工具会先把整批规划一遍：任一条过不了就整批不执行并返回 need_fix。覆盖已有内容直接执行（快照会进 journal，改错了能 undo），只有删工作表 / 删表格行这类撤不回来的销毁才返回 need_confirm。dry_run=true 只预演不落盘（用户说「先看看」时才用）。", Mutating = true)]
public sealed record ApplyOpsArgs : IToolArgs, IPreflightArgs
{
    /// <summary>一批最多 200 条。再多就该拆成多次任务，便于出错定位。</summary>
    public const int MaxOps = 200;

    // 词表只从 OpCatalog 取：契约、宿主实现集合、指南 op 表三处曾经各写一份 53 个名字，
    // 加一个 op 漏改一处就是「工具不认但指南教了」。ADR-034 之后只剩这一处定义。
    private static readonly HashSet<string> Vocabulary = new(OpCatalog.Names(ToolHosts.Excel), StringComparer.Ordinal);

    /// <summary>
    /// 会清空用户撤销栈的 op（ADR / plan-v2 第四节）。**允许调用的唯一后果是用户丢掉全部撤销历史**，
    /// 所以一律在开流之前拒掉，不执行。
    /// </summary>
    private static readonly HashSet<string> Blacklist = new(StringComparer.Ordinal)
    {
        "pivot_style",
        "query_refresh",
        "slicer_style",
        "doc_properties",
    };

    [Description("操作数组，按顺序执行。只允许写操作；读操作请直接用读工具。")]
    public required List<OpItem> Ops { get; init; }

    [Description("提交模式：atomic（默认，整批合成一条撤销）/ best_effort（逐条执行，各自一条撤销）。")]
    public CommitModes? CommitMode { get; init; }

    [Description("只预演不落盘，默认 false（直接执行——执行前工具自身会把整批规划一遍，失败不会写一半）。只有用户说「先给我看看会改哪些格子」时才传 true。")]
    public bool? DryRun { get; init; }

    [Description("只有「会销毁结构、且 journal 撤不回来」的 op（删工作表 / 删表格行）才需要先问人再传 true。覆盖已有内容、清空区域、改写公式都**不需要**确认——快照已经进 journal，改错了用户点撤销就行。")]
    public bool? Confirm { get; init; }

    public CommitModes EffectiveCommitMode => CommitMode ?? CommitModes.Atomic;

    public bool EffectiveDryRun => DryRun ?? false;

    public bool EffectiveConfirm => Confirm ?? false;

    public string? Validate()
    {
        if (Ops.Count == 0)
        {
            return "ops 不能为空";
        }

        if (Ops.Count > MaxOps)
        {
            return $"一批最多 {MaxOps} 条 op，收到 {Ops.Count}；拆成多次任务更容易定位失败";
        }

        return null;
    }

    /// <summary>
    /// 词表与逐 op 必填字段。放在这里而不是窗格：宿主校验器只能在真机上跑，
    /// 而"ops 里混进一个读操作/黑名单 op"必须在开流之前就拦掉。
    /// </summary>
    public ToolEnvelope? Preflight()
    {
        // 开流前被拦下的每条失败都带 hints（P0-4）。字段名与 op 名单来自真源，
        // 不在这里手写第二份；原有 detail（如 blocked_ops）由 Attach 保留。
        ToolEnvelope Hinted(ToolEnvelope env, OpItem op) =>
            FailureHints.Attach(env, ToolHosts.Excel, op.Op, FailureHints.Submitted(op));

        var blocked = Ops.Where(o => Blacklist.Contains(o.Op)).Select(o => o.Op).Distinct().ToArray();
        if (blocked.Length > 0)
        {
            var list = new JsonArray();
            foreach (var b in blocked) list.Add(b);

            return Hinted(ToolEnvelope.Failure(
                ErrorCodes.OpRejected,
                $"拒绝执行：{string.Join("、", blocked)} 会清空用户的整个撤销栈",
                "这几个 op 不在支持范围内。改格式请用 format_range / set_number_format，其余需求请直接告诉用户",
                new JsonObject { ["blocked_ops"] = list }),
                Ops.First(o => o.Op == blocked[0]));
        }

        for (var i = 0; i < Ops.Count; i++)
        {
            var op = Ops[i];
            var at = $"第 {i + 1} 条 op（{op.Op}）";

            if (!Vocabulary.Contains(op.Op))
            {
                return Hinted(ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    $"{at}：未知操作",
                    $"可用 op：{string.Join(" / ", Vocabulary)}。读操作请用读工具，不要放进批里"), op);
            }

            // 每条 op 只认自己那几个字段：给了别的字段说明它记错了 op 的用法
            var bad = CheckFields(op, at);
            if (bad is not null) return Hinted(bad, op);
        }

        return null;
    }

    private static ToolEnvelope? CheckFields(OpItem op, string at)
    {
        var addressOps = new[]
        {
            "set_values", "set_formulas", "clear", "set_number_format", "merge", "unmerge",
            "format_range", "sort", "remove_duplicates", "find_replace",
            "create_table", "create_chart", "conditional_format", "create_pivot",
        };
        if (addressOps.Contains(op.Op) && string.IsNullOrWhiteSpace(op.Address))
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 address", "给 A1 记法的区域，如 B2:D10");
        }

        switch (op.Op)
        {
            case "create_pivot":
                if (string.IsNullOrWhiteSpace(op.Name))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 name",
                        "透视表名在工作簿内必须唯一，如「按项目汇总」");
                }

                if (string.IsNullOrWhiteSpace(op.Source))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 source",
                        "源数据区域要含表头，如 \"工程量!A1:D200\"");
                }

                if (op.PivotRows is null || op.PivotRows.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 pivot_rows",
                        "透视表至少要一个行字段，用列名，如 [\"项目\"]");
                }

                if (op.ValueFields is null || op.ValueFields.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 value_fields",
                        "至少要一个值字段，如 [{\"field\":\"工程量\",\"summarize\":\"sum\"}]");
                }

                if (op.ValueFields.Any(v => string.IsNullOrWhiteSpace(v.Field)))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 values[].field 不能为空", "填源数据的列名");
                }

                var badSummary = op.ValueFields.FirstOrDefault(v => !OpItem.PivotSummaries.Contains(v.EffectiveSummarize));
                if (badSummary is not null)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 summarize 非法：{badSummary.Summarize}",
                        $"可用：{string.Join(" / ", OpItem.PivotSummaries)}");
                }

                break;

            case "set_values" when op.Values is null || op.Values.Count == 0:
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 values", "给二维数组，行数列数与 address 一致");

            case "set_formulas" when op.Formulas is null || op.Formulas.Count == 0:
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 formulas", "给二维公式数组，每格以 = 开头");

            case "clear" when op.What is not null && op.What is not ("contents" or "formats" or "all"):
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 what 非法：{op.What}", "只能是 contents（默认）/ formats / all");

            case "insert_rows" or "delete_rows" or "insert_cols" or "delete_cols":
                if (string.IsNullOrWhiteSpace(op.Sheet))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 sheet", "插删行列必须指定工作表名");
                }

                if (op.At is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 at 必须 ≥ 1（1-based）", "第 1 行就是 at=1，不是 0");
                }

                if (op.Count is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 count 必须 ≥ 1", null);
                }

                return null;

            case "create_sheet" when string.IsNullOrWhiteSpace(op.Name):
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 name", "给新工作表的名字");

            case "create_sheet" when op.Position is not null && op.Position is not ("start" or "end"):
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 position 非法：{op.Position}", "只能是 start / end");

            case "rename_sheet" when string.IsNullOrWhiteSpace(op.Sheet) || string.IsNullOrWhiteSpace(op.Name):
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 需要 sheet 和 name", "sheet 是原表名，name 是新表名");

            // set_number_format 的 format 是字符串；format_range 的 format 是对象。
            // 同一个字段名两种形态，所以必须在这里分开验，不能只验非空
            case "set_number_format":
                if (op.Format is not JsonValue fmtValue || !fmtValue.TryGetValue<string>(out var fmtText)
                    || string.IsNullOrWhiteSpace(fmtText))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 format 必须是本地化格式串，如 \"#,##0.00\"", "不要传对象");
                }

                return null;

            case "format_range":
                if (op.Format is not JsonObject fmtObj || fmtObj.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 format 必须是格式对象", "形如 {bold:true}，或 {fill 用 #RRGGBB, hAlign 用 center}");
                }

                // border 必须在这里：OpItem.Format 的描述里已经写了它的用法，
                // 白名单漏掉它等于"按描述写就被拒"——模型永远加不上边框。
                var unknownFormat = fmtObj.Select(kv => kv.Key)
                    .Where(k => k is not ("bold" or "italic" or "fontSize" or "fontColor" or "fill"
                        or "hAlign" or "vAlign" or "wrapText" or "border"))
                    .ToArray();
                if (unknownFormat.Length > 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 format 里有不认识的字段：{string.Join(", ", unknownFormat)}",
                        "只支持 bold / italic / fontSize / fontColor / fill / hAlign / vAlign / wrapText / border");
                }

                return null;

            case "set_col_width":
                if (op.Columns is null || op.Columns.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 columns", "给列号数组，1-based，如 [2, 3]");
                }

                if (op.Columns.Any(c => c < 1))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 columns 必须 ≥ 1（1-based）", null);
                }

                if (op.Width is null or <= 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 width 必须 > 0", "单位是字符宽，如 12");
                }

                return null;

            case "freeze_panes":
                if (string.IsNullOrWhiteSpace(op.Sheet))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 sheet", "冻结必须指定工作表名");
                }

                if (op.Rows is < 0 || op.Cols is < 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 rows/cols 不许为负", "0 表示不冻结该方向");
                }

                return null;

            case "copy_sheet":
                if (string.IsNullOrWhiteSpace(op.Sheet))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 sheet", "给要复制的工作表名");
                }

                if (op.Position is not null && op.Position is not ("start" or "end"))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 position 非法：{op.Position}", "只能是 start / end");
                }

                return null;

            case "remove_duplicates":
                if (op.Columns is null || op.Columns.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 缺 columns", "给按哪几列判重，1-based 的区域相对列号，如 [1, 2]");
                }

                if (op.Columns.Any(c => c < 1))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 columns 必须 ≥ 1", null);
                }

                return null;

            case "find_replace":
                if (string.IsNullOrEmpty(op.Find))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 find", "find 不能是空串，否则会匹配所有格子");
                }

                if (op.Replace is null)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 缺 replace", "要删除匹配内容就给空串 \"\"，不要省略字段");
                }

                return null;

            case "filter":
                return CheckFilter(op, at);

            case "create_table":
                if (op.Style is not null && !op.Style.StartsWith("TableStyle", StringComparison.Ordinal))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 style 不是内置样式名：{op.Style}",
                        "内置样式形如 TableStyleLight1 / TableStyleMedium2 / TableStyleDark3");
                }

                return null;

            case "create_chart":
                if (string.IsNullOrWhiteSpace(op.ChartType))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 chart_type", "如 ColumnClustered");
                }

                if (!ChartTypes.Contains(op.ChartType!))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 chart_type 未支持：{op.ChartType}",
                        $"可用：{string.Join(" / ", ChartTypes)}");
                }

                if (op.SeriesBy is not null && op.SeriesBy is not ("rows" or "columns" or "auto"))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 series_by 非法：{op.SeriesBy}", "只能是 rows / columns / auto");
                }

                return null;

            case "conditional_format":
                return CheckConditionalFormat(op, at);

            case "sort":
                if (op.Keys is null || op.Keys.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 keys", "给 keys=[{col:1, order:asc}]，col 是区域内相对列号");
                }

                if (op.Keys.Any(k => k.Col < 1))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 keys.col 必须 ≥ 1（区域内的相对列号）", null);
                }

                var badOrder = op.Keys.FirstOrDefault(k => k.Order is not null and not ("asc" or "desc"));
                if (badOrder is not null)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 keys.order 非法：{badOrder.Order}", "只能是 asc / desc");
                }

                return null;
        }

        return null;
    }

    private static readonly HashSet<string> ChartTypes = new(StringComparer.Ordinal)
    {
        "ColumnClustered", "ColumnStacked", "ColumnStacked100",
        "BarClustered", "BarStacked", "BarStacked100",
        "Line", "LineMarkers", "Pie", "Doughnut", "Area", "Scatter", "Radar",
    };

    private static readonly HashSet<string> CellValueOperators = new(StringComparer.Ordinal)
    {
        "Between", "NotBetween", "EqualTo", "NotEqualTo",
        "GreaterThan", "LessThan", "GreaterThanOrEqual", "LessThanOrEqual",
    };

    private static readonly HashSet<string> TextOperators = new(StringComparer.Ordinal)
    {
        "Contains", "NotContains", "BeginsWith", "EndsWith",
    };

    private static ToolEnvelope? CheckFilter(OpItem op, string at)
    {
        if (op.Filter is not JsonObject filter)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 缺 filter 对象", "形如 {column:1, criterion1:\">50\"}；column 是区域内 1-based 列号");
        }

        var unknown = filter.Select(kv => kv.Key)
            .Where(k => k is not ("column" or "criterion1" or "criterion2" or "operator"))
            .ToArray();
        if (unknown.Length > 0)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 filter 里有不认识的字段：{string.Join(", ", unknown)}",
                "只支持 column / criterion1 / criterion2 / operator");
        }

        if (filter["column"] is not JsonValue columnValue || !columnValue.TryGetValue<int>(out var column) || column < 1)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 filter.column 必须是 ≥1 的整数", "column 是区域内 1-based 列号");
        }

        if (filter["criterion1"] is not JsonValue c1 || !c1.TryGetValue<string>(out var criterion1)
            || string.IsNullOrWhiteSpace(criterion1))
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 filter.criterion1 不能为空", "如 \">50\" 表示大于 50，\"=*s\" 表示以 s 结尾");
        }

        if (filter["criterion2"] is JsonValue c2)
        {
            if (!c2.TryGetValue<string>(out var criterion2) || string.IsNullOrWhiteSpace(criterion2))
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 filter.criterion2 不能为空串", null);
            }

            if (filter["operator"] is not JsonValue opv || !opv.TryGetValue<string>(out var opText)
                || opText is not ("and" or "or"))
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                    $"{at} 给了 criterion2 就必须给 operator", "operator 只能是 and / or");
            }
        }

        return null;
    }

    private static ToolEnvelope? CheckConditionalFormat(OpItem op, string at)
    {
        if (op.Rule is not JsonObject rule)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 缺 rule 对象", "形如 {type:「cell_value」, operate:「greater_than」, formula:「100」, fill:「#FFC7CE」}");
        }

        var type = rule["type"] is JsonValue t && t.TryGetValue<string>(out var tv) ? tv : null;
        if (type is not ("cell_value" or "contains_text"))
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 rule.type 未支持：{type}",
                "当前只做 cell_value（数值比较）和 contains_text（文本包含）；数据条/色阶/图标集未实现");
        }

        var allowed = type == "cell_value"
            ? new[] { "type", "operate", "formula", "formula2", "fill", "font_color" }
            : ["type", "operate", "text", "fill", "font_color"];

        var unknown = rule.Select(kv => kv.Key).Where(k => !allowed.Contains(k)).ToArray();
        if (unknown.Length > 0)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 rule 里有不认识的字段：{string.Join(", ", unknown)}",
                $"type={type} 只支持 {string.Join(" / ", allowed)}");
        }

        if (type == "cell_value")
        {
            if (!OperateOf(rule, CellValueOperators, "cell_value", at, out var error)) return error;

            if (rule["formula"] is not JsonValue f || !f.TryGetValue<string>(out var formula)
                || string.IsNullOrWhiteSpace(formula))
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 rule.formula 不能为空", "如 \"100\" 或 \"=$B$1\"");
            }
        }
        else
        {
            if (!OperateOf(rule, TextOperators, "contains_text", at, out var error)) return error;

            if (rule["text"] is not JsonValue tx || !tx.TryGetValue<string>(out var text)
                || string.IsNullOrEmpty(text))
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 rule.text 不能为空", null);
            }
        }

        return null;
    }

    /// <summary>operate 用小写下划线书写，这里映射到宿主的大驼峰枚举值。</summary>
    private static bool OperateOf(JsonObject rule, HashSet<string> allowed, string type, string at, out ToolEnvelope? error)
    {
        error = null;

        if (rule["operate"] is not JsonValue v || !v.TryGetValue<string>(out var operate) || string.IsNullOrWhiteSpace(operate))
        {
            error = ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 rule.operate 必填",
                type == "cell_value"
                    ? $"可用：{string.Join(" / ", allowed.Select(ToSnake))}"
                    : $"可用：{string.Join(" / ", allowed.Select(ToSnake))}");
            return false;
        }

        var actual = allowed.FirstOrDefault(a => ToSnake(a) == operate);
        if (actual is null)
        {
            error = ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 rule.operate 未支持：{operate}",
                $"可用：{string.Join(" / ", allowed.Select(ToSnake))}");
            return false;
        }

        return true;
    }

    private static string ToSnake(string pascal)
    {
        var sb = new System.Text.StringBuilder(pascal.Length + 4);
        for (var i = 0; i < pascal.Length; i++)
        {
            if (char.IsUpper(pascal[i]) && i > 0) sb.Append('_');
            sb.Append(char.ToLowerInvariant(pascal[i]));
        }
        return sb.ToString();
    }

    public JsonObject ToWire() => new()
    {
        // ops 直接按契约序列化，不手工映射字段——映射一次就是一份新的、会漂的定义
        ["ops"] = JsonSerializer.SerializeToNode(Ops, JsonConfig.Options),
        ["commit_mode"] = EffectiveCommitMode == CommitModes.Atomic ? "atomic" : "best_effort",
        ["dry_run"] = EffectiveDryRun,
        ["confirm"] = EffectiveConfirm,
    };
}

/// <summary><c>write_range</c>：单次写值的语法糖。内部等价于一条 <c>set_values</c> 的 atomic 批。</summary>
[Tool("write_range", "往区域写值（等价于一条 set_values 的 atomic 批）。默认直接执行，覆盖已有内容也一样——快照会进 journal，改错了能用 undo 退回。", Mutating = true)]
public sealed record WriteRangeArgs : IToolArgs
{
    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("A1 记法的目标区域，如 B2:D10。")]
    public required string Address { get; init; }

    [Description("二维值数组，行数列数必须与 address 一致。null 表示该格置空。")]
    public required List<List<JsonNode?>> Values { get; init; }

    [Description("只预演不落盘，默认 false（直接执行）。用户说「先看看」时才传 true。")]
    public bool? DryRun { get; init; }

    public bool EffectiveDryRun => DryRun ?? false;

    public string? Validate()
    {
        if (Address.Trim().Length == 0) return "address 不能为空";
        if (Values.Count == 0) return "values 不能为空";
        return null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("address", Address)
        .Put("values", JsonSerializer.SerializeToNode(Values, JsonConfig.Options))
        .Put("dry_run", EffectiveDryRun);
}

/// <summary><c>set_formula</c>：单次写公式的语法糖。</summary>
[Tool("set_formula", "往区域写公式（等价于一条 set_formulas 的 atomic 批）。覆盖已有内容不再要求确认，靠 undo 兜底。", Mutating = true)]
public sealed record SetFormulaArgs : IToolArgs
{
    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("A1 记法的目标区域，如 D2:D10。")]
    public required string Address { get; init; }

    [Description("二维公式数组，每格以 = 开头，形状必须与 address 一致。")]
    public required List<List<string>> Formulas { get; init; }

    [Description("只预演不落盘，默认 true。")]
    public bool? DryRun { get; init; }

    public bool EffectiveDryRun => DryRun ?? true;

    public string? Validate()
    {
        if (Address.Trim().Length == 0) return "address 不能为空";
        if (Formulas.Count == 0) return "formulas 不能为空";
        return null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("address", Address)
        .Put("formulas", JsonSerializer.SerializeToNode(Formulas, JsonConfig.Options))
        .Put("dry_run", EffectiveDryRun);
}

/// <summary><c>clear_range</c>：清内容 / 清格式 / 全清（op 名是 <c>clear</c>）。</summary>
[Tool("clear_range", "清空区域的内容或格式（等价于一条 clear 的 atomic 批）。默认直接执行，区域里有内容也一样——快照会进 journal，改错了能用 undo 退回。", Mutating = true)]
public sealed record ClearRangeArgs : IToolArgs
{
    [Description("工作表名。省略时用当前活动工作表。")]
    public string? Sheet { get; init; }

    [Description("A1 记法的目标区域。")]
    public required string Address { get; init; }

    [Description("清什么：contents（默认，只清内容）/ formats（只清格式）/ all（都清）。")]
    public string? What { get; init; }

    [Description("只预演不落盘，默认 false（直接执行）。用户说「先看看」时才传 true。")]
    public bool? DryRun { get; init; }

    public string EffectiveWhat => What ?? "contents";

    public bool EffectiveDryRun => DryRun ?? false;

    public string? Validate()
    {
        if (Address.Trim().Length == 0) return "address 不能为空";
        if (EffectiveWhat is not ("contents" or "formats" or "all"))
        {
            return $"what 非法：{EffectiveWhat}，只能是 contents / formats / all";
        }

        return null;
    }

    public JsonObject ToWire() => Wire.Obj()
        .Put("sheet", Sheet)
        .Put("address", Address)
        .Put("what", EffectiveWhat)
        .Put("dry_run", EffectiveDryRun);
}
