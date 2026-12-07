using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 一个 Word op。和 Excel 的 <see cref="OpItem"/> 同一套设计：**扁平 record + 封闭词表**，
/// 字段按 op 取用。不用 oneOf 是因为 schema 只能有一份来源，而反射只认 record。
///
/// 与 Excel 最大的区别：**寻址单位是段落索引**，且索引全部按"本批开始前"解释。
/// 所以结构性 op（插段/删段/插表）必须排在最后一条——这条在 <see cref="WordApplyOpsArgs.Preflight"/>
/// 里开流前就拦掉，不指望模型记住。
/// </summary>
public sealed record WordOpItem
{
    [Description("操作名：set_paragraph_text / replace_text / set_style / set_font / set_paragraph_format / insert_paragraph / delete_paragraphs / insert_table / delete_table_column / insert_table_row / delete_table_row / insert_table_column / merge_table_cells / split_table_cell / set_table_cell_format / set_table_style / insert_toc / update_fields / insert_bookmark / set_header_footer / set_page_setup / insert_section_break / add_comment / reply_comment / resolve_comment / accept_changes / reject_changes。delete_comment 与 restore_block 是撤销专用的内部 op。")]
    public required string Op { get; init; }

    [Description("单段操作用：段落索引（1-based），如 3。set_paragraph_text / restore_block 用它。")]
    public int? Paragraph { get; init; }

    [Description("多段操作用：段落索引数组（1-based），如 [3,4,5]。与 from/to 二选一。")]
    public List<int>? Paragraphs { get; init; }

    [Description("区间起点（1-based，含）。配合 to 使用，适合整片改格式。")]
    public int? From { get; init; }

    [Description("区间终点（1-based，含）。")]
    public int? To { get; init; }

    [Description("set_paragraph_text / insert_paragraph / restore_block 用：这一段要写成什么（空串=清空正文）。add_comment / reply_comment 用：批注/回复内容，不能为空。set_header_footer 用：页眉/页脚文字，可含 {PAGE} / {NUMPAGES} 占位；空串=清空，省略=只改 link_to_previous。")]
    public string? Text { get; init; }

    [Description("replace_text 用：要查找的文本，不能是空串。逐段匹配（不跨段）。")]
    public string? Find { get; init; }

    [Description("replace_text 用：替换成什么。空串表示删掉匹配内容。")]
    public string? Replace { get; init; }

    [Description("replace_text 用：是否区分大小写，默认 false。")]
    public bool? MatchCase { get; init; }

    [Description("set_style 用：英文内置样式名，如 Heading1 / Heading2 / Title / Normal / ListParagraph。")]
    public string? StyleBuiltIn { get; init; }

    [Description("set_style 用：中文/本地化样式名，如「标题 1」。与 style_built_in 二选一，优先用英文内置名。")]
    public string? Style { get; init; }

    [Description("set_font 用：字体对象 {bold, italic, underline, size, name, color}。underline 用 single/double/none 或布尔；size 单位磅；color 用 #RRGGBB。")]
    public JsonNode? Font { get; init; }

    [Description("set_paragraph_format 用：段落格式对象 {alignment, space_before, space_after, line_spacing, left_indent, first_line_indent}。alignment 用 left/center/right/justify；缩进与间距单位磅。")]
    public JsonNode? Format { get; init; }

    [Description("insert_paragraph / insert_toc / insert_section_break 用：第几段（1-based）。insert_paragraph 是插到这一段旁边（插到末尾填「总段数+1」）；insert_toc 是插到这一段之前，不传就插到文档最开头；insert_section_break 是插到这一段之前，不传就插到文末。")]
    public int? At { get; init; }

    [Description("insert_paragraph 用：before（默认，插到第 at 段之前）/ after（插到第 at 段之后）。")]
    public string? Position { get; init; }

    [Description("reply_comment / resolve_comment / delete_comment 用：批注序号（1-based，顶层 Comments 集合顺序，与 list_comments 的 index 一致）。按本批开始前解释；reply_comment 会插入新批注让后面的序号 +1，所以它是结构性 op、必须本批最后一条。delete_comment 的序号只能来自 add_comment 的 undo_records[].before.comment_index——撤销专用，不要自己编。")]
    public int? CommentIndex { get; init; }

    [Description("resolve_comment 用：true=设为已解决，false=重新打开。省略就是 true。Done 是线程级：改一条批注，整条线程（主批注+所有回复）一起翻。")]
    public bool? Done { get; init; }

    [Description("insert_toc 用：收入目录的最高标题级别，默认 1。")]
    public int? UpperHeadingLevel { get; init; }

    [Description("insert_toc 用：收入目录的最低标题级别，默认 3。")]
    public int? LowerHeadingLevel { get; init; }

    [Description("insert_toc 用：是否显示页码，默认 true。")]
    public bool? IncludePageNumbers { get; init; }

    [Description("insert_toc 用：页码是否右对齐（带前导点），默认 true。")]
    public bool? RightAlignPageNumbers { get; init; }

    [Description("insert_toc 用：是否用内置标题样式生成目录，默认 true。")]
    public bool? UseBuiltInHeadingStyles { get; init; }

    [Description("insert_table 用：行数。表格插在文档末尾。")]
    public int? Rows { get; init; }

    [Description("insert_table 用：列数。")]
    public int? Columns { get; init; }

    [Description("insert_table 用：二维文本数组，形状必须是 rows × columns。省略就是空表格。")]
    public List<List<string>>? Values { get; init; }

    [Description("delete_table_column 用：第几张表（1-based）。read_document 的 tables 顺序就是表序号。")]
    public int? Table { get; init; }

    [Description("delete_table_column 用：从第几列开始删（1-based）。count>1 时连续往后删。")]
    public int? Column { get; init; }

    [Description("表格 op 用：连续几行/几列，默认 1，上限 100。delete_table_column / insert_table_row / delete_table_row / insert_table_column 都用它。只删整行/整列空白是安全的；有内容必须先 confirm。")]
    public int? Count { get; init; }

    [Description("表格 op 用：行号（1-based）。insert_table_row 是插到这一行之前（填「行数+1」插到末尾）；merge_table_cells 是矩形起点行。")]
    public int? Row { get; init; }

    [Description("merge_table_cells / set_table_cell_format 用：矩形终点行（含），必须 ≥ row。")]
    public int? ToRow { get; init; }

    [Description("merge_table_cells / set_table_cell_format 用：矩形终点列（含），必须 ≥ column。")]
    public int? ToColumn { get; init; }

    [Description("set_table_cell_format 用：单元格格式对象 {shading, vertical_alignment, bold, italic, font_size, font_color, alignment}。shading / font_color 用 #RRGGBB；vertical_alignment 用 top/center/bottom；alignment 用 left/center/right/justify。")]
    public JsonNode? CellFormat { get; init; }

    [Description("set_table_style 用：Word 表格样式名，用本机本地化名（如「网格型」「网格表 1 浅色」）或别名 table_grid；英文 Table Grid 在中文 Word 里不认。")]
    public string? TableStyle { get; init; }

    [Description("insert_bookmark 用：书签名。以字母或汉字开头，只含字母/数字/下划线/汉字，不能有空格，长度 ≤ 40；同名书签已存在会被拒绝（COM 会静默覆盖，所以工具替你挡住）。")]
    public string? BookmarkName { get; init; }

    [Description("set_header_footer / set_page_setup 用：第几节（1-based），默认 1；set_page_setup 不传就是所有节。节序号按批前状态算，插过分节符要重新 read_document。")]
    public int? Section { get; init; }

    [Description("set_header_footer 用：header（默认，页眉）/ footer（页脚）。")]
    public string? Target { get; init; }

    [Description("set_header_footer 用：primary（默认，普通页）/ first（首页）/ even（偶数页）。选 first / even 时工具会自动打开对应的文档级开关。")]
    public string? Kind { get; init; }

    [Description("set_header_footer 用：是否让本节沿用前一节的页眉/页脚，默认 false（工具自动断开链接再写，避免把前一节一起改掉）。传 true 时不能给 text，且 section 必须 > 1。")]
    public bool? LinkToPrevious { get; init; }

    [Description("set_page_setup 用：页面设置对象 {orientation, paper_size, top_margin, bottom_margin, left_margin, right_margin, different_first_page, odd_even_headers}。页边距单位厘米；orientation 用 portrait/landscape；paper_size 用 a4/a3/letter；后两个是布尔。")]
    public JsonNode? PageSetup { get; init; }

    [Description("insert_section_break 用：next_page（默认，下一页）/ continuous（连续）/ even_page / odd_page。")]
    public string? BreakType { get; init; }

    /// <summary>撤销专用：把 journal 里的改动前值还原回这一段。计算属性，不进 wire / schema。</summary>
    [JsonIgnore]
    public bool IsRestore => Op == "restore_block";
}

/// <summary>
/// <c>word_apply_ops</c>：Word 的写批。整个 Word 侧的技术心脏。
///
/// 规矩与 Excel 的 <c>apply_ops</c> 完全一致（ADR-007 / ADR-008 / ADR-025 / ADR-049）：
/// 规划与真实执行同一条代码路径；<c>dry_run</c> 默认 **false**（规划阶段本来就不动手），
/// 规划不过就整批不执行；覆盖已有正文直接改（靠 undo / Ctrl+Z 兜底），
/// 只有销毁结构且撤不回来的 op 才返回 need_confirm。
///
/// 为什么叫 <c>word_apply_ops</c> 而不叫 <c>apply_ops</c>：工具名在注册表里全局唯一
/// （schema 从 record 反射生成，重名直接抛），而两个宿主的 op 词表不一样——
/// 共用一个名字只会让模型在 Word 里提交 is <c>set_values</c> 这种 Excel op。
/// </summary>
[Tool("word_apply_ops",
    "Word 写批：按顺序改段落正文/样式/字体/段落格式、全文替换、插入或删除段落、新建表格、编辑已有表格（增删行列、合并拆分单元格、单元格格式、表格样式）、目录与书签、页眉页脚、页面设置与分节、批注回复与解决、全文修订的接受/拒绝。提交前会先把整批规划一遍，任一 op 不成立就整批不执行。会改变段落数、表格结构或批注序号的 op 必须是本批最后一条（清单见系统提示词与错误提示）；已有合并/拆分单元格的表不接受按行列坐标的编辑。track_changes=true 时整批以修订形式落下，由用户之后 accept_changes / reject_changes 决定去留。",
    Mutating = true,
    Host = ToolHosts.Word)]
public sealed record WordApplyOpsArgs : IToolArgs, IPreflightArgs
{
    public const int MaxOps = 200;

    /// <summary>
    /// 封闭词表（**顺序稳定**，错误提示的 available 也用它，不许调用方再手写第二份）。
    /// 写在这里而不是窗格：宿主校验只能真机跑，而"op 名字写错"必须开流前就报。
    /// </summary>
    public static readonly string[] KnownOps = OpCatalog.Names(ToolHosts.Word);

    /// <summary>模型可见的 op（撤销专用的 restore_block / delete_comment 不进提示词与指南）。</summary>
    public static string[] VisibleOps => OpCatalog.Visible(ToolHosts.Word).Select(o => o.Name).ToArray();

    private static readonly HashSet<string> Vocabulary = new(KnownOps, StringComparer.Ordinal);

    /// <summary>会改变段落/表格结构的 op。只允许一条、且必须最后。清单与提示词、错误提示同源。</summary>
    public static readonly string[] StructuralOps = OpCatalog.StructuralOps(ToolHosts.Word);

    private static readonly HashSet<string> Structural = new(StructuralOps, StringComparer.Ordinal);

    /// <summary>需要指定目标段落的 op（格式类与改写类）。</summary>
    private static readonly HashSet<string> Targeted = new(StringComparer.Ordinal)
    {
        "set_paragraph_text",
        "add_comment",
        "restore_block",
        "set_style",
        "set_font",
        "set_paragraph_format",
    };

    [Description("操作数组，按顺序执行。只允许写操作；读文档请用 read_document / read_blocks。")]
    public required List<WordOpItem> Ops { get; init; }

    [Description("提交模式：atomic（默认，有失败就整批不执行）/ best_effort（逐条执行，失败的跳过）。")]
    public CommitModes? CommitMode { get; init; }

    [Description("只预演不落盘，默认 false（直接执行——执行前工具自身会把整批规划一遍，失败不会改一半）。只有用户说「先看看会改哪几段」时才传 true。")]
    public bool? DryRun { get; init; }

    [Description("按批次落修订：true 时整批写 op 记为 Word 修订而不是直接生效，由用户之后用 accept_changes / reject_changes 决定去留。开关只在执行期间临时打开，结束后一定恢复文档原值（用户自己开着修订也不会被关掉）。默认 false。")]
    public bool? TrackChanges { get; init; }

    public CommitModes EffectiveCommitMode => CommitMode ?? CommitModes.Atomic;

    public bool EffectiveDryRun => DryRun ?? false;

    public bool EffectiveTrackChanges => TrackChanges ?? false;

    public string? Validate()
    {
        if (Ops.Count == 0) return "ops 不能为空";

        if (Ops.Count > MaxOps)
        {
            return $"一批最多 {MaxOps} 条 op，收到 {Ops.Count}；拆成多次任务更容易定位失败";
        }

        return null;
    }

    public ToolEnvelope? Preflight()
    {
        // 开流前被拦下的每条失败都带 hints（P0-4）：usage / available / did_you_mean
        // 由 Contracts 的 FailureHints 从真源生成，这里不写第二份清单。
        ToolEnvelope Hinted(ToolEnvelope env, WordOpItem op) =>
            FailureHints.Attach(env, ToolHosts.Word, op.Op, FailureHints.Submitted(op));

        // 结构性 op 的两条硬规则在这里一次判完：条数 → 位置。
        // 顺序不能反——先判位置的话，"只能有一条"这句话永远说不出来
        var structuralAt = Ops
            .Select((o, i) => (op: o, i))
            .Where(x => Structural.Contains(x.op.Op))
            .ToArray();

        if (structuralAt.Length > 1)
        {
            return Hinted(ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                "一批里只能有一条结构性 op（" + string.Join(" / ", StructuralOps) + "),"
                + $"收到 {structuralAt.Length} 条",
                "拆成多次提交，每次只做一件结构性改动"), structuralAt[0].op);
        }

        if (structuralAt.Length == 1 && structuralAt[0].i != Ops.Count - 1)
        {
            return Hinted(ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"第 {structuralAt[0].i + 1} 条 op（{structuralAt[0].op.Op}）是结构性 op，必须放在本批最后一条",
                "索引全部按批前状态解析，插/删段或插回复会让后面的 op 错位。分两次提交：先改文本格式，再单独做结构性改动"),
                structuralAt[0].op);
        }

        // track_changes 是让本批改动落成修订；同批又 accept/reject 等于刚落下就定去留，
        // 而且 accept/reject 是结构性 op，混在一起只会得到"改了但没改"的假成功。
        if (EffectiveTrackChanges
            && Ops.Any(o => o.Op is "accept_changes" or "reject_changes"))
        {
            var bad = Ops.First(o => o.Op is "accept_changes" or "reject_changes");
            return Hinted(ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                "track_changes=true 的批次里不能同时提交 accept_changes / reject_changes",
                "分两次：先 track_changes=true 落修订，再单独提交 accept_changes 或 reject_changes"), bad);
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
                    $"可用 op：{string.Join(" / ", Vocabulary)}。读文档请用 read_document / read_blocks，不要放进批里"), op);
            }

            var bad = CheckFields(op, at);
            if (bad is not null) return Hinted(bad, op);
        }

        return null;
    }

    private static ToolEnvelope? CheckFields(WordOpItem op, string at)
    {
        // 成对性先判：只给 from 时若先进"没给目标段落"那个分支，模型会以为该补 paragraphs，
        // 而它真正缺的是 to
        if ((op.From is not null) != (op.To is not null))
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的 from/to 必须成对给", "如 from=3, to=7");
        }

        if (Targeted.Contains(op.Op) && !op.IsRestore)
        {
            var given = op.Paragraphs?.Count > 0 || op.Paragraph is not null
                || (op.From is not null && op.To is not null);

            if (!given)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    $"{at} 没给目标段落",
                    "给 paragraphs: [3,4] 或 from + to；先用 read_document 拿准索引（1-based）");
            }
        }

        if (op.Paragraphs is { Count: > 0 } && (op.From is not null || op.To is not null))
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"{at} 的 paragraphs 与 from/to 只能二选一",
                null);
        }

        if (op.From is not null && (op.From < 1 || op.To < 1 || op.To < op.From))
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"{at} 的区间非法：from={op.From} to={op.To}",
                "段落索引 1-based，且 to >= from");
        }

        if (op.Paragraph is < 1 || op.Paragraphs?.Any(p => p < 1) == true)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 的段落索引必须 ≥ 1（1-based）", null);
        }

        switch (op.Op)
        {
            case "set_paragraph_text":
            case "restore_block":
                if (op.Paragraph is null && op.Paragraphs is not { Count: 1 })
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 一次只处理一段",
                        "用 paragraph: 3 指定那段；多段就拆成多条 op");
                }

                if (op.Text is null)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 text", "清空这段正文就传空串 \"\"");
                }

                return null;

            case "replace_text":
                if (string.IsNullOrEmpty(op.Find))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 find",
                        "find 不能是空串，否则会匹配整篇的每一段");
                }

                if (op.Replace is null)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 replace",
                        "要删掉匹配内容就给空串 \"\"，不要省略字段");
                }

                return null;

            case "set_style":
                if (string.IsNullOrWhiteSpace(op.StyleBuiltIn) && string.IsNullOrWhiteSpace(op.Style))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 style_built_in",
                        "英文内置名，如 Heading1 / Heading2 / Title / Normal");
                }

                return null;

            case "set_font":
                return CheckObject(op.Font, at, "font",
                    "font", ["bold", "italic", "underline", "size", "name", "color"]);

            case "set_paragraph_format":
                return CheckObject(op.Format, at, "format",
                    "format", ["alignment", "space_before", "space_after", "line_spacing", "left_indent", "first_line_indent"]);

            case "insert_paragraph":
                if (op.At is null or < 1)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 at 必须 ≥ 1（1-based）",
                        "插到第 3 段之前就 at=3；插到末尾就填「总段数+1」");
                }

                if (op.Text is null)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 text", null);
                }

                if (op.Position is not null && op.Position is not ("before" or "after"))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 position 非法：{op.Position}",
                        "只能是 before（默认）/ after");
                }

                return null;

            case "delete_paragraphs":
                if (op.From is null || op.To is null)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 需要 from + to",
                        "如 from=5, to=7 删第 5~7 段；先用 read_document 确认要删什么");
                }

                return null;

            case "add_comment":
                if (string.IsNullOrWhiteSpace(op.Text))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 text",
                        "批注内容不能为空——空批注在文档里只留一个找不到话的标记");
                }

                return null;

            case "reply_comment":
                if (op.CommentIndex is null or < 1)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 comment_index 必须 ≥ 1（1-based）",
                        "先用 list_comments 拿 index；回复会插进顶层集合，所以这条必须放本批最后");
                }

                if (string.IsNullOrWhiteSpace(op.Text))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 text",
                        "回复内容不能为空");
                }

                return null;

            case "resolve_comment":
                if (op.CommentIndex is null or < 1)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 comment_index 必须 ≥ 1（1-based）",
                        "先用 list_comments 拿 index；Done 是线程级，改一条整条线程一起翻");
                }

                return null;

            case "accept_changes":
            case "reject_changes":
                return null;

            case "delete_comment":
                if (op.CommentIndex is null or < 1)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 comment_index",
                        "这个 op 只给撤销用：序号来自 add_comment 的 undo_records[].before.comment_index");
                }

                return null;

            case "insert_toc":
                if (op.At is not null and < 1)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 at 必须 ≥ 1（1-based）",
                        "插到文档最开头就不要传 at；插到第 3 段之前就 at=3");
                }

                if (op.UpperHeadingLevel is < 1 or > 9 || op.LowerHeadingLevel is < 1 or > 9)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的标题级别必须是 1..9",
                        "通常 upper_heading_level=1, lower_heading_level=3");
                }

                if (op.UpperHeadingLevel is not null && op.LowerHeadingLevel is not null
                    && op.UpperHeadingLevel > op.LowerHeadingLevel)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 upper_heading_level 大于 lower_heading_level",
                        "upper 是上级（数字小），lower 是下级（数字大）");
                }

                return null;

            case "update_fields":
                // 零参数：刷新全文域与所有目录。标题改动后 TOC 不会自己更新，
                // 而 doc.Fields.Update() 也不刷 TOC，必须逐个 TablesOfContents[i].Update()。
                return null;

            case "insert_bookmark":
                // net472 的 IsNullOrWhiteSpace 没有 NotNullWhen 注解，显式判空才能过 -warnaserror
                if (op.BookmarkName is null || op.BookmarkName.Trim().Length == 0)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 缺 bookmark_name",
                        "书签名字要自己起一个，如 chapter_1；中文名也可以");
                }

                if (!ValidBookmarkName(op.BookmarkName))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 bookmark_name 非法：{op.BookmarkName}",
                        "以字母或汉字开头，只含字母/数字/下划线/汉字，不能有空格，长度 1..40");
                }

                if (op.Paragraph is null or < 1)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 需要 paragraph（1-based）",
                        "先用 read_document 拿准段落索引；书签会覆盖整段的范围");
                }

                return null;

            // 页眉/页面设置/分节的开流前校验只写一份：值域在这里判，节数与内容覆盖由
            // WordOps 的规划阶段拿 COM 真值判（那里才知道文档到底有几节、页眉有没有字）。
            case "set_header_footer":
            case "set_page_setup":
            case "insert_section_break":
                return CheckPageOp(op, at);

            case "insert_table":
                if (op.Rows is null or < 1 || op.Columns is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 需要 rows + columns（都 ≥ 1）", null);
                }

                if (op.Rows > 100)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        $"{at} 的 rows 上限 100，收到 {op.Rows}",
                        "更长内容请考虑用表格承载是否合适");
                }

                if (op.Values is { Count: > 0 })
                {
                    var wrong = op.Values.Count != op.Rows
                        || op.Values.Any(r => r.Count != op.Columns);
                    if (wrong)
                    {
                        return ToolEnvelope.Failure(
                            ErrorCodes.InvalidArgs,
                            $"{at} 的 values 形状不是 {op.Rows}×{op.Columns}",
                            "每行都要有 columns 个元素，空的用空串");
                    }
                }

                return null;

            // 表格 op 的坐标校验只写一份：delete_table_column 与 ADR-039 新增的 7 个 op 共用。
            // 拆开写迟早漏一处，而漏的是"越界坐标会写坏已有表格"这种不可逆错误。
            case "delete_table_column":
            case "insert_table_row":
            case "delete_table_row":
            case "insert_table_column":
            case "merge_table_cells":
            case "split_table_cell":
            case "set_table_cell_format":
            case "set_table_style":
                return CheckTableOp(op, at);

            default:
                return null;
        }
    }

    /// <summary>
    /// 表格 op 的开流前校验。**八个表格 op 共用这一份判据**：表序号、行列起点、矩形终点、
    /// 拆分数、格式对象。拆开写迟早漏一处，而漏的是「越界坐标写坏已有表格」这种不可逆错误。
    /// 表是否存在、坐标是否越界、表里有没有合并格，在 <c>WordOps</c> 的规划阶段用 COM 真值判。
    /// </summary>
    private static ToolEnvelope? CheckTableOp(WordOpItem op, string at)
    {
        if (op.Table is null or < 1)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 table 必须 ≥ 1（1-based）",
                "read_document 的 tables 顺序就是表序号；第 1 张表填 1");
        }

        if (op.Count is < 1 or > 100)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 count 必须是 1..100，收到 {op.Count}",
                "省略就是 1；一次删到 8 列用 count = 当前列数 - 8");
        }

        switch (op.Op)
        {
            case "delete_table_column":
            case "insert_table_column":
                if (op.Column is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 column 必须 ≥ 1（1-based）",
                        "删/插最右边一列就填表格的 Columns.Count；插到末尾填「列数+1」");
                }

                return null;

            case "insert_table_row":
            case "delete_table_row":
                if (op.Row is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 row 必须 ≥ 1（1-based）",
                        "插到表格末尾填「行数+1」；删最后一行就填 Rows.Count");
                }

                return null;

            case "merge_table_cells":
            case "set_table_cell_format":
                if (op.Row is null or < 1 || op.Column is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 需要 row + column（都 ≥ 1，1-based）",
                        "先用 read_document 确认表格行列数；矩形从 row,column 起算");
                }

                if ((op.ToRow is null) != (op.ToColumn is null))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 to_row/to_column 必须成对给",
                        "只改一个格子就两个都不传；给矩形就 to_row 和 to_column 都给");
                }

                if (op.ToRow is not null && (op.ToRow < op.Row || op.ToColumn < op.Column))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的矩形终点小于起点：{op.Row},{op.Column} → {op.ToRow},{op.ToColumn}",
                        "to_row ≥ row 且 to_column ≥ column（右下角坐标）");
                }

                if (op.Op == "merge_table_cells")
                {
                    if (op.ToRow is null)
                    {
                        return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                            $"{at} 需要 to_row + to_column",
                            "如合并第 1 行前两格：row=1,column=1,to_row=1,to_column=2");
                    }

                    if (op.ToRow == op.Row && op.ToColumn == op.Column)
                    {
                        return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                            $"{at} 的矩形只有一个格子，没有可合并的内容",
                            "至少让 to_row > row 或 to_column > column");
                    }

                    return null;
                }

                return CheckObject(op.CellFormat, at, "cell_format", "cell_format",
                    ["shading", "vertical_alignment", "bold", "italic", "font_size", "font_color", "alignment"]);

            case "split_table_cell":
                if (op.Row is null or < 1 || op.Column is null or < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 需要 row + column（都 ≥ 1，1-based）",
                        "要拆哪个格子就给它的行列号");
                }

                if (op.Rows is null or < 1 or > 10 || op.Columns is null or < 1 or > 10)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 需要 rows + columns（各 1..10），收到 {op.Rows}×{op.Columns}",
                        "如把一个格子拆成两行一列：rows=2, columns=1");
                }

                if (op.Rows == 1 && op.Columns == 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 1×1 等于没拆",
                        "至少让 rows 或 columns 大于 1");
                }

                return null;

            case "set_table_style":
                // net472 的 IsNullOrWhiteSpace 没有 NotNullWhen 注解，显式判空才能过 -warnaserror
                if (op.TableStyle is null || op.TableStyle.Trim().Length == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 缺 table_style",
                        "用本机本地化样式名（如「网格型」）或别名 table_grid");
                }

                return null;

            default:
                return null;
        }
    }

    private static readonly string[] PageSetupKeys = new[]
    {
        "orientation", "paper_size", "top_margin", "bottom_margin",
        "left_margin", "right_margin", "different_first_page", "odd_even_headers",
    };

    /// <summary>
    /// 页眉 / 页面设置 / 分节的开流前校验。**三个 op 共用一份值域判据**：
    /// 键集合、枚举取值、页边距范围（厘米）、分节符类型。节数与页眉是否已有内容
    /// 由 <c>WordOps</c> 的规划阶段拿 COM 真值判，这里不猜。
    /// </summary>
    private static ToolEnvelope? CheckPageOp(WordOpItem op, string at)
    {
        if (op.Section is < 1)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"{at} 的 section 必须 ≥ 1（1-based）",
                "不传就是第 1 节；set_page_setup 想一次改所有节也用不传");
        }

        switch (op.Op)
        {
            case "set_header_footer":
                if (op.Target is not null && !IsOneOfValue(op.Target, "header", "footer"))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 target 非法：{op.Target}", "只能是 header（默认）/ footer");
                }

                if (op.Kind is not null && !IsOneOfValue(op.Kind, "primary", "first", "even"))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 kind 非法：{op.Kind}", "只能是 primary（默认）/ first / even");
                }

                // 沿用前一节时若还带 text，COM 会把前一节的页眉一起改掉——这是会写坏文档的坑
                if (op.LinkToPrevious == true)
                {
                    if (!string.IsNullOrEmpty(op.Text))
                    {
                        return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                            $"{at}：link_to_previous=true 时不能给 text",
                            "想沿用前一节就只传 link_to_previous，别带文字；要写自己的抬头就省略这个字段");
                    }

                    return null;
                }

                if (op.Text is null)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 缺 text", "页眉文字可以含 {PAGE} / {NUMPAGES} 占位；清空就传空串 \"\"");
                }

                if (op.Text.IndexOf('\r') >= 0 || op.Text.IndexOf('\n') >= 0 || op.Text.IndexOf('\v') >= 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at}：text 里不能带换行（页眉单行）", "要换行请在 Word 里手动排");
                }

                return null;

            case "set_page_setup":
                if (op.PageSetup is not JsonObject spec || spec.Count == 0)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 缺 page_setup",
                        "形如 {\"left_margin\": 3, \"orientation\": \"landscape\"}；页边距单位是厘米");
                }

                foreach (var pair in spec)
                {
                    if (!PageSetupKeys.Contains(pair.Key))
                    {
                        return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                            $"{at} 的 page_setup 里有不认识的字段：{pair.Key}",
                            "只支持 " + string.Join(" / ", PageSetupKeys));
                    }

                    switch (pair.Key)
                    {
                        case "orientation":
                            if (!IsOneOfNode(pair.Value, "portrait", "landscape"))
                            {
                                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                                    $"{at} 的 orientation 只能是 portrait / landscape", null);
                            }

                            break;

                        case "paper_size":
                            if (!IsOneOfNode(pair.Value, "a4", "a3", "letter"))
                            {
                                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                                    $"{at} 的 paper_size 只能是 a4 / a3 / letter", null);
                            }

                            break;

                        case "top_margin":
                        case "bottom_margin":
                        case "left_margin":
                        case "right_margin":
                            if (pair.Value is not JsonValue number
                                || !number.TryGetValue<double>(out var cm)
                                || cm < 0 || cm > 30)
                            {
                                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                                    $"{at} 的 {pair.Key} 要是 0..30 的数字（厘米）",
                                    "A4 纸宽 21cm、高 29.7cm；左右页边距各 3 就传 3");
                            }

                            break;

                        default:
                            if (pair.Value is not JsonValue flag || !flag.TryGetValue<bool>(out _))
                            {
                                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                                    $"{at} 的 {pair.Key} 要是布尔值", null);
                            }

                            break;
                    }
                }

                return null;

            case "insert_section_break":
                if (op.At is < 1)
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 at 必须 ≥ 1（1-based）", "不传就插到文末；插到第 3 段之前就 at=3");
                }

                if (op.BreakType is not null
                    && !IsOneOfValue(op.BreakType, "next_page", "continuous", "even_page", "odd_page"))
                {
                    return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                        $"{at} 的 break_type 非法：{op.BreakType}",
                        "只能是 next_page（默认）/ continuous / even_page / odd_page");
                }

                return null;

            default:
                return null;
        }
    }

    private static bool IsOneOfNode(JsonNode? node, params string[] values)
    {
        if (node is not JsonValue value || !value.TryGetValue<string>(out var text) || text is null) return false;
        return IsOneOfValue(text, values);
    }

    private static bool IsOneOfValue(string text, params string[] values)
    {
        var normalized = text.Trim().ToLowerInvariant();
        foreach (var candidate in values)
        {
            if (normalized == candidate) return true;
        }

        return false;
    }

    /// <summary>
    /// Word 书签命名规则（真机验过：`1bad` / `a b` 会被 COM 以「错误的书签名称」拒绝，
    /// 中文名合法；同名 Add 会静默覆盖旧书签而不新增，所以规划阶段还要查重）。
    /// </summary>
    private static bool ValidBookmarkName(string name)
    {
        if (name.Length is < 1 or > 40) return false;
        if (!char.IsLetter(name[0])) return false;
        return name.All(c => char.IsLetterOrDigit(c) || c == '_');
    }

    private static ToolEnvelope? CheckObject(JsonNode? node, string at, string name, string jsonName, string[] allowed)
    {
        if (node is not JsonObject obj || obj.Count == 0)
        {
            var example = $"形如 {{\"{allowed[0]}\": ...}}";
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{at} 缺 {jsonName}", example);
        }

        var unknown = obj.Select(kv => kv.Key).Where(k => !allowed.Contains(k)).ToArray();
        if (unknown.Length > 0)
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"{at} 的 {jsonName} 里有不认识的字段：{string.Join(", ", unknown)}",
                $"只支持 {string.Join(" / ", allowed)}");
        }

        return null;
    }

    public JsonObject ToWire() => new()
    {
        // ops 按契约原样下发：手工映射一次就是一份会漂的字段表
        ["ops"] = JsonSerializer.SerializeToNode(Ops, JsonConfig.Options),
        ["commit_mode"] = EffectiveCommitMode == CommitModes.Atomic ? "atomic" : "best_effort",
        ["dry_run"] = EffectiveDryRun,
        // ADR-041：批次参数必须真下发。漏了它，模型/Cli 传了 track_changes
        // 宿主也收不到，工具会静默按"直接生效"写，和提示词说好的修订形式相反。
        ["track_changes"] = EffectiveTrackChanges,
    };
}
