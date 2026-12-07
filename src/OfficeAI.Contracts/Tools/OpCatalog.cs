namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 一个 op 的目录信息。**op 名字只在这里写一次**：
/// <see cref="ApplyOpsArgs"/> / <see cref="WordApplyOpsArgs"/> 的封闭词表、
/// 宿主实现集合、以及按需指南里的 op 表全部从 <see cref="OpCatalog"/> 生成。
///
/// 之前同一份 53 个名字手写了四处（契约词表、ExcelOps.Implemented、OpItem.Op 的
/// Description、8 份指南 md），加一个 op 漏改一处就会「模型看得到、工具不认」。
/// </summary>
/// <param name="Name">op 名，snake_case。</param>
/// <param name="Guide">归属的按需指南名（必须在 <see cref="OpCatalog.Guides"/> 里）。</param>
/// <param name="Note">给模型看的一句话：这个 op 干什么。op 表与失败建议共用。</param>
/// <param name="Internal">撤销专用 op，不出现在模型可见的目录里。</param>
/// <param name="Fixes">这个 op 能修掉的 check 规则名。**规则与修复 op 在同一份定义里**（ADR-035），
/// <see cref="CheckSuggest"/> 会拿它校验每条 suggest，不允许规则指向一个没登记的 op。</param>
/// <param name="Structural">会改变段落/表格结构、让后续索引失效的 op。必须本批最后一条。
/// 之前这个集合在契约、Preflight 错误提示、两份提示词里各写一遍，漏一个就出事故。</param>
public sealed record OpSpec(
    string Name, string Guide, string Note, bool Internal = false,
    string[]? Fixes = null, bool Structural = false);

/// <summary>
/// 一份按需指南的目录信息。
/// <paramref name="Fields"/> 用 <c>nameof(OpItem.Xxx)</c> / <c>nameof(WordOpItem.Xxx)</c> 填，
/// **不许写字面量字段名**：契约改了属性名，这里编译期就跟着变，指南正文与
/// function schema 才能同时变（ADR-034 的判据）。
/// </summary>
public sealed record GuideSpec(
    string Name,
    string Host,
    string Summary,
    Type OpRecord,
    string[] Fields);

/// <summary>
/// op 与指南的**唯一定义处**。<c>guide --json</c> 从 validator 生成：
/// schema 从 record 反射，指南正文从这里渲染，两边不可能各写一遍。
/// </summary>
public static class OpCatalog
{
    /// <summary>Excel 侧 53 个 op，按指南分组。顺序就是指南里 op 表的展示顺序。</summary>
    public static readonly IReadOnlyList<OpSpec> Excel = new List<OpSpec>
    {
        // writing
        new("set_values", "writing", "给一块矩形区域逐格写值，values 形状必须与 address 一致"),
        new("set_formulas", "writing", "给一块矩形区域写公式，每格以 = 开头"),
        new("set_cell", "writing", "只写一个格子，value 以 = 开头自动按公式写"),
        new("fill_range", "writing", "把 source 的规律铺满 target 整列/整行，相对引用自动位移"),
        new("copy_range", "writing", "复制一块区域，值和公式都带过去"),
        new("move_range", "writing", "剪切粘贴一块区域，源会清空"),
        new("convert_to_values", "writing", "把公式冻结成当前值；用户明确不要公式时才用"),
        new("clear", "writing", "清内容 / 格式 / 两者，what 三选一"),
        new("find_replace", "writing", "区域内查找替换，complete_match 控制是否整格相等"),
        // formatting
        new("set_number_format", "formatting", "设数字格式串，如 #,##0.00"),
        new("format_range", "formatting", "设字体/填充/对齐/边框，format 是对象"),
        // layout
        new("set_row_height", "layout", "设行高（磅）"),
        new("set_rows_hidden", "layout", "隐藏或显示行"),
        new("set_cols_hidden", "layout", "隐藏或显示列"),
        new("set_col_width", "layout", "设列宽，columns 是 1-based 列号数组")
        {
            Fixes = ["col_too_narrow_probable"],
        },
        new("freeze_panes", "layout", "冻结前 rows 行、前 cols 列"),
        new("merge", "layout", "合并区域，across=true 时按行各自合并"),
        new("unmerge", "layout", "取消合并"),
        new("set_page_setup", "layout", "打印设置：方向、纸型、缩放、打印区域、页边距"),
        // structure
        new("insert_rows", "structure", "从第 at 行开始插 count 行"),
        new("delete_rows", "structure", "从第 at 行开始删 count 行"),
        new("insert_cols", "structure", "从第 at 列开始插 count 列"),
        new("delete_cols", "structure", "从第 at 列开始删 count 列"),
        new("create_sheet", "structure", "新建工作表；可排在同批最前，后面直接写新表名"),
        new("rename_sheet", "structure", "改工作表名"),
        new("delete_sheet", "structure", "删除工作表"),
        new("move_sheet", "structure", "调整工作表顺序"),
        new("copy_sheet", "structure", "复制一张工作表"),
        new("set_sheet_hidden", "structure", "隐藏或显示工作表"),
        new("protect_sheet", "structure", "保护工作表，密码可省略"),
        // table
        new("create_table", "table", "把区域转成 Excel 表格对象"),
        new("add_table_row", "table", "给表格对象加一行"),
        new("delete_table_row", "table", "删表格对象的一行"),
        new("delete_table", "table", "删掉表格对象（保留单元格内容）"),
        new("sort", "table", "按 keys 排序，has_header 控制首行是否参与"),
        new("remove_duplicates", "table", "按列去重"),
        new("filter", "table", "给区域开筛选并设条件"),
        new("set_filter_criteria", "table", "改已有筛选的条件"),
        new("clear_filter", "table", "清掉筛选条件"),
        // chart
        new("create_chart", "chart", "基于区域建图表"),
        new("edit_chart", "chart", "改图表标题/类型/图例"),
        new("delete_visual", "chart", "删图表或形状"),
        new("add_sparkline", "chart", "加迷你图"),
        new("add_shape", "chart", "加形状"),
        // data
        new("conditional_format", "data", "加条件格式规则"),
        new("clear_conditional_formats", "data", "清掉区域的条件格式"),
        new("set_data_validation", "data", "设数据验证（下拉框用 kind:list）"),
        new("set_hyperlink", "data", "设超链接"),
        new("set_note", "data", "设单元格批注；空串表示删掉"),
        new("add_defined_name", "data", "定义名称"),
        new("delete_defined_name", "data", "删定义名称"),
        // pivot
        new("create_pivot", "pivot", "从源区域建透视表，字段一律用列名"),
        new("refresh_pivot", "pivot", "刷新透视表"),
    };

    /// <summary>Word 侧 29 个 op；最后两个是撤销专用，模型不可见。</summary>
    public static readonly IReadOnlyList<OpSpec> Word = new List<OpSpec>
    {
        new("set_paragraph_text", "word_writing", "整段替换正文；覆盖原有内容直接改（不确认，靠撤销兜底）"),
        new("replace_text", "word_writing", "逐段查找替换，不跨段；零命中不算失败"),
        new("insert_paragraph", "word_writing", "在 at 段前后插一段；结构性，须本批最后一条", Structural: true),
        new("delete_paragraphs", "word_writing", "删 from..to 段；结构性，须本批最后一条")
        {
            Fixes = ["empty_paragraph_streak"],
            Structural = true,
        },
        new("set_style", "word_formatting", "改段落样式，优先用英文内置名 style_built_in")
        {
            Fixes = ["heading_number_level_mismatch"],
        },
        new("set_font", "word_formatting", "改字体，font 是对象"),
        new("set_paragraph_format", "word_formatting", "改段落格式，format 是对象"),
        new("insert_table", "word_structure", "在文末插 rows×columns 表；结构性，须本批最后一条", Structural: true),
        new("delete_table_column", "word_structure", "删已有表的连续几列；有内容的列也直接删（不确认，靠撤销兜底）；结构性，须本批最后一条")
        {
            Fixes = ["table_too_wide", "table_col_blank", "table_sparse"],
            Structural = true,
        },
        new("insert_table_row", "word_structure", "在已有表第 row 行之前插 count 行，row=行数+1 插末尾；结构性，须本批最后一条", Structural: true),
        new("delete_table_row", "word_structure", "删已有表第 row 行起的 count 行；有内容的行也直接删（不确认，靠撤销兜底）；结构性，须本批最后一条", Structural: true),
        new("insert_table_column", "word_structure", "在已有表第 column 列之前插 count 列，column=列数+1 插末尾；结构性，须本批最后一条", Structural: true),
        new("merge_table_cells", "word_structure", "把已有表 row..to_row × column..to_column 矩形合成一格；表里有合并格会被拒；结构性，须本批最后一条", Structural: true),
        new("split_table_cell", "word_structure", "把已有表的一个格子拆成 rows×columns；表里有合并格会被拒；结构性，须本批最后一条", Structural: true),
        new("set_table_cell_format", "word_structure", "给已有表一个矩形区域的格子设底色/垂直对齐/字体/段落对齐，cell_format 是对象"),
        new("set_table_style", "word_structure", "给已有表套 Word 表格样式，table_style 用本地样式名或别名 table_grid"),
        new("insert_toc", "word_structure", "插目录域，Add 当场生成标题条目；结构性，须本批最后一条", Structural: true),
        new("update_fields", "word_structure", "刷新全文域与目录条目：标题改动/新增后用；结构性，须本批最后一条", Structural: true)
        {
            Fixes = ["toc_stale"],
        },
        new("insert_bookmark", "word_structure", "在指定段落插书签；同名书签已存在会拒绝"),
        new("set_header_footer", "word_page", "给某节的页眉/页脚写文字，{PAGE}/{NUMPAGES} 落成真域；覆盖已有内容直接改"),
        new("set_page_setup", "word_page", "给某节设页边距（厘米）/方向/纸型/首页奇偶页眉开关；不传 section 就是所有节"),
        new("insert_section_break", "word_page", "在 at 段之前或文末插分节符；节数与段落数都 +1；结构性，须本批最后一条", Structural: true),
        new("add_comment", "word_review", "给整段挂批注，返回 comment_index（1-based，批前状态）"),
        new("reply_comment", "word_review", "给已有批注回复；回复进顶层 Comments 集合让后续序号 +1；结构性，须本批最后一条", Structural: true),
        new("resolve_comment", "word_review", "把批注线程设为已解决/重新打开；Done 是线程级，改一条整条线程翻"),
        new("accept_changes", "word_review", "接受全文修订（Revisions.AcceptAll）；结构性，须本批最后一条", Structural: true),
        new("reject_changes", "word_review", "拒绝全文修订（Revisions.RejectAll）；结构性，须本批最后一条", Structural: true),
        new("restore_block", "word_review", "一次恢复正文+样式+字体+段落格式", Internal: true),
        new("delete_comment", "word_review", "按 comment_index 精确删批注（含回复用 DeleteRecursively）", Internal: true),
    };

    /// <summary>
    /// 13 份指南的目录。**目录只在这里写一次**：系统提示词、load_guide 的 description、
    /// 错误提示里的可用清单都从它生成。
    /// </summary>
    public static readonly IReadOnlyList<GuideSpec> Guides = new List<GuideSpec>
    {
        new("writing", ToolHosts.Excel, "写内容与公式：批量写值、整列往下铺、整块搬运、覆盖判定",
            typeof(OpItem),
            [nameof(OpItem.Address), nameof(OpItem.Sheet), nameof(OpItem.Values),
             nameof(OpItem.Formulas), nameof(OpItem.Value), nameof(OpItem.Source),
             nameof(OpItem.Target), nameof(OpItem.SourceSheet), nameof(OpItem.What),
             nameof(OpItem.Find), nameof(OpItem.Replace), nameof(OpItem.MatchCase),
             nameof(OpItem.CompleteMatch), nameof(OpItem.ExpectedValue),
             nameof(OpItem.ExpectedFormula)]),

        new("formatting", ToolHosts.Excel, "数字格式、字体、颜色、边框",
            typeof(OpItem),
            [nameof(OpItem.Address), nameof(OpItem.Sheet), nameof(OpItem.Format)]),

        new("layout", ToolHosts.Excel, "行高列宽、隐藏行列、冻结、合并、打印设置",
            typeof(OpItem),
            [nameof(OpItem.Address), nameof(OpItem.Sheet), nameof(OpItem.At),
             nameof(OpItem.Count), nameof(OpItem.Columns), nameof(OpItem.Width),
             nameof(OpItem.Rows), nameof(OpItem.Cols), nameof(OpItem.Height),
             nameof(OpItem.Hidden), nameof(OpItem.Across), nameof(OpItem.PageSetup)]),

        new("structure", ToolHosts.Excel, "增删行列、增删/改名/移动/隐藏/保护工作表",
            typeof(OpItem),
            [nameof(OpItem.Sheet), nameof(OpItem.At), nameof(OpItem.Count),
             nameof(OpItem.Name), nameof(OpItem.Position), nameof(OpItem.Hidden),
             nameof(OpItem.Password)]),

        new("table", ToolHosts.Excel, "表格对象、排序、去重、筛选",
            typeof(OpItem),
            [nameof(OpItem.Address), nameof(OpItem.Sheet), nameof(OpItem.Table),
             nameof(OpItem.Style), nameof(OpItem.Keys), nameof(OpItem.HasHeader),
             nameof(OpItem.Filter)]),

        new("chart", ToolHosts.Excel, "图表、迷你图、形状",
            typeof(OpItem),
            [nameof(OpItem.Address), nameof(OpItem.Sheet), nameof(OpItem.ChartType),
             nameof(OpItem.SeriesBy), nameof(OpItem.Chart)]),

        new("data", ToolHosts.Excel, "条件格式、数据验证、批注、超链接、定义名称",
            typeof(OpItem),
            [nameof(OpItem.Address), nameof(OpItem.Sheet), nameof(OpItem.Rule),
             nameof(OpItem.Validation), nameof(OpItem.Text), nameof(OpItem.Url),
             nameof(OpItem.RefersTo)]),

        new("pivot", ToolHosts.Excel, "透视表：建表、刷新、字段放哪",
            typeof(OpItem),
            [nameof(OpItem.Source), nameof(OpItem.Sheet), nameof(OpItem.PivotRows),
             nameof(OpItem.PivotColumns), nameof(OpItem.ValueFields),
             nameof(OpItem.Filters)]),

        new("word_writing", ToolHosts.Word, "改正文：整段改写、查找替换、插段删段、结构性 op 的次序",
            typeof(WordOpItem),
            [nameof(WordOpItem.Paragraph), nameof(WordOpItem.Paragraphs),
             nameof(WordOpItem.From), nameof(WordOpItem.To), nameof(WordOpItem.Text),
             nameof(WordOpItem.Find), nameof(WordOpItem.Replace),
             nameof(WordOpItem.MatchCase), nameof(WordOpItem.At),
             nameof(WordOpItem.Position)]),

        new("word_formatting", ToolHosts.Word, "样式、字体、段落格式：目标段落怎么给、两个对象里有哪些键",
            typeof(WordOpItem),
            [nameof(WordOpItem.Paragraph), nameof(WordOpItem.Paragraphs),
             nameof(WordOpItem.From), nameof(WordOpItem.To),
             nameof(WordOpItem.StyleBuiltIn), nameof(WordOpItem.Style),
             nameof(WordOpItem.Font), nameof(WordOpItem.Format)]),

        new("word_structure", ToolHosts.Word, "表格（新建、编辑已有表）、目录与刷新、书签：字段形状与结构性 op 的边界",
            typeof(WordOpItem),
            [nameof(WordOpItem.At), nameof(WordOpItem.Rows),
             nameof(WordOpItem.Columns), nameof(WordOpItem.Values),
             nameof(WordOpItem.Table), nameof(WordOpItem.Row), nameof(WordOpItem.Column),
             nameof(WordOpItem.ToRow), nameof(WordOpItem.ToColumn), nameof(WordOpItem.Count),
             nameof(WordOpItem.CellFormat), nameof(WordOpItem.TableStyle),
             nameof(WordOpItem.UpperHeadingLevel), nameof(WordOpItem.LowerHeadingLevel),
             nameof(WordOpItem.IncludePageNumbers),
             nameof(WordOpItem.RightAlignPageNumbers),
             nameof(WordOpItem.UseBuiltInHeadingStyles),
             nameof(WordOpItem.BookmarkName), nameof(WordOpItem.Paragraph),
             nameof(WordOpItem.Text), nameof(WordOpItem.Position)]),

        new("word_page", ToolHosts.Word, "页眉页脚、页面设置、分节：{PAGE} 域、按节的页边距与结构改动边界",
            typeof(WordOpItem),
            [nameof(WordOpItem.Section), nameof(WordOpItem.Target), nameof(WordOpItem.Kind),
             nameof(WordOpItem.LinkToPrevious), nameof(WordOpItem.Text),
             nameof(WordOpItem.PageSetup), nameof(WordOpItem.BreakType),
             nameof(WordOpItem.At)]),

        new("word_review", ToolHosts.Word, "批注回复与解决、修订的按批落盘与接受/拒绝、体检 11 条规则、撤销边界",
            typeof(WordOpItem),
            [nameof(WordOpItem.Paragraph), nameof(WordOpItem.Paragraphs),
             nameof(WordOpItem.From), nameof(WordOpItem.To),
             nameof(WordOpItem.Text), nameof(WordOpItem.CommentIndex),
             nameof(WordOpItem.Done)]),
    };

    public static IReadOnlyList<OpSpec> OpsFor(string host) =>
        string.Equals(host, ToolHosts.Word, StringComparison.OrdinalIgnoreCase) ? Word : Excel;

    /// <summary>
    /// 某条 check 规则由哪个 op 修。**规则→修复能力只在这里定义一次**：
    /// <see cref="CheckSuggest"/> 造 suggest 时按它反查，测试也按它核对，
    /// 不会出现"体检报了问题、suggest 指向的工具不认"。返回 null = 这条规则没有自动修复。
    /// </summary>
    public static string? FixFor(string host, string rule) =>
        OpsFor(host).FirstOrDefault(o => o.Fixes?.Contains(rule, StringComparer.Ordinal) == true)?.Name;

    /// <summary>登记过自动修复的规则名，供测试与文档核对。</summary>
    public static string[] FixableRules(string host) =>
        OpsFor(host).Where(o => o.Fixes is { Length: > 0 }).SelectMany(o => o.Fixes!).ToArray();

    /// <summary>结构性 op 清单（顺序稳定）。Preflight 与提示词都从这里出。</summary>
    public static string[] StructuralOps(string host) =>
        OpsFor(host).Where(o => o.Structural).Select(o => o.Name).ToArray();

    public static IReadOnlyList<GuideSpec> GuidesFor(string host) =>
        Guides.Where(g => string.Equals(g.Host, host, StringComparison.OrdinalIgnoreCase)).ToList();

    /// <summary>封闭词表：校验、错误提示的 available、指南 op 表共用。</summary>
    public static string[] Names(string host) => OpsFor(host).Select(o => o.Name).ToArray();

    /// <summary>模型可见的 op（撤销专用的内部 op 不进提示词与指南）。</summary>
    public static IReadOnlyList<OpSpec> Visible(string host) =>
        OpsFor(host).Where(o => !o.Internal).ToList();

    public static IReadOnlyList<OpSpec> ForGuide(string host, string guide) =>
        Visible(host).Where(o => string.Equals(o.Guide, guide, StringComparison.OrdinalIgnoreCase)).ToList();

    public static GuideSpec? FindGuide(string name, string? host = null) =>
        Guides.FirstOrDefault(g => string.Equals(g.Name, name, StringComparison.OrdinalIgnoreCase)
                                && (host is null || string.Equals(g.Host, host, StringComparison.OrdinalIgnoreCase)));
}
