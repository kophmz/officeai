namespace OfficeAI.Contracts.Tools;

/// <summary>
/// Word 宿主级撤销单元的**唯一真源**（r2 §3 P1-附 / ADR-042）。
///
/// 背景：写批一直只把改动前值记进 journal，undo 工具从 journal 反推恢复；
/// 结构性改动（插删段、改表格、页眉分节）因为段落索引会错位，如实不撤。
/// 纯 COM 下 Word 有 Application.UndoRecord，可把一次任务的全部改动包成
/// **一个自定义撤销单元**，用户按一次 Ctrl+Z 就整批退回，连 journal 撤不了的也一起退。
///
/// 名字、detail 字段名、提示词 / 指南 / skipped 话术只在这里定义一次：
/// Core 的 Prompts、GuideCatalog、Journal 与 Word 宿主写层都引用它，
/// 测试钉住多处同源——同一件事写两遍必然漂（ADR-026 / 032 / 030 后记）。
/// </summary>
public static class WordUndoUnit
{
    /// <summary>Word 撤销下拉里显示的名字，也是 detail.undo_unit 的值。</summary>
    public const string RecordName = "OfficeAI 写批";

    /// <summary>写批 detail 里的字段名。只有真正起过撤销单元才写，null 不放字段。</summary>
    public const string DetailKey = "undo_unit";

    /// <summary>指南正文里的话术占位符；GuideCatalog 在 Word 宿主下替换成 GuideLine()。</summary>
    public const string GuideSlot = "{{UNDO}}";

    /// <summary>
    /// 宿主撤销批号在写批回执里的字段名（ADR-050）。
    ///
    /// 和 <see cref="DetailKey"/> 的区别：那个只说明"这批是一个撤销单元"，给人看；
    /// 这个是**可再交给 undo 的批号**，让面板的撤销按钮也能退结构性改动。
    /// 只对最近一批有效——Word 的撤销栈没有历史，退只能退最后一步。
    /// </summary>
    public const string HostIdKey = "host_undo_id";

    /// <summary>宿主撤销批号的固定前缀。行内 prefix 判定，不做正则。</summary>
    public const string HostIdPrefix = "word-host-";

    /// <summary>
    /// 生成本次写批的宿主撤销批号。只由 Word 写层调用。
    ///
    /// 时间戳只到秒、后面跟一个自增序号：Windows 的时钟粒度约 1ms（历史上还到过 15ms），
    /// 纯时间戳会撞号——新对话撞 chatId 那个坑（Rotate）就是这么来的。
    /// </summary>
    public static string NewHostId()
    {
        var seq = System.Threading.Interlocked.Increment(ref _seq);
        return HostIdPrefix
            + DateTime.Now.ToString("yyyyMMdd-HHmmss", System.Globalization.CultureInfo.InvariantCulture)
            + "-" + seq.ToString("D4", System.Globalization.CultureInfo.InvariantCulture);
    }

    private static int _seq;

    /// <summary>这个 task_id 是不是宿主撤销批号（而不是 journal 的 task_id）。</summary>
    public static bool IsHostId(string? taskId) =>
        taskId is not null && taskId.StartsWith(HostIdPrefix, StringComparison.Ordinal);

    /// <summary>核心事实句。提示词与指南共用同一份，不许各自改写。</summary>
    public const string Message =
        "每次真实写批在 Word 里都合成一个撤销单元，用户按一次 Ctrl+Z 就能整批退回，"
        + "包括 undo 工具撤不了的段落 / 表格结构、页眉页脚、页面设置和分节改动。"
        + "写批回执里的 " + HostIdKey + " 能让 undo 直接退这一批（只限最近一批）。";

    /// <summary>Word 系统提示词「撤销」段的一行。</summary>
    public static string PromptLine() =>
        "- **" + Message + "**（写批回执的 " + DetailKey + " 会写明）。"
        + "所以 undo 说 journal 撤不了时，把回执里的 " + HostIdKey + " 传给 undo 就能退这一批；"
        + "用户自己按键也行——如实说「按一次 Ctrl+Z 整批退回」，别让他以为只能手动一段段改回去。";

    /// <summary>5 份 Word 指南共用的撤销边界段（替换 GuideSlot）。</summary>
    public static string GuideLine() =>
        "> 撤销边界（由 WordUndoUnit 生成，别在指南里手写第二份）："
        + "结构 / 页眉页脚 / 页面设置 / 分节 / 目录刷新不进 journal，按 task_id 回放撤不了"
        + "（按旧段落索引回放会把内容写到错段落上），别硬撤、也别说「已撤销」。"
        + Message
        + "写批回执的 " + DetailKey + " 说这批是一个撤销单元，" + HostIdKey + " 是能交给 undo 的批号。"
        + "两种退法都只对最近一批有效：面板的撤销按钮、或者把 " + HostIdKey + " 传给 undo。"
        + "文档在写完之后又被改过，宿主撤销会拒绝执行（免得退掉用户自己的编辑），"
        + "这时如实说明，让他自己按 Ctrl+Z。";

    /// <summary>Journal.PlanWordUndo 的 detail.skipped 尾巴，同样从真源出。</summary>
    public static string SkippedHint() =>
        "这批改动在 Word 里是一个撤销单元，按一次 Ctrl+Z 就能整批退回（含结构性改动）；"
        + "写批回执里的 " + HostIdKey + " 交给 undo 也能退同一批（只限最近一批）";
}
