using System;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// Word 两项边界的**唯一真源**（ADR-047，用户拍板「按 AA 收口」）：
/// PAGE 域结果属宿主分页行为、修订只有全文级。两处都**不改产品行为**，
/// 只把边界如实写进提示词、指南与回包，让模型别把「0」当错误、别自造范围参数。
///
/// 证据（独立 COM，不改项目文档、跑完 Quit）：
/// <list type="bullet">
/// <item>ADR-040 四轮探测：加载项真机「多文档 / 新文档未分页」时 PAGE 域 Result 是 0，
///   <c>Fields.Update()</c> / <c>Repaginate()</c> / <c>Activate()</c> 都改不了；
///   判据因此只认「域存在 + Code 正确 + 结果是数字」。</item>
/// <item>ADR-047 两轮决策取证 <c>probe/word-com/out/probe_decision_ab_com{,2}.py</c>：
///   Visible=False 双文档下初始即 1，切非活动文档、切打印视图、ScreenRefresh、
///   PrintPreview、ComputeStatistics、保存重开**全部仍是 1** —— 0 复现不出来，
///   是加载项真机特定宿主状态的产物，工具侧没有可依赖的载体去「保证」它。</item>
/// <item>修订侧：倒序逐条 <c>Revision.Accept()</c> 与按位置筛选本身干净，
///   但整段替换产生 insert+delete 两条、只接受一条会留半截语义（ADR-053 复测确认，这是
///   Word 的模型不是缺陷）；<c>Revision.Author</c> 不跟随 <c>Application.UserName</c>。
///   面板的逐条接受/拒绝因此**一条一次调用**，且决定前要重验目标（索引会前移）。</item>
/// </list>
///
/// 话术、占位符、值域、回包键名、打标记判据只在这里定义一次：
/// Word 提示词、两份 Word 指南、read_document 的工具 description、宿主读层、单测共用
/// （ADR-026 / 032 / 030 后记的教训：一处判据两个调用方必然漂）。
/// </summary>
public static class WordHostBoundaries
{
    /// <summary>提示词与 word_page 指南共用的占位符；GuideCatalog 只给该指南替换。</summary>
    public const string PageFieldSlot = "{{PAGE_FIELD_BOUNDARY}}";

    /// <summary>提示词与 word_review 指南共用的占位符；GuideCatalog 只给该指南替换。</summary>
    public const string ReviewScopeSlot = "{{REVIEW_SCOPE_BOUNDARY}}";

    /// <summary>
    /// <c>section=fields</c> 回包里「这个 result 不能当真」的键名。全线 snake_case，
    /// 宿主读层、话术、真机脚本、单测都引用这一个常量。
    /// </summary>
    public const string ResultFlag = "result_unreliable";

    /// <summary>
    /// WdFieldType 里结果依赖宿主分页的域。只放真机实测过的两个：
    /// wdFieldPage = 33（页眉 PAGE）、wdFieldNumPages = 26（页脚 NUMPAGES）。
    /// 要扩只改这里，别在宿主、提示词或 Python 脚本里手写第二份名单。
    /// </summary>
    public static readonly int[] PageFieldTypes = [33, 26];

    public static bool IsPageField(int fieldType) =>
        Array.IndexOf(PageFieldTypes, fieldType) >= 0;

    /// <summary>
    /// 给一条 <c>fields</c> 条目打不可信标记。**纯逻辑、不碰 COM**，宿主读层与单测共用。
    /// 无条件标（不按当前 result 是不是 0 判）：宿主什么时候分页不可控，
    /// 按值判断会让判据时灵时不灵——这正是 AA 要避开的形状。
    /// </summary>
    public static void MarkIfUnreliable(JsonObject item, int fieldType)
    {
        if (item is null) throw new ArgumentNullException(nameof(item));
        if (IsPageField(fieldType)) item[ResultFlag] = true;
    }

    /// <summary>
    /// PAGE 域边界话术。**只这一份**：Word 提示词页眉 bullet、word_page 指南、
    /// read_document 的工具 description（注册时追加）共用；提示词里只出现一次，不重复灌。
    /// 别在 md 或 attribute 里手抄第二份。
    /// </summary>
    public static string PageFieldLine() =>
        "PAGE / NUMPAGES 是活域，工具只保证域存在、`code` 正确、结果是数字；"
        + "`result` 可能因为 Word 还没给新建文档分页而短暂显示 0，属宿主分页行为、不是写坏了。"
        + "按类别读 `fields` 时这类域会带 `" + ResultFlag + "=true`："
        + "别拿这个数字当页码下结论，别为它重试或重写页眉；"
        + "用户在 Word 里翻页或打印时 Word 会自己重算对。";

    /// <summary>
    /// 修订范围边界话术。**只这一份**：Word 提示词修订 bullet 与 word_review 指南共用。
    /// 明说没有什么 + 给替代路径（ADR-037 口径），不写代码里不存在的能力名。
    /// </summary>
    public static string ReviewScopeLine() =>
        "工具只支持全文级 `accept_changes` / `reject_changes`，没有按段、按选区或按作者的范围参数；"
        + "自己编范围字段会被键集合校验拒收，别用全文操作冒充局部处理。"
        + "要局部处理，请在 Word 里选中范围手动接受/拒绝，并如实告诉用户这层边界。";

    /// <summary>
    /// 修订开关的当前状态话术（ADR-053）。**只这一份**：Word 提示词里那一句由
    /// <see cref="RevisionStateLine"/> 生成，宿主 <c>BuildContext</c> 每轮按文档真值调用。
    ///
    /// 为什么要说这么细：开关是**文档级持久状态**，开着的时候 AI 的改动只是"落了修订"，
    /// 没有定稿；而 track 批次不写 journal，用 <c>undo</c> 也退不回来。这两件事
    /// 模型如果不知道，就会对用户说"已经改好了"。
    /// </summary>
    public static string RevisionStateLine(bool on) => on
        ? "修订开关**开着**（文档级 `TrackRevisions=true`）：你的改动会落成 Word 修订，"
          + "由用户在面板上逐条接受或拒绝。别在改完后说「已经定稿 / 已改好」，那是落了修订、还没定；"
          + "这批也不写撤销记录，别用 `undo` 收尾。"
        : "修订开关**关着**：改动直接生效，靠 `undo`（journal 快照）与 Word 撤销栈兜底。";
}
