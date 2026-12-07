using System;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 修订汇总条的数据口径（ADR-053）。**只在这里定义一次**：
/// Word 宿主读层、诊断端点、页面与单测都引用它，别在 C# 或 JS 里手写第二份映射。
///
/// 为什么要有 <c>kind</c> 这层：COM 的 <c>Revision.Type</c> 是 WdRevisionType 整数
/// （1=插入、2=删除、3=属性、8=样式、10=段落属性…），页面上给人看的东西不能是数字，
/// 但也不能让宿主直接吐中文——中文写死在页面 <c>T</c> 表（ADR-051 定下的分工）。
/// 所以宿主只回语义标签，页面负责翻译与配色。
///
/// 真机实测（ADR-053 探针，两轮独立）：
/// 整段替换正文会产生 **insert + delete 两条**修订，只决定其中一条会留下"半截"语义
/// （新文字在、旧文字也还在）。这是 Word 的模型，不是缺陷——所以列表必须逐条列出，
/// 不能把一次替换折叠成一行骗用户。
/// </summary>
public static class RevisionView
{
    /// <summary>
    /// 一次回给页面的最大条数。修订可能上千条，全量塞进 WebMessage 只会把面板卡住；
    /// 超出的部分由界面提示"只显示前 N 条"，需要看全的走 read_document。
    ///
    /// **200 是上限**（ADR-056）：
    /// 是 `REVISIONS_CONTEXT_MAX = 200` + `revisions.slice(0, REVISIONS_CONTEXT_MAX)`，
    /// 同样是"截断 + 提示"，**没有翻页**。所以这里只把上限对齐，不另造翻页机制。
    /// </summary>
    public const int MaxItems = 200;

    /// <summary>逐条显示的文本摘录长度（字符）。</summary>
    public const int TextChars = 120;

    /// <summary>决定单条修订时用于确认"还是原来那条"的签名长度。</summary>
    public const int SignatureChars = 80;

    /// <summary>
    /// WdRevisionType → 语义标签。只放能确定归类的值：
    /// 14/15（移动来源/目标）按删除/插入处理；无法归类的如实给 <c>other</c>，
    /// 不猜成"格式"——猜错会让用户以为改的是样式。
    /// </summary>
    public static string KindOf(int type) => type switch
    {
        1 => "insert",   // wdRevisionInsert
        2 => "delete",   // wdRevisionDelete
        14 => "delete",  // wdRevisionMovedFrom
        15 => "insert",  // wdRevisionMovedTo
        3 => "format",   // wdRevisionProperty（加粗等 range 级格式）
        8 => "format",   // wdRevisionStyle
        10 => "format",  // wdRevisionParagraphProperty
        11 => "format",  // wdRevisionTableProperty
        12 => "format",  // wdRevisionSectionProperty
        13 => "format",  // wdRevisionStyleDefinition
        _ => "other",
    };

    /// <summary>kind 的封闭值域。页面着色、单测、校验共用，避免出现拼错的标签。</summary>
    public static readonly string[] Kinds = ["insert", "delete", "format", "other"];

    public static bool IsKnownKind(string? kind) =>
        kind is not null && Array.IndexOf(Kinds, kind) >= 0;

    /// <summary>
    /// 截断到 <paramref name="max"/> 字并加省略号。页面拿到的就是这个值，
    /// 用户点单条时会把同一个字符串送回来做签名比对——两边必须是同一个函数的结果。
    /// </summary>
    public static string Clip(string? text, int max = TextChars)
    {
        var value = text ?? string.Empty;
        return value.Length <= max ? value : value.Substring(0, max) + "…";
    }
}
