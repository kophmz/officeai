namespace OfficeAI.Contracts.Tools;

/// <summary>
/// Word 文末插表落点的**唯一真源**（ADR-039 遗留 → ADR-044）。
///
/// 旧实现无条件用 <c>doc.Range(Content.End-1, Content.End-1)</c> 插表。文档末尾已经有表格时，
/// Word 会把新表并进上一张表内部（2x2 的表再插 3x3 变成 5x3/13cells 的混合怪表），
/// 表数不变、行列数全乱。修法是**先在文末追加一个段落**，让两张表之间有分隔符，再用新的
/// End-1 插表；表格后本来就有正文段落时旧写法安全，不该无谓追加空段。
///
/// 判据来自三轮独立 COM 探测（<c>probe/word-com/out/probe_insert_table_com{,2,3}.py</c>）：
/// 「插表锚点 <c>Information(12)</c>」和「末段 <c>Information(12)</c>」在文末已有表时**都返回 0**
/// （末尾那个 <c>\r</c> 落在表外），拿它们当条件会漏判；只有
/// <c>Content.End - Tables(last).Range.End</c> 这个距离能区分：紧贴表尾是 1，
/// 表后有一个空段落是 2，表后有正文是 9+。
///
/// 判据、锚点、指南话术只在这里定义一次：Word 宿主写层、Core 的 GuideCatalog 与测试共用，
/// 测试钉住多处同源——同一件事写两遍必然漂（ADR-026 / 032 / 030 后记）。
/// </summary>
public static class WordTableAnchor
{
    /// <summary>指南正文里的话术占位符；GuideCatalog 在 Word 宿主下替换成 GuideLine()。</summary>
    public const string GuideSlot = "{{TABLE_ANCHOR}}";

    /// <summary>
    /// 最后一张表的 Range.End 距文档末尾小于这个值，就说明表格紧贴文末、必须先补分隔段落。
    /// 探测实测：紧贴 = 1、表后一个空段落 = 2、表后有正文 = 9+。
    /// </summary>
    public const int TailGapThreshold = 2;

    /// <summary>是否要先在文末追加段落再插表。无表格的文档一律 false。</summary>
    public static bool NeedsTrailingParagraph(int tableCount, int contentEnd, int lastTableEnd) =>
        tableCount > 0 && contentEnd - lastTableEnd < TailGapThreshold;

    /// <summary>插表锚点。Content.End 指向最后段落标记之后，往前挪一格。</summary>
    public static int AnchorOf(int contentEnd) => contentEnd > 0 ? contentEnd - 1 : 0;

    /// <summary>word_structure 指南里的一句话（只从真源出，别在 md 里手写第二份）。</summary>
    public static string GuideLine() =>
        "文末已经有一张表时，工具会先在两张表之间补一个空段落再插新表——"
        + "新表独立成表，不会并进上一张表内部；这个分隔段落也计入 `read_document` 的段落索引。";
}
