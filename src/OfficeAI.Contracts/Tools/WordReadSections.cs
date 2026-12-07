using System.Collections.Generic;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// <c>read_document</c> 按类别读的**唯一真源**（ADR-046 / r2 §3 P1 第 7 项）。
///
/// 为什么要有它：默认回包一次给「段落块列表 + 统计 + 表格 + 页眉页脚 + 选区」，
/// 用户只想问「这文档有几个域 / 有哪些修订 / 页脚写的是什么」时，模型被迫把整篇块列表
/// 读进上下文。按类别读让一次调用只回一类，且**不传 section 时原回包一个字节都不涨**。
///
/// 值域、预算裁剪、提示词话术只在这里定义一次：契约校验、工具 description、
/// Word 系统提示词、Word 宿主读层、单测、真机脚本共用（ADR-026 / 032 / 030 后记的教训）。
///
/// COM 事实来自两轮独立探测
/// <c>probe/word-com/out/probe_read_sections_com{,2}.py</c>：
/// <list type="bullet">
/// <item><c>doc.Fields</c> **只含主文档 story**；页眉/页脚里的 PAGE、NUMPAGES 域必须遍历
///   <c>StoryRanges</c> 及 <c>NextStoryRange</c> 链才拿得到（实测 1 → 3 个域）。</item>
/// <item><c>Styles</c> 全量 373 项、遍历一次要 696ms；只取「文档实际用到」的样式是 3 项 / 54ms。</item>
/// <item><c>BuiltInDocumentProperties</c> 全量遍历里「上次打印时间 / 上次保存时间」等
///   未赋值属性读 Value 会抛 COM 异常；按白名单逐个取最稳，自定义属性可全量遍历。</item>
/// <item>脚注 / 尾注在 COM 下**能读回**（Office.js 时代「能插不能读」那条已失效）。</item>
/// </list>
/// </summary>
public static class WordReadSections
{
    /// <summary>提示词里的话术占位符；Prompts 在 Word 宿主下替换成 PromptLine()。</summary>
    public const string PromptSlot = "{{WORD_READ_SECTIONS}}";

    /// <summary>六类值域。**别在提示词、工具 description、Python 脚本里手写第二份名单。**</summary>
    public static readonly string[] All =
    [
        "revisions", "fields", "notes", "properties", "styles", "sections",
    ];

    /// <summary>给工具 description / 提示词 / 校验错误用的值域文字，从 All 生成。</summary>
    public static string Description => string.Join(" / ", All);

    /// <summary>单次最多回多少条。Styles 全量 373 项、大文档修订可能上百，都靠它兜底。</summary>
    public const int MaxItems = 200;

    /// <summary>
    /// 内置文档属性白名单。全量遍历 BuiltInDocumentProperties 时「上次打印时间」「上次保存时间」
    /// 这类没赋值的属性读 Value 会抛 COM 异常（探测实测），所以按名字逐个取；
    /// 自定义属性没有这个坑，可全量遍历。清单只在这里定义一次。
    /// </summary>
    public static readonly string[] BuiltInProperties =
    [
        "Title", "Subject", "Author", "Keywords", "Comments", "Template",
        "Last author", "Revision number", "Application name", "Creation date",
        "Number of pages", "Number of words", "Number of characters",
    ];

    public static bool IsValid(string? value) =>
        value is not null && System.Array.IndexOf(All, value) >= 0;

    /// <summary>
    /// 提示词 / 工具 description 里的一句话：只讲什么时候用，值域由 Description 拼进去。
    /// 不在 md 里手抄类别清单——新增一类只改 All（ADR-043 同一机制）。
    /// </summary>
    public static string PromptLine() =>
        "只想看某一类信息时给 `read_document` 传 `section`（" + Description
        + "），一次只回一类、不塞段落块列表；`max_chars` 控制这一类回多少字符，"
        + "超了会截断并给 `next_offset`，把它填进 `offset` 接着读。"
        + "不给 `section` 就是原来的文档概要（回包体积不变）。";

    /// <summary>校验错误里的值域提示，和 Description 同源。</summary>
    public static string InvalidMessage(string value) =>
        "section 只能是 " + Description + "，收到 " + value;

    /// <summary>
    /// 按 <c>max_chars</c> 裁剪条目：跳过前 <paramref name="offset"/> 条，之后按每条 JSON
    /// 长度累加，超预算就不再收，返回截断标记与下一条的 0-based 序号。
    /// **纯逻辑、不碰 COM**，宿主与单测共用这一份判据。
    /// </summary>
    public static ClipResult Clip(IEnumerable<JsonObject> items, int maxChars, int offset = 0)
    {
        var kept = new JsonArray();
        var chars = 0;
        var seen = 0;
        var truncated = false;

        foreach (var item in items)
        {
            if (seen < offset)
            {
                seen++;
                continue;
            }

            if (seen - offset >= MaxItems)
            {
                truncated = true;
                break;
            }

            var size = item.ToJsonString().Length;
            if (chars + size > maxChars)
            {
                truncated = true;
                break;
            }

            // JsonNode 不能同时挂两棵树：从调用方给的临时对象里深拷一份进结果。
            kept.Add(item.DeepClone());
            chars += size;
            seen++;
        }

        return new ClipResult(kept, chars, truncated, truncated ? seen : (int?)null);
    }

    public sealed record ClipResult(
        JsonArray Items,
        int Chars,
        bool Truncated,
        int? NextOffset);
}
