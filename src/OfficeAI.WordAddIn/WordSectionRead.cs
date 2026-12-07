using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// <c>read_document</c> 的按类别读（ADR-046）。六类各自只从 COM 读它那一类，
    /// 拼成 JsonObject 条目后交给 <see cref="WordReadSections.Clip"/> 统一裁剪——
    /// 预算判据只在 Contracts 定义一次，宿主和测试共用。
    ///
    /// 不传 section 时 <c>WordTools.ReadDocument</c> 走原路径，本文件一行都不会执行，
    /// 所以默认回包体积不变（r2 §3 P1 第 7 项的硬判据）。
    ///
    /// COM 事实（两轮独立探测，别凭印象改）：
    /// - <c>doc.Fields</c> 只含主文档 story；页眉/页脚的 PAGE、NUMPAGES 域要遍历
    ///   <c>StoryRanges</c> 及 <c>NextStoryRange</c> 链（实测 1 → 3 个域）。
    /// - <c>Styles</c> 全量 373 项 / 696ms；只取文档实际用到的（逐段 Style 去重）。
    /// - <c>BuiltInDocumentProperties</c> 里未赋值的日期类属性读 Value 会抛异常，按白名单取。
    /// - 修订 / 脚注 / 尾注在 COM 下都能逐条读回。
    /// </summary>
    internal static class WordSectionRead
    {
        private const int WdHeaderFooterPrimary = 1;

        /// <summary>
        /// WdStoryType 全部已知值。StoryRanges 是**按类型枚举值索引的稀疏集合**，
        /// 不是 1-based 连续集合——探针四实测 1..Count 里只有 1/6/7/8/9/10/11/12/13/15/16
        /// 取得到，2/3/4/5/17 直接抛「集合所要求的成员不存在」。
        /// 所以逐个按常量键试、跳异常，再各自走 NextStoryRange 链（多节的页眉页脚在那条链上）。
        /// </summary>
        private static readonly int[] StoryTypes =
        [
            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17,
        ];

        public static ToolEnvelope Read(dynamic doc, ReadDocumentArgs args)
        {
            var section = args.EffectiveSection!;
            var offset = args.EffectiveOffset;
            var budget = args.EffectiveMaxChars;

            List<JsonObject> all;
            int total;
            switch (section)
            {
                case "revisions":
                    all = Revisions(doc, out total);
                    break;
                case "fields":
                    all = Fields(doc, out total);
                    break;
                case "notes":
                    all = Notes(doc, out total);
                    break;
                case "properties":
                    all = Properties(doc, out total);
                    break;
                case "styles":
                    all = Styles(doc, out total);
                    break;
                default:
                    all = Sections(doc, out total);
                    break;
            }

            var clipped = WordReadSections.Clip(all, budget, offset);
            var detail = new JsonObject
            {
                ["section"] = section,
                ["total"] = total,
                ["returned"] = clipped.Items.Count,
                ["chars"] = clipped.Chars,
                ["truncated"] = clipped.Truncated,
                ["next_offset"] = clipped.NextOffset,
                ["items"] = clipped.Items,
            };

            string header = "文档 " + WordTools.Str((object)doc.Name) + " 的 " + section
                + "：" + clipped.Items.Count + " / " + total + " 条、" + clipped.Chars + " 字符"
                + (clipped.Truncated ? "（超预算截断，next_offset=" + clipped.NextOffset + "）" : "");

            return ToolEnvelope.Success("read_document", [header], detail);
        }

        // ── 修订 ───────────────────────────────────────────────────

        private static List<JsonObject> Revisions(dynamic doc, out int total)
        {
            var list = new List<JsonObject>();
            total = Count(doc.Revisions);
            for (var i = 1; i <= total; i++)
            {
                try
                {
                    dynamic r = doc.Revisions[i];
                    list.Add(new JsonObject
                    {
                        ["index"] = i,
                        ["type"] = Int((object)r.Type),
                        ["author"] = Str((object)r.Author),
                        ["date"] = Str((object)r.Date),
                        ["text"] = Clean(Str((object)r.Range.Text)),
                    });
                }
                catch (Exception ex)
                {
                    WordAddIn.Error("section:revisions", ex);
                }
            }

            return list;
        }

        // ── 域：必须跨 story ───────────────────────────────────────

        private static List<JsonObject> Fields(dynamic doc, out int total)
        {
            var list = new List<JsonObject>();
            total = 0;

            // doc.Fields 只覆盖主文档正文；页眉页脚是独立 story，靠 NextStoryRange 串起来。
            // StoryRanges 按类型枚举值稀疏索引，不存在的键会抛异常，逐个跳过。
            foreach (var storyType in StoryTypes)
            {
                dynamic story;
                try
                {
                    story = doc.StoryRanges[storyType];
                }
                catch (Exception)
                {
                    continue;
                }

                var hops = 0;
                while (story != null && hops < 64)
                {
                    int fieldCount = Count(story.Fields);
                    for (var i = 1; i <= fieldCount; i++)
                    {
                        try
                        {
                            dynamic f = story.Fields[i];
                            var type = Int((object)f.Type);
                            var item = new JsonObject
                            {
                                ["index"] = list.Count + 1,
                                ["story"] = Int((object)story.StoryType),
                                ["type"] = type,
                                ["code"] = Clean(Str((object)f.Code.Text)),
                                ["result"] = Clean(Str((object)f.Result.Text)),
                            };
                            // 页码类域的 result 取决于宿主是否已分页（ADR-047 AA 收口）：
                            // 值域 / 键名 / 打标记判据只在 WordHostBoundaries 一处，宿主与单测共用。
                            WordHostBoundaries.MarkIfUnreliable(item, type);
                            list.Add(item);
                        }
                        catch (Exception ex)
                        {
                            WordAddIn.Error("section:fields", ex);
                        }
                    }

                    try { story = story.NextStoryRange; }
                    catch (Exception) { break; }
                    hops++;
                }
            }

            total = list.Count;
            return list;
        }

        // ── 脚注 + 尾注 ────────────────────────────────────────────

        private static List<JsonObject> Notes(dynamic doc, out int total)
        {
            var list = new List<JsonObject>();
            int footnotes = Count(doc.Footnotes);
            int endnotes = Count(doc.Endnotes);
            total = footnotes + endnotes;

            AddNotes(list, doc.Footnotes, footnotes, "footnote");
            AddNotes(list, doc.Endnotes, endnotes, "endnote");
            return list;
        }

        private static void AddNotes(List<JsonObject> list, dynamic collection, int count, string kind)
        {
            for (var i = 1; i <= count; i++)
            {
                try
                {
                    dynamic n = collection[i];
                    list.Add(new JsonObject
                    {
                        ["index"] = i,
                        ["kind"] = kind,
                        ["text"] = Clean(Str((object)n.Range.Text)),
                    });
                }
                catch (Exception ex)
                {
                    WordAddIn.Error("section:notes", ex);
                }
            }
        }

        // ── 文档属性 ───────────────────────────────────────────────

        private static List<JsonObject> Properties(dynamic doc, out int total)
        {
            var list = new List<JsonObject>();
            total = WordReadSections.BuiltInProperties.Length;

            foreach (var name in WordReadSections.BuiltInProperties)
            {
                try
                {
                    dynamic prop = doc.BuiltInDocumentProperties[name];
                    list.Add(new JsonObject
                    {
                        ["name"] = name,
                        ["value"] = Str((object)prop.Value),
                        ["builtin"] = true,
                    });
                }
                catch (Exception)
                {
                    // 未赋值 / 这台 Word 不提供的属性：给空值，不让它带崩整类。
                    list.Add(new JsonObject { ["name"] = name, ["value"] = "", ["builtin"] = true });
                }
            }

            try
            {
                int custom = Count(doc.CustomDocumentProperties);
                total += custom;
                for (var i = 1; i <= custom; i++)
                {
                    dynamic prop = doc.CustomDocumentProperties[i];
                    list.Add(new JsonObject
                    {
                        ["name"] = Str((object)prop.Name),
                        ["value"] = Str((object)prop.Value),
                        ["builtin"] = false,
                    });
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("section:properties:custom", ex);
            }

            return list;
        }

        // ── 样式：只取文档实际用到的，不遍历 373 个内置样式 ─────────

        private static List<JsonObject> Styles(dynamic doc, out int total)
        {
            var list = new List<JsonObject>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int paragraphs = Count(doc.Paragraphs);

            for (var i = 1; i <= paragraphs; i++)
            {
                try
                {
                    dynamic style = doc.Paragraphs[i].Style;
                    string name = Str((object)style.NameLocal);
                    if (name.Length == 0 || !seen.Add(name)) continue;

                    list.Add(new JsonObject
                    {
                        ["name"] = name,
                        ["type"] = Int((object)style.Type),
                        ["builtin"] = Flag((object)style.BuiltIn),
                        ["font"] = Str((object)style.Font.Name),
                        ["size"] = Num((object)style.Font.Size),
                        ["alignment"] = Int((object)style.ParagraphFormat.Alignment),
                    });
                }
                catch (Exception ex)
                {
                    WordAddIn.Error("section:styles", ex);
                }
            }

            total = list.Count;
            return list;
        }

        // ── 节 / 页面设置 / 页眉页脚 ───────────────────────────────

        private static List<JsonObject> Sections(dynamic doc, out int total)
        {
            var list = new List<JsonObject>();
            total = Count(doc.Sections);

            for (var i = 1; i <= total; i++)
            {
                try
                {
                    dynamic sec = doc.Sections[i];
                    dynamic ps = sec.PageSetup;
                    dynamic header = sec.Headers[WdHeaderFooterPrimary];
                    dynamic footer = sec.Footers[WdHeaderFooterPrimary];

                    list.Add(new JsonObject
                    {
                        ["index"] = i,
                        ["left_margin"] = Num((object)ps.LeftMargin),
                        ["top_margin"] = Num((object)ps.TopMargin),
                        ["orientation"] = Int((object)ps.Orientation),
                        ["paper_size"] = Int((object)ps.PaperSize),
                        ["header"] = Clean(Str((object)header.Range.Text)),
                        ["footer"] = Clean(Str((object)footer.Range.Text)),
                        ["link_to_previous"] = Flag((object)header.LinkToPrevious),
                    });
                }
                catch (Exception ex)
                {
                    WordAddIn.Error("section:sections", ex);
                }
            }

            return list;
        }

        // ── dynamic 读值小工具（COM 返回的是 object，显式转，别靠隐式） ──

        private static int Count(dynamic collection)
        {
            try { return Convert.ToInt32(collection.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return 0; }
        }

        private static string Str(object value) => WordTools.Str(value);

        private static string Clean(string value) => WordTools.Clean(value);

        private static int Int(object value)
        {
            try { return Convert.ToInt32(value, CultureInfo.InvariantCulture); }
            catch (Exception) { return 0; }
        }

        private static double Num(object value)
        {
            try { return Math.Round(Convert.ToDouble(value, CultureInfo.InvariantCulture), 2); }
            catch (Exception) { return 0; }
        }

        private static bool Flag(object value)
        {
            try { return Convert.ToBoolean(value, CultureInfo.InvariantCulture); }
            catch (Exception) { return false; }
        }
    }
}
