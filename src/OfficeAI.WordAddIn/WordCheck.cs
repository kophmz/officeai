using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// `check_document`：文档体检。**只读，一个字都不改**。
    ///
    /// 为什么必须与写层同时有：提示词里写着"改完收尾之前跑一遍 check_document"。
    /// 写层能改、检查却返回 unsupported 的话，模型每改一次都会撞一次墙，
    /// 最后只能自己编一句"检查过了，没问题"——那比没有检查更糟。
    ///
    /// 规则名与 Office.js 版（`addin/word-tools.js`）对齐，将来两边合并时能直接对账。
    /// 已知边界写在这里，不假装全能：编号检查只认"1.2.3"这种阿拉伯数字点分层，
    /// 中文数字（"第三章"）不解析——**宁可少报，不要误报**（误报一次用户就不信这个检查了）。
    /// </summary>
    internal static class WordCheck
    {
        /// <summary>
        /// 占位文字。**只收明显是占位的写法**：把 "XX" 这类短串放进来会误伤编号和型号
        /// （"XXL"、"220kV"），误报一次就够让用户不再信这个检查。
        /// </summary>
        private static readonly Regex Placeholders = new Regex(
            @"待补充|待完善|请补充|请填写|此处填写|待定|待确认|TODO|TBD|×××|XXX|【\s*】",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex HeadingStyle = new Regex(@"^(?:Heading|标题)\s*([1-9])$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>行首编号："1." / "1.2" / "1.2.3、" / "（3）" / "3）"。</summary>
        private static readonly Regex LeadingNumber = new Regex(
            @"^\s*(?<seq>\d+(?:[.．]\d+)*)\s*[.．、)）]?\s*",
            RegexOptions.CultureInvariant);

        private sealed class ParaInfo
        {
            internal int Index;
            internal string Text;
            internal int Level;      // 0 = 正文
            internal string Style;
            internal float Size;     // 0 = 读不出来或混合
            internal bool InTable;
        }

        public static ToolEnvelope CheckDocument(CheckDocumentArgs args)
        {
            dynamic doc;
            try
            {
                doc = WordAddIn.App?.ActiveDocument;
            }
            catch (Exception)
            {
                doc = null;
            }

            if (doc == null)
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先打开一个文档");
            }

            var total = Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture);
            var limit = Math.Min(args.EffectiveMaxParagraphs, total);

            var issues = new JsonArray();
            var paras = new List<ParaInfo>(limit);

            // ── 一次遍历把要用的东西全读出来（每段 3~4 次 COM 调用，500 段约 0.5s） ──
            for (var i = 1; i <= limit; i++)
            {
                dynamic para = doc.Paragraphs[i];
                dynamic range = para.Range;

                var info = new ParaInfo
                {
                    Index = i,
                    Text = WordOps.Clean(WordTools.Str(range.Text)),
                    Style = SafeStyle(para),
                    Size = SafeSize(range),
                    InTable = InTable(range),
                };

                info.Level = HeadingLevel(info.Style);
                paras.Add(info);
            }

            // ── 1. 占位文字没换掉 ──
            foreach (var p in paras)
            {
                var match = Placeholders.Match(p.Text);
                if (!match.Success) continue;

                Add(issues, "placeholder_left", p.Index,
                    "第 " + p.Index + " 段还有占位文字「" + match.Value + "」", p.Text);
            }

            // ── 2. 标题层级跳级（一级之后直接三级） ──
            var lastLevel = 0;
            foreach (var p in paras)
            {
                if (p.Level <= 0) continue;

                if (lastLevel > 0 && p.Level > lastLevel + 1)
                {
                    Add(issues, "heading_level_skip", p.Index,
                        "第 " + p.Index + " 段是 " + p.Level + " 级标题，上一级标题是 " + lastLevel + " 级（中间缺了一层）",
                        p.Text);
                }

                lastLevel = p.Level;
            }

            // ── 3. 连续空段落（≥3 段，多半是删内容留下的） ──
            var streakStart = 0;
            var streak = 0;
            foreach (var p in paras)
            {
                if (p.Text.Length == 0)
                {
                    if (streak == 0) streakStart = p.Index;
                    streak++;
                    continue;
                }

                if (streak >= 3)
                {
                    AddStreak(issues, streakStart, streak, "");
                }

                streak = 0;
            }

            if (streak >= 3)
            {
                AddStreak(issues, streakStart, streak, "（一直到文末）");
            }

            // ── 4. 正文字号种类过多（排版不统一） ──
            var sizes = new Dictionary<int, int>();
            foreach (var p in paras)
            {
                if (p.Level > 0 || p.InTable || p.Text.Length == 0 || p.Size <= 0) continue;

                var key = (int)Math.Round(p.Size * 2);   // 半磅精度，避免 10.5 vs 10.500001
                sizes[key] = sizes.TryGetValue(key, out var count) ? count + 1 : 1;
            }

            if (sizes.Count > 4)
            {
                var keys = new List<int>(sizes.Keys);
                keys.Sort();

                var parts = new List<string>();
                foreach (var key in keys) parts.Add((key / 2.0).ToString("0.#", CultureInfo.InvariantCulture) + "pt×" + sizes[key]);

                Add(issues, "font_size_variety", 0,
                    "正文字号有 " + sizes.Count + " 种（" + string.Join("、", parts) + "），排版不统一", "");
            }

            // ── 5. 表格：列数过多 / 整列空白 / 空格子过多 ──
            CheckTables(doc, issues);

            // ── 6. 编号：编号层次与标题样式不符 / 同级重号 / 断号 ──
            CheckNumbering(paras, issues);

            // ── 7. 目录：标题改过/加过之后 TOC 不会自己更新 ──
            CheckToc(doc, paras, issues);

            var detail = new JsonObject
            {
                ["scanned"] = limit,
                ["paragraphs_total"] = total,
                ["truncated"] = limit < total,
                ["next_offset"] = limit < total ? limit : (int?)null,
                ["issues"] = issues,
                ["count"] = issues.Count,
                ["fixable"] = issues.Count(n => n?["suggest"] is not null),
                ["rules"] = CheckRules.ForJson(ToolHosts.Word),
            };

            var lines = new List<string>();
            if (issues.Count == 0)
            {
                lines.Add("检查了 " + limit + " 段，没有发现问题"
                    + (limit < total ? "（文档共 " + total + " 段，本次只看了前 " + limit + " 段）" : ""));
            }
            else
            {
                lines.Add("检查了 " + limit + " 段，发现 " + issues.Count + " 处问题：");

                var shown = 0;
                foreach (var node in issues)
                {
                    if (shown++ >= 12)
                    {
                        lines.Add("……共 " + issues.Count + " 条，完整清单在 detail.issues");
                        break;
                    }

                    lines.Add("· " + (node?["message"]?.GetValue<string>() ?? ""));
                }

                var fixable = issues.Count(n => n?["suggest"] is not null);
                if (fixable > 0)
                {
                    lines.Add("其中 " + fixable + " 条带 suggest：把 issue 里的 suggest 原样放进 word_apply_ops 的 ops[] 就能修，改完再 check 一次。");
                }

                lines.Add("先只报告不改；要改的话挑几条，用 word_apply_ops 提交。");
            }

            return lines.Count > 0
                ? ToolEnvelope.Success("check_document", lines, detail)
                : ToolEnvelope.Failure(ErrorCodes.Internal, "体检没跑成", null);
        }

        private static void CheckTables(dynamic doc, JsonArray issues)
        {
            int count;
            try { count = Convert.ToInt32(doc.Tables.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return; }

            for (var t = 1; t <= count && t <= 12; t++)
            {
                try
                {
                    dynamic table = doc.Tables[t];
                    var rows = Convert.ToInt32(table.Rows.Count, CultureInfo.InvariantCulture);
                    var cols = Convert.ToInt32(table.Columns.Count, CultureInfo.InvariantCulture);

                    if (cols > 8)
                    {
                        Add(issues, "table_too_wide", 0,
                            "第 " + t + " 张表有 " + cols + " 列（A4 纸横向也最多 8 列左右），考虑改成分段或附表", "",
                            "table:" + t.ToString(CultureInfo.InvariantCulture),
                            CheckSuggest.Word("table_too_wide", new WordOpItem
                            {
                                Op = "delete_table_column",
                                Table = t,
                                Column = 9,
                                Count = cols - 8,      // 一次删到 8 列，check 再跑就不报了
                            }));
                    }

                    var blanks = 0;
                    var blankCols = new List<int>();

                    for (var c = 1; c <= cols && c <= 20; c++)
                    {
                        var colBlank = true;
                        for (var r = 1; r <= rows && r <= 50; r++)
                        {
                            string cell;
                            try { cell = WordOps.Clean(WordTools.Str(table.Cell(r, c).Range.Text)); }
                            catch (Exception) { cell = string.Empty; }   // 合并单元格取不到

                            if (cell.Length > 0)
                            {
                                colBlank = false;
                                continue;
                            }

                            blanks++;
                        }

                        if (colBlank) blankCols.Add(c);
                    }

                    // 连续空列合成一段：一次 suggest 就删干净，不会因删一列让后面的列号失效
                    var segments = new List<int[]>();   // [start, count]
                    foreach (var c in blankCols)
                    {
                        var last = segments.Count > 0 ? segments[segments.Count - 1] : null;
                        if (last != null && last[0] + last[1] == c) last[1]++;
                        else segments.Add(new[] { c, 1 });
                    }

                    foreach (var seg in segments)
                    {
                        var span = seg[1] > 1
                            ? seg[0] + ".." + (seg[0] + seg[1] - 1) + " 列"
                            : seg[0] + " 列";

                        Add(issues, "table_col_blank", 0,
                            "第 " + t + " 张表第 " + span + "整列空白", "",
                            "table:" + t.ToString(CultureInfo.InvariantCulture)
                                + "/column:" + seg[0].ToString(CultureInfo.InvariantCulture),
                            CheckSuggest.Word("table_col_blank", new WordOpItem
                            {
                                Op = "delete_table_column",
                                Table = t,
                                Column = seg[0],
                                Count = seg[1],
                            }));
                    }

                    var cells = Math.Min(rows, 50) * Math.Min(cols, 20);
                    if (cells > 0 && blanks * 100 / cells > 40)
                    {
                        // 有整列空白就先删列；没有空白列时空格子里缺什么只有用户知道，绝不编内容
                        var first = segments.Count > 0 ? segments[0] : null;
                        Add(issues, "table_sparse", 0,
                            "第 " + t + " 张表有 " + blanks + "/" + cells + " 个空格子（超过四成），确认是不是漏填"
                                + (first != null ? "；可先按 suggest 删掉空白列" : "；这条要人补内容，工具不猜"), "",
                            "table:" + t.ToString(CultureInfo.InvariantCulture),
                            first == null ? null : CheckSuggest.Word("table_sparse", new WordOpItem
                            {
                                Op = "delete_table_column",
                                Table = t,
                                Column = first[0],
                                Count = first[1],
                            }));
                    }
                }
                catch (Exception ex)
                {
                    WordAddIn.Error("check_table:" + t, ex);
                }
            }
        }

        /// <summary>
        /// 编号检查。**只能对"阿拉伯数字点分层"下结论**（1.2.3），中文数字（"第三章"）不解析——
        /// 宁可少报，不要误报。
        /// </summary>
        private static void CheckNumbering(List<ParaInfo> paras, JsonArray issues)
        {
            // 同级编号的期望值：key = "1.2"，value = 该父编号下最后见到的子号
            var expected = new Dictionary<string, int>(StringComparer.Ordinal);

            foreach (var p in paras)
            {
                if (p.InTable) continue;
                if (p.Text.Length == 0) continue;

                var match = LeadingNumber.Match(p.Text);
                if (!match.Success) continue;

                var parts = match.Groups["seq"].Value.Split(new[] { '.', '．' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length == 0) continue;

                var seq = new List<int>();
                var ok = true;
                foreach (var part in parts)
                {
                    if (!int.TryParse(part, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value))
                    {
                        ok = false;
                        break;
                    }

                    seq.Add(value);
                }

                if (!ok) continue;

                // 编号层次 vs 标题样式层次：只对标题段判（正文用编号是另一个问题，误报率高）
                if (p.Level > 0 && seq.Count != p.Level)
                {
                    JsonObject suggest = null;
                    if (seq.Count is >= 1 and <= 9)
                    {
                        suggest = CheckSuggest.Word("heading_number_level_mismatch", new WordOpItem
                        {
                            Op = "set_style",
                            Paragraph = p.Index,
                            StyleBuiltIn = "Heading" + seq.Count.ToString(CultureInfo.InvariantCulture),
                        });
                    }

                    Add(issues, "heading_number_level_mismatch", p.Index,
                        "第 " + p.Index + " 段编号是 " + string.Join(".", seq) + "（" + seq.Count
                        + " 级），但样式是 " + p.Style + "（" + p.Level + " 级）", p.Text,
                        suggest: suggest);
                }

                var parent = string.Join(".", seq.GetRange(0, seq.Count - 1));
                var last = seq[seq.Count - 1];

                if (expected.TryGetValue(parent, out var previous))
                {
                    if (last == previous)
                    {
                        Add(issues, "heading_number_dup", p.Index,
                            "第 " + p.Index + " 段编号 " + string.Join(".", seq) + " 与上一处重复", p.Text);
                    }
                    else if (last > previous + 1)
                    {
                        Add(issues, "heading_number_gap", p.Index,
                            "第 " + p.Index + " 段编号从 " + parent + "." + previous + " 跳到 "
                            + string.Join(".", seq) + "，中间断了", p.Text);
                    }
                }
                else if (last > 1 && seq.Count > 1)
                {
                    Add(issues, "heading_number_gap", p.Index,
                        "第 " + p.Index + " 段编号 " + string.Join(".", seq) + " 之前没有 " + parent + ".1", p.Text);
                }

                expected[parent] = last;
            }
        }

        // ── 小工具 ────────────────────────────────────────────

        /// <summary>
        /// 目录陈旧：目录条目数 / 文本与文档里的标题对不上。
        /// <c>TablesOfContents.Add</c> 插入时就会生成条目，但之后标题改动、增删都不会自动重算；
        /// 只有 <c>update_fields</c> 逐个 <c>TablesOfContents[i].Update()</c> 才会刷新（ADR-038）。
        /// </summary>
        private static void CheckToc(dynamic doc, List<ParaInfo> paras, JsonArray issues)
        {
            int tocCount;
            try { tocCount = Convert.ToInt32(doc.TablesOfContents.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return; }

            if (tocCount == 0) return;

            dynamic toc = doc.TablesOfContents[1];
            var upper = 1;
            var lower = 3;
            try
            {
                upper = Convert.ToInt32(toc.UpperHeadingLevel, CultureInfo.InvariantCulture);
                lower = Convert.ToInt32(toc.LowerHeadingLevel, CultureInfo.InvariantCulture);
            }
            catch (Exception) { /* 读不到级别就用默认的 1..3 */ }

            if (upper < 1) upper = 1;
            if (lower < upper || lower > 9) lower = 9;

            string tocText;
            try { tocText = WordTools.Str(toc.Range.Text); }
            catch (Exception) { return; }

            // 目录每条是一段，形如「第一章 总则\t1\r」；去掉末尾空段
            var entries = tocText.Split('\r')
                .Select(s => s.Trim())
                .Where(s => s.Length > 0)
                .ToArray();

            // TOC 条目的样式是「TOC 1 / 目录 1」，不会被标题正则算进来；
            // 表格里的标题也不该进目录，顺手排掉。
            var heads = paras
                .Where(p => !p.InTable)
                .Select(p => new { p.Text, Level = HeadingLevel(p.Style) })
                .Where(x => x.Level >= upper && x.Level <= lower && x.Text.Length > 0)
                .ToArray();

            var missing = heads
                .Where(h => !entries.Any(e => e.StartsWith(h.Text, StringComparison.Ordinal)))
                .ToArray();

            if (entries.Length == heads.Length && missing.Length == 0) return;

            var sample = missing.Length > 0 ? missing[0].Text : string.Empty;
            Add(issues, "toc_stale", 0,
                "目录里有 " + entries.Length + " 条条目，文档里 " + upper + "~" + lower
                + " 级标题有 " + heads.Length + " 个"
                + (missing.Length > 0
                    ? "；「" + missing[0].Text + "」还没进目录"
                    : "；条目数与标题数对不上"),
                sample,
                "toc:1",
                CheckSuggest.Word("toc_stale", new WordOpItem { Op = "update_fields" }));
        }

        /// <summary>连续空段落：删掉它们是安全的，所以给得出可直接提交的 suggest。</summary>
        private static void AddStreak(JsonArray issues, int from, int count, string suffix)
        {
            Add(issues, "empty_paragraph_streak", from,
                "第 " + from + " 段起连续 " + count + " 个空段落" + suffix, "",
                "paragraph:" + from.ToString(CultureInfo.InvariantCulture) + "-"
                    + (from + count - 1).ToString(CultureInfo.InvariantCulture),
                CheckSuggest.Word("empty_paragraph_streak", new WordOpItem
                {
                    Op = "delete_paragraphs",
                    From = from,
                    To = from + count - 1,
                }));
        }

        /// <summary>
        /// 一条 issue。<paramref name="suggest"/> 有值时它是一条能原样塞进
        /// <c>word_apply_ops.ops[]</c> 的 op（由 <see cref="CheckSuggest"/> 序列化契约 record 得来）。
        /// 不给 suggest 就表示「这条没有自动修复」——内容类问题别硬编一条假建议。
        /// </summary>
        private static void Add(JsonArray issues, string rule, int paragraph, string message, string sample,
            string path = null, JsonObject suggest = null)
        {
            var issue = new JsonObject
            {
                ["rule"] = rule,
                ["paragraph"] = paragraph,
                ["message"] = message,
                ["sample"] = sample.Length > 60 ? sample.Substring(0, 60) : sample,
            };

            var pathValue = path ?? (paragraph > 0
                ? "paragraph:" + paragraph.ToString(CultureInfo.InvariantCulture)
                : null);

            if (pathValue is not null) issue["path"] = pathValue;
            if (suggest is not null) issue["suggest"] = suggest;
            issues.Add(issue);
        }

        private static string SafeStyle(dynamic para)
        {
            try { return WordTools.Str(para.Style.NameLocal); }
            catch (Exception) { return string.Empty; }
        }

        private static int HeadingLevel(string style)
        {
            var match = HeadingStyle.Match(style ?? string.Empty);
            return match.Success ? int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) : 0;
        }

        /// <summary>混合字号时 Word 返回 9999999（wdUndefined），这里转成 0 表示"读不出来"。</summary>
        private static float SafeSize(dynamic range)
        {
            try
            {
                float size = range.Font.Size;
                return size > 1000 ? 0 : size;
            }
            catch (Exception)
            {
                return 0;
            }
        }

        /// <summary>wdWithInTable = 12。</summary>
        private static bool InTable(dynamic range)
        {
            try { return Convert.ToBoolean(range.Information(12), CultureInfo.InvariantCulture); }
            catch (Exception) { return false; }
        }
    }
}
