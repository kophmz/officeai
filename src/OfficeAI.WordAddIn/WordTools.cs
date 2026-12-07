using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Tools;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 的工具执行层。**工具定义、校验、schema 全部来自 Contracts/Core**，
    /// 这里只负责"把这个 op 落到 COM 上"——和 Excel 侧 <c>ExcelTools</c> 同一个位置，
    /// 但寻址是段落索引，不是 A1。
    ///
    /// 现状（ADR-028/029/030/034/039/040 之后）：8 个工具全部接上——
    /// 读 4 个、写批 <c>word_apply_ops</c>（29 个 op，其中 2 个撤销专用）、<c>undo</c>、
    /// <c>check_document</c>（11 条规则）、<c>load_guide</c>（5 份 Word 指南，与 Excel 共用执行体）。
    /// 宿主是纯 COM，段落索引 1-based。
    /// 工具清单与 schema 仍只从 <c>ToolRegistry</c> 出，这里不另写一份。
    /// </summary>
    internal static class WordTools
    {
        public static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

        /// <summary>
        /// 附件库。与 Excel **同一份 Core 实现、同一个目录**（ADR-051）：
        /// 页面也是同一份，落盘形状与分页语义两边必须一模一样。
        /// </summary>
        internal static readonly Attachments Files = new Attachments(AppPaths.DataDir);

        public static ToolEnvelope Execute(ToolCall call)
        {
            JsonNode args;
            try
            {
                args = string.IsNullOrWhiteSpace(call.ArgumentsJson) ? null : JsonNode.Parse(call.ArgumentsJson);
            }
            catch (Exception ex)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "参数不是合法 JSON：" + ex.Message,
                    "重新生成一次参数；字符串要带引号");
            }

            var invalid = Registry.TryBind(call.Name, args, out var bound);
            if (invalid != null) return invalid;

            try
            {
                switch (call.Name)
                {
                    case "read_document":
                        return ReadDocument((ReadDocumentArgs)bound!);

                    case "read_blocks":
                        return ReadBlocks((ReadBlocksArgs)bound!);

                    case "word_probe":
                        return Probe();

                    case "list_comments":
                        return ListComments((ListCommentsArgs)bound!);

                    case "read_attachment":
                        return ReadAttachment((ReadAttachmentArgs)bound!);

                    case "word_apply_ops":
                        return WordOps.Apply((WordApplyOpsArgs)bound!);

                    case "undo":
                        return WordOps.Undo((UndoArgs)bound!);

                    case "check_document":
                        return WordCheck.CheckDocument((CheckDocumentArgs)bound!);

                    case "load_guide":
                        return GuideCatalog.LoadForTool(((LoadGuideArgs)bound!).Guides, ToolHosts.Word);

                    default:
                        return Registry.UnknownTool(ToolHosts.Word, call.Name);
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("tool:" + call.Name, ex);
                return ToolEnvelope.Failure(
                    ErrorCodes.Internal,
                    call.Name + " 执行失败：" + ex.Message,
                    "把这句话告诉用户；不要重复调同一个工具");
            }
        }

        // ── read_document ─────────────────────────────────────────

        private static ToolEnvelope ReadDocument(ReadDocumentArgs args)
        {
            dynamic app = App();
            dynamic doc = app.ActiveDocument;
            if (doc == null)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "当前没有打开的文档",
                    "先在 Word 里打开一个文档");
            }

            // 按类别读（ADR-046）：给了 section 就只回那一类，下面的概要一条都不算。
            // 不传 section 时原路径完全不变，默认回包体积不涨。
            if (args.EffectiveSection is not null) return WordSectionRead.Read(doc, args);

            int total = Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture);
            var offset = Math.Min(args.EffectiveOffset, total);
            var take = Math.Min(args.EffectiveMaxParagraphs, Math.Max(0, total - offset));

            var lines = new List<string>();
            var paraArray = new JsonArray();

            for (var i = 0; i < take; i++)
            {
                var index = offset + i + 1;
                dynamic para = doc.Paragraphs[index];
                dynamic range = para.Range;

                string text = Clean(Str(range.Text));
                string style = StyleOf(para);
                string preview = text.Length > 80 ? text.Substring(0, 80) : text;

                lines.Add(index + "|" + style + "|" + preview.Replace("\r", " ").Replace("\n", " "));
                paraArray.Add(new JsonObject
                {
                    ["index"] = index,
                    ["style"] = style,
                    ["preview"] = preview,
                    ["length"] = text.Length,
                });
            }

            // 全文统计走 ComputeStatistics：Characters.Count 在大文档上要数分钟（Word 会重排版）
            var detail = new JsonObject
            {
                ["paragraphs_total"] = total,
                ["offset"] = offset,
                ["returned"] = take,
                ["truncated"] = offset + take < total,
                ["next_offset"] = offset + take < total ? offset + take : (int?)null,
                ["words"] = Stat(doc, 0),
                ["characters"] = Stat(doc, 3),
                ["pages"] = Stat(doc, 2),
                ["name"] = Str(doc.Name),
                ["path"] = TryStr(() => Str(doc.FullName)),
                ["compatibility_mode"] = TryInt(() => Convert.ToInt32(doc.CompatibilityMode, CultureInfo.InvariantCulture)),
                ["selection"] = SelectionInfo(app),
                ["blocks"] = paraArray,
            };

            if (args.EffectiveIncludeTables) detail["tables"] = Tables(doc);
            if (args.EffectiveIncludeHeaders) detail["headers"] = Headers(doc);

            string header = "文档 " + Str(doc.Name) + "：" + total + " 段"
                + (take < total ? "（本次给第 " + (offset + 1) + "~" + (offset + take) + " 段）" : "")
                + "；" + detail["words"] + " 词 / " + detail["characters"] + " 字符";

            return ToolEnvelope.Success("read_document", [header, .. lines], detail);
        }

        private static JsonArray Tables(dynamic doc)
        {
            var array = new JsonArray();
            try
            {
                int count = Convert.ToInt32(doc.Tables.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count && i <= 12; i++)
                {
                    dynamic table = doc.Tables[i];
                    int rows = Convert.ToInt32(table.Rows.Count, CultureInfo.InvariantCulture);
                    int cols = Convert.ToInt32(table.Columns.Count, CultureInfo.InvariantCulture);

                    string first = Clean(Str(table.Cell(1, 1).Range.Text));
                    array.Add(new JsonObject
                    {
                        ["index"] = i,
                        ["rows"] = rows,
                        ["cols"] = cols,
                        ["first_cell"] = first,
                    });
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("tables", ex);
            }

            return array;
        }

        private static JsonObject Headers(dynamic doc)
        {
            var result = new JsonObject();
            try
            {
                dynamic section = doc.Sections[1];
                result["header"] = Clean(Str(section.Headers[1].Range.Text));
                result["footer"] = Clean(Str(section.Footers[1].Range.Text));
            }
            catch (Exception ex)
            {
                WordAddIn.Error("headers", ex);
            }

            return result;
        }

        /// <summary>选区 chip 预览的上限（400）。由宿主截好，页面不再截第二遍。</summary>
        internal const int ScopePreviewChars = 400;

        /// <summary>选区原文，统一出口：read_document / 上下文 / chip 都从这儿取。</summary>
        private static string SelectionText(dynamic app, int maxChars)
        {
            try
            {
                string text = Clean(Str(app.Selection.Range.Text));
                return text.Length > maxChars ? text.Substring(0, maxChars) : text;
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }

        private static JsonObject SelectionInfo(dynamic app)
        {
            try
            {
                dynamic range = app.Selection.Range;
                var start = Convert.ToInt32(range.Start, CultureInfo.InvariantCulture);
                var end = Convert.ToInt32(range.End, CultureInfo.InvariantCulture);

                return new JsonObject
                {
                    ["start"] = start,
                    ["end"] = end,
                    ["length"] = end - start,
                    ["text"] = SelectionText(app, 200),
                };
            }
            catch (Exception)
            {
                return new JsonObject { ["text"] = "" };
            }
        }

        /// <summary>
        /// 页面选区 chip 的数据（ADR-051）。**只给事实**，中文文案在页面 T 表里写死；
        /// 不在这里拼「已选中 N 字」，两个宿主就不会各说一套。
        /// </summary>
        public static JsonObject DescribeSelection()
        {
            try
            {
                dynamic range = App().Selection.Range;
                var start = Convert.ToInt32(range.Start, CultureInfo.InvariantCulture);
                var end = Convert.ToInt32(range.End, CultureInfo.InvariantCulture);
                var text = SelectionText(App(), ScopePreviewChars);

                return new JsonObject
                {
                    ["host"] = ToolHosts.Word,
                    ["has"] = text.Trim().Length > 0,
                    ["chars"] = end - start,
                    ["text"] = text,
                    ["start"] = start,
                    ["end"] = end,
                };
            }
            catch (Exception ex)
            {
                WordAddIn.Error("describe_selection", ex);
                return new JsonObject
                {
                    ["host"] = ToolHosts.Word,
                    ["has"] = false,
                    ["chars"] = 0,
                    ["text"] = string.Empty,
                };
            }
        }

        /// <summary>
        /// chip 上的 ×：把选区折叠成光标（clearScopeSelection）。
        /// 不选中任何文字时模型就按全文理解，这是用户点 × 的明确意图。
        /// </summary>
        public static void CollapseSelection()
        {
            try
            {
                dynamic selection = App().Selection;
                var end = Convert.ToInt32(selection.Range.End, CultureInfo.InvariantCulture);
                selection.SetRange(end, end);
            }
            catch (Exception ex)
            {
                WordAddIn.Error("collapse_selection", ex);
            }
        }

        // ── read_attachment ────────────────────────────────────────

        /// <summary>
        /// 读附件的一页。**不碰 Word**（文件在 users/attachments 下），
        /// 与 Excel 共用 Core/Attachments 的那一份实现（ADR-051）。
        /// </summary>
        private static ToolEnvelope ReadAttachment(ReadAttachmentArgs args) => Files.ReadForTool(args);

        // ── read_blocks ────────────────────────────────────────────

        private static ToolEnvelope ReadBlocks(ReadBlocksArgs args)
        {
            dynamic app = App();
            dynamic doc = app.ActiveDocument;
            if (doc == null)
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先打开一个文档");
            }

            int total = Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture);
            var indexes = args.ResolveIndexes();
            var budget = args.EffectiveMaxChars;

            var blocks = new JsonArray();
            var lines = new List<string>();
            var used = 0;
            var truncatedAt = (int?)null;

            foreach (var index in indexes)
            {
                if (index > total)
                {
                    lines.Add("（第 " + index + " 段不存在，文档只有 " + total + " 段）");
                    break;
                }

                dynamic para = doc.Paragraphs[index];
                string text = Clean(Str(para.Range.Text));

                if (used + text.Length > budget)
                {
                    truncatedAt = index;
                    break;
                }

                used += text.Length;
                blocks.Add(new JsonObject
                {
                    ["index"] = index,
                    ["style"] = StyleOf(para),
                    ["text"] = text,
                });
            }

            var detail = new JsonObject
            {
                ["returned"] = blocks.Count,
                ["chars"] = used,
                ["truncated"] = truncatedAt != null,
                ["next_from"] = truncatedAt,
                ["blocks"] = blocks,
            };

            lines.Insert(0, "读回 " + blocks.Count + " 段 / " + used + " 字符"
                + (truncatedAt != null ? "（超出 max_chars，从第 " + truncatedAt + " 段起没读）" : ""));

            return ToolEnvelope.Success("read_blocks", lines, detail);
        }

        // ── list_comments ──────────────────────────────────────────

        private static ToolEnvelope ListComments(ListCommentsArgs args)
        {
            dynamic app = App();
            dynamic doc = app.ActiveDocument;
            if (doc == null)
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先打开一个文档");
            }

            var array = new JsonArray();
            var lines = new List<string>();

            try
            {
                int count = Convert.ToInt32(doc.Comments.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count; i++)
                {
                    dynamic comment = doc.Comments[i];
                    string author = TryStr(() => Str(comment.Author));
                    string scope = Clean(Str(comment.Scope.Text));
                    string text = Clean(Str(comment.Range.Text));

                    // ADR-041：Done 是线程级（改一条整条线程一起翻），
                    // Ancestor 指向主批注的 Index；顶层集合里回复与主批注混排。
                    bool done = TryBool(() => comment.Done);
                    int? replyTo = null;
                    try
                    {
                        dynamic ancestor = comment.Ancestor;
                        if (ancestor != null)
                        {
                            replyTo = Convert.ToInt32(ancestor.Index, CultureInfo.InvariantCulture);
                        }
                    }
                    catch (Exception) { /* 主批注没有 Ancestor，或该版本不暴露 */ }

                    array.Add(new JsonObject
                    {
                        ["index"] = i,
                        ["author"] = author,
                        ["scope"] = scope.Length > 60 ? scope.Substring(0, 60) : scope,
                        ["text"] = text,
                        ["done"] = done,
                        ["is_reply"] = replyTo.HasValue,
                        ["reply_to"] = replyTo,
                    });

                    lines.Add(i + "｜" + author + "｜" + (done ? "[已解决]" : string.Empty)
                        + (replyTo.HasValue ? "[回复#" + replyTo + "]" : string.Empty) + text);
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("list_comments", ex);
            }

            lines.Insert(0, "共 " + array.Count + " 条批注");
            return ToolEnvelope.Success("list_comments", lines, new JsonObject { ["count"] = array.Count, ["comments"] = array });
        }

        // ── word_probe ─────────────────────────────────────────────

        /// <summary>
        /// 纯 COM 加载项没有 API 版本矩阵可问，这里回报"这台 Word 实际有什么"：
        /// 版本、是否开着文档、目录 / 批注 / 域 / 节是否可用、段落数。
        /// 契约里的 description 与这里必须同口径（模型看的是 description）。
        /// </summary>
        private static ToolEnvelope Probe()
        {
            dynamic app = App();
            dynamic doc = null;
            try { doc = app.ActiveDocument; } catch (Exception) { }

            var detail = new JsonObject
            {
                ["host"] = "word",
                ["integration"] = "com",
                ["name"] = TryStr(() => Str(app.Name)),
                ["version"] = TryStr(() => Str(app.Version)),
                ["build"] = TryStr(() => Str(app.Build)),
                ["has_document"] = doc != null,
                ["word_api"] = "n/a（COM 加载项）",
            };

            if (doc != null)
            {
                detail["tables_of_contents"] = TryBool(() => doc.TablesOfContents != null);
                detail["comments"] = TryBool(() => doc.Comments != null);
                detail["fields"] = TryBool(() => doc.Fields != null);
                detail["paragraphs"] = TryInt(() => Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture));
                detail["sections"] = TryInt(() => Convert.ToInt32(doc.Sections.Count, CultureInfo.InvariantCulture));
                detail["comment_count"] = TryInt(() => Convert.ToInt32(doc.Comments.Count, CultureInfo.InvariantCulture));
                detail["revision_count"] = TryInt(() => Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture));
                detail["track_revisions"] = TryBool(() => doc.TrackRevisions);
            }

            // 这几行必须显式声明成 string：Str(app.Version) 是动态调用，
            // 返回值在编译期是 dynamic，`new[] { ... }` 会被推断成 dynamic[]
            string version = Str(app.Version);
            string docName = doc == null ? "（未打开）" : Str(doc.Name);
            var lines = new[]
            {
                "Word " + version + "（COM 加载项）",
                "文档：" + docName,
                "可写：是（word_apply_ops / undo）",
            };

            return ToolEnvelope.Success("word_probe", lines, detail);
        }

        // ── 现场信息（给提示词的「当前上下文」） ──────────────────

        /// <summary>
        /// 拼给模型的现场：**一行**足够（文档名 + 段落数 + 选区），再加附件清单。
        /// 要看全文档让模型自己调 read_document——每轮替它算一遍是白花 COM 时间。
        ///
        /// 选区原文用 &lt;sel&gt; 标出来（ADR-051，选区上下文注入）：
        /// 模型不用先读一遍文档才知道「这段」指哪儿，也不会把改写扩到全文。
        /// 附件段从 <see cref="Attachments.Context"/> 出，和 Excel 是同一份，别在这里手拼。
        /// </summary>
        public static string BuildContext(string scopeText = null, int scopeChars = -1)
        {
            try
            {
                var parts = new List<string>();
                dynamic doc = App().ActiveDocument;

                if (doc != null)
                {
                    var text = new StringBuilder();
                    text.AppendLine("## 当前现场");
                    text.AppendLine("- 文档：" + Str(doc.Name)
                        + "（" + Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture) + " 段）");

                    /* 选区默认读当前；「重新生成」会传进来上一轮那一刻的快照（ADR-054）——
                     * 重新生成说的是"同一个问题再答一次"，那时用户选的可能是别处，
                     * 重读当前选区会让模型对着另一段文字回答。 */
                    var scope = DescribeSelection();
                    var selected = scopeText ?? (scope["text"]?.GetValue<string>() ?? string.Empty);
                    var chars = scopeChars >= 0 ? scopeChars : (scope["chars"]?.GetValue<int>() ?? 0);
                    var hasScope = selected.Trim().Length > 0;

                    text.AppendLine("- 当前选区：" + (hasScope ? chars + " 字" : "（空）"));
                    if (hasScope)
                    {
                        text.AppendLine("<sel>" + selected + "</sel>");
                        text.AppendLine("- <sel> 里是用户选中的文字；说「这段 / 选中的」时默认只改它，别扩到全文。");
                    }

                    /* 修订开关是文档级真值（ADR-053）：开着的时候 AI 的写入只是"落了修订"，
                     * 不能说成已定稿；话术只在 WordHostBoundaries 一处定义。 */
                    var tracking = false;
                    var revisions = 0;
                    try
                    {
                        tracking = Convert.ToBoolean(doc.TrackRevisions, CultureInfo.InvariantCulture);
                        revisions = Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture);
                    }
                    catch (Exception)
                    {
                        tracking = false;
                        revisions = 0;
                    }

                    text.AppendLine("- " + WordHostBoundaries.RevisionStateLine(tracking)
                        + (revisions > 0 ? "文档现在挂着 " + revisions + " 条未处理的修订。" : string.Empty));

                    parts.Add(text.ToString());
                }

                var attachments = Files.Context();
                if (attachments is not null) parts.Add(attachments);

                return parts.Count == 0 ? null! : string.Join("\n\n", parts);
            }
            catch (Exception ex)
            {
                WordAddIn.Error("build_context", ex);
                return null!;
            }
        }

        // ── 小工具 ────────────────────────────────────────────────

        private static dynamic App()
        {
            // 优先用加载项自己拿到的 Application（同进程、同一实例）；
            // GetActiveObject 只在极端情况下兜底——多开 Word 时它会拿到别人的。
            var app = WordAddIn.App;
            if (app != null) return app;

            return System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
        }

        /// <summary>Paragraph 的样式名。混合样式会抛 COM 异常，那就报"混合"。</summary>
        private static string StyleOf(dynamic para)
        {
            try { return Str(para.Style.NameLocal); }
            catch (Exception) { return "（混合）"; }
        }

        /// <summary>Word 的段落文本末尾带 \r（\r\a 是表格单元格结束符），对外一律去掉。</summary>
        internal static string Clean(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.TrimEnd('\r', '\n', '\a', ' ');
        }

        internal static string Clip(string text, int max) =>
            text.Length <= max ? text : text.Substring(0, max) + "…";

        internal static string Str(object value)
        {
            if (value == null || value is DBNull) return string.Empty;
            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        internal static string TryStr(Func<string> read)
        {
            try { return read(); } catch (Exception) { return string.Empty; }
        }

        internal static int? TryInt(Func<int> read)
        {
            try { return read(); } catch (Exception) { return null; }
        }

        internal static bool TryBool(Func<bool> read)
        {
            try { return read(); } catch (Exception) { return false; }
        }

        /// <summary>wdStatisticWords=0 / wdStatisticPages=2 / wdStatisticCharacters=3</summary>
        private static int? Stat(dynamic doc, int which)
        {
            try { return Convert.ToInt32(doc.ComputeStatistics(which), CultureInfo.InvariantCulture); }
            catch (Exception) { return null; }
        }
    }
}
