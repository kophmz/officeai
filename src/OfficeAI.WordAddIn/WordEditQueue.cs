using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json.Nodes;
using OfficeAI.Core.Model;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 编辑队列的 COM 侧（ADR-052 / 方案 §11.1）。
    ///
    /// ProseMirror 那套用 decoration 当锚点；Word 没有那套 mapping，
    /// 但 <c>Bookmark</c> 是**Range 书签**：前面插段会跟着后移、覆盖的文字删光后
    /// <c>Exists</c> 会变 false。语义对得上，代价是书签生命周期得自己管。
    ///
    /// 三条纪律：
    ///  · 所有方法都必须在 Word 的 STA 线程上跑（调用方统一走 <c>WordThread.Run</c>）；
    ///  · 队列按 <c>FullName</c> 归属，跟着文档走而不是跟着面板走（ADR-048 的延伸）；
    ///  · WebMessage 和 <c>POST /queue</c> 都调 <see cref="Handle"/> 这一份代码——
    ///    "脚本验过的"和"用户点出来的"不能是两套。
    ///
    /// 不做锚点自动重建：书签没了就如实报失效，绝不按旧段落号猜回去。
    /// </summary>
    internal static class WordEditQueue
    {
        private static readonly Dictionary<string, EditQueue> Queues =
            new Dictionary<string, EditQueue>(StringComparer.OrdinalIgnoreCase);

        private static int _nextBookmarkId = 1;

        /// <summary>
        /// 队列消息的唯一入口。返回的对象同时是 WebMessage 载荷与诊断端点的响应体：
        /// 成功 <c>type=queue</c>（consume 时额外带 <c>sent</c> / <c>prompt</c>），
        /// 失败 <c>type=queue_error</c>。
        /// </summary>
        public static JsonObject Handle(JsonObject msg)
        {
            var action = msg["action"]?.GetValue<string>() ?? "list";

            dynamic app;
            dynamic doc;
            try
            {
                app = WordAddIn.App;
                doc = app?.ActiveDocument;
            }
            catch (Exception ex)
            {
                return Fail("读不到当前文档：" + ex.Message);
            }

            if (doc == null) return Fail("当前没有打开的文档");

            Prune(app);
            var queue = For(KeyOf(doc));

            switch (action)
            {
                case "add":
                    {
                        var problem = Add(app, doc, queue, msg["instruction"]?.GetValue<string>() ?? string.Empty);
                        if (problem != null) return Fail(problem);
                        break;
                    }

                case "update":
                    {
                        var problem = queue.Update(QidOf(msg), msg["instruction"]?.GetValue<string>() ?? string.Empty);
                        if (problem != null) return Fail(problem);
                        break;
                    }

                case "remove":
                    {
                        var hit = queue.Find(QidOf(msg));
                        if (hit == null) return Fail("这一条已经不在队列里了");
                        DeleteBookmark(doc, hit.Bookmark);
                        queue.Remove(hit.Qid);
                        break;
                    }

                case "clear":
                    ClearBookmarks(doc, queue);
                    queue.Clear();
                    break;

                case "goto":
                    {
                        var hit = queue.Find(QidOf(msg));
                        if (hit == null) return Fail("这一条已经不在队列里了");
                        try
                        {
                            if (!Convert.ToBoolean(doc.Bookmarks.Exists(hit.Bookmark), CultureInfo.InvariantCulture))
                                return Fail("原文已被删除，跳不过去了");
                            doc.Bookmarks[hit.Bookmark].Range.Select();
                        }
                        catch (Exception ex)
                        {
                            return Fail("跳回原文失败：" + ex.Message);
                        }
                        break;
                    }

                case "compose":
                    {
                        // 只读合成：给验收脚本核对倒序、摘录长度与三条纪律，不改文档也不清队列
                        Refresh(doc, queue);
                        var batch = queue.Compose();
                        if (batch.Count == 0) return Fail("没有可发送的修改（锚点失效或还没写要求）");
                        return State(queue, action, batch.Prompt, batch.Items, batch.Count);
                    }

                case "consume":
                    {
                        // 合并发送：先按**当下**的锚点状态合成一条请求，再把书签与队列一起清掉。
                        // 改完原文就变了，留着书签只会指向错地方。
                        Refresh(doc, queue);
                        var batch = queue.Compose();
                        if (batch.Count == 0) return Fail("没有可发送的修改（锚点失效或还没写要求）");
                        ClearBookmarks(doc, queue);
                        queue.Clear();
                        return State(queue, action, batch.Prompt, batch.Items, batch.Count);
                    }

                case "list":
                    break;

                default:
                    return Fail("不认识的队列操作：" + action);
            }

            Refresh(doc, queue);
            return State(queue, action, null, null, 0);
        }

        /// <summary>加载项卸载时把书签全撤掉，别在用户文档里留垃圾（关掉的文档自然带走了书签）。</summary>
        public static void ClearAll()
        {
            try
            {
                dynamic app = WordAddIn.App;
                if (app == null) return;
                foreach (var queue in Queues.Values) SweepBookmarks(app, queue);
            }
            catch (Exception)
            {
                // 卸载阶段 COM 可能已经断了，别让它挡住退出
            }

            Queues.Clear();
        }

        // ── 加入队列 ──────────────────────────────────────────────

        private static string Add(dynamic app, dynamic doc, EditQueue queue, string instruction)
        {
            var text = (instruction ?? string.Empty).Trim();
            if (text.Length == 0) return "先写一句要改什么";
            if (text.Length > EditQueue.MaxInstructionChars)
                return "一条指令最多 " + EditQueue.MaxInstructionChars + " 字（现在 " + text.Length + " 字）";
            if (queue.Count >= EditQueue.MaxItems)
                return "最多攒 " + EditQueue.MaxItems + " 条，先发一批或者删一条";

            dynamic range;
            string captured;
            int paragraph;
            try
            {
                range = app.Selection.Range;
                captured = AnchorText(WordTools.Str(range.Text));
                if (string.IsNullOrWhiteSpace(captured)) return "还没选中文字，先圈一段再加进队列";
                paragraph = StartParagraph(doc, Convert.ToInt32(range.Start, CultureInfo.InvariantCulture));
            }
            catch (Exception ex)
            {
                return "读选区失败：" + ex.Message;
            }

            var name = NextFreeName(doc);
            try
            {
                doc.Bookmarks.Add(name, range);
            }
            catch (Exception ex)
            {
                return "锚点没建起来：" + ex.Message;
            }

            var problem = queue.Add(name, text, captured, paragraph, captured);
            if (problem != null)
            {
                DeleteBookmark(doc, name);
                return problem;
            }

            WordAddIn.Log("queue_add", row =>
            {
                row["qid"] = queue.Items[queue.Count - 1].Qid;
                row["bookmark"] = name;
                row["paragraph"] = paragraph;
                row["chars"] = captured.Length;
            });
            return null;
        }

        /// <summary>书签名带双下划线前缀，避开用户自己起的；同名会静默覆盖，所以先查一遍。</summary>
        private static string NextFreeName(dynamic doc)
        {
            for (var guard = 0; guard < 10000; guard++)
            {
                var name = EditQueue.BookmarkPrefix + (_nextBookmarkId++).ToString(CultureInfo.InvariantCulture);
                bool exists;
                try { exists = Convert.ToBoolean(doc.Bookmarks.Exists(name), CultureInfo.InvariantCulture); }
                catch (Exception) { exists = false; }
                if (!exists) return name;
            }

            return EditQueue.BookmarkPrefix + Guid.NewGuid().ToString("N").Substring(0, 8);
        }

        /// <summary>
        /// 起始段落号。COM 没有稳定的"字符偏移 → 段号"，所以先找到所在段的段首，
        /// 再数前面有几段。直接数 <c>Range(0,start).Paragraphs.Count</c> 在选区落在段中间时
        /// 会多数一段（那段会被算成半段）。
        /// </summary>
        internal static int StartParagraph(dynamic doc, int start)
        {
            try
            {
                if (start <= 0) return 1;
                int paraStart = Convert.ToInt32(
                    doc.Range(start, start).Paragraphs[1].Range.Start, CultureInfo.InvariantCulture);
                if (paraStart <= 0) return 1;
                int before = Convert.ToInt32(
                    doc.Range(0, paraStart).Paragraphs.Count, CultureInfo.InvariantCulture);
                return before + 1;
            }
            catch (Exception)
            {
                return 0;
            }
        }

        // ── 失效判定 ──────────────────────────────────────────────

        /// <summary>每次 list 都按文档现状重读：书签跟着文字走，段落号也会跟着漂。</summary>
        private static void Refresh(dynamic doc, EditQueue queue)
        {
            foreach (var item in queue.Items)
            {
                try
                {
                    var exists = Convert.ToBoolean(doc.Bookmarks.Exists(item.Bookmark), CultureInfo.InvariantCulture);
                    if (!exists)
                    {
                        item.Alive = false;
                        item.Text = item.CapturedText;
                        continue;
                    }

                    dynamic range = doc.Bookmarks[item.Bookmark].Range;
                    var raw = WordTools.Str(range.Text);
                    var skip = LeadingBlank(raw);
                    var text = WordTools.Clean(raw.Substring(skip));
                    item.Alive = !string.IsNullOrWhiteSpace(text);
                    item.Text = item.Alive ? text : item.CapturedText;

                    /* 段号必须从书签里**第一个非空字符**算起，不能用 Range.Start。
                     * 真机量过：在书签起始边界插一段，Word 会把那个空段吞进书签
                     * （Start 不变、Text 前面多一个 \r），照 Start 算就会把模型
                     * 指到刚插进来的空段上。跳掉前导段落标记才指向真正要改的那段。 */
                    item.Paragraph = StartParagraph(doc,
                        Convert.ToInt32(range.Start, CultureInfo.InvariantCulture) + skip);
                }
                catch (Exception)
                {
                    item.Alive = false;
                    item.Text = item.CapturedText;
                }
            }
        }

        /// <summary>锚点文本：前后都去掉段落标记。前面那一段是边界插入时 Word 吞进来的空段。</summary>
        internal static string AnchorText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return WordTools.Clean(raw.Substring(LeadingBlank(raw)));
        }

        private static int LeadingBlank(string raw)
        {
            var skip = 0;
            while (skip < raw.Length && IsBlank(raw[skip])) skip++;
            return skip;
        }

        private static bool IsBlank(char c) =>
            c == '\r' || c == '\n' || c == '\a' || c == ' ' || c == '\t';

        // ── 书签清理 ──────────────────────────────────────────────

        private static void ClearBookmarks(dynamic doc, EditQueue queue)
        {
            foreach (var item in queue.Items) DeleteBookmark(doc, item.Bookmark);
        }

        private static void DeleteBookmark(dynamic doc, string name)
        {
            try
            {
                if (Convert.ToBoolean(doc.Bookmarks.Exists(name), CultureInfo.InvariantCulture))
                    doc.Bookmarks[name].Delete();
            }
            catch (Exception)
            {
                // 文档可能已经被关掉；书签随文档消失，不必再管
            }
        }

        /// <summary>文档关了 / 另存为换了名字：按书签名去还开着的文档里扫一遍并删掉。</summary>
        private static void SweepBookmarks(dynamic app, EditQueue queue)
        {
            try
            {
                int count = Convert.ToInt32(app.Documents.Count, CultureInfo.InvariantCulture);
                foreach (var item in queue.Items)
                {
                    for (var i = 1; i <= count; i++)
                    {
                        dynamic candidate = app.Documents[i];
                        if (Convert.ToBoolean(candidate.Bookmarks.Exists(item.Bookmark), CultureInfo.InvariantCulture))
                        {
                            candidate.Bookmarks[item.Bookmark].Delete();
                            break;
                        }
                    }
                }
            }
            catch (Exception)
            {
                // 拿不到文档清单就别硬删；关闭的文档本来就带走了书签
            }
        }

        /// <summary>
        /// 队列按文档归属：本文档关掉后条目扔掉（书签先尽力扫掉），
        /// 切到别的文档再切回来时，队列和书签都还在原处。
        /// </summary>
        private static void Prune(dynamic app)
        {
            if (Queues.Count == 0) return;

            var open = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                int count = Convert.ToInt32(app.Documents.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count; i++) open.Add(KeyOf(app.Documents[i]));
            }
            catch (Exception)
            {
                return; // 清单读不到就不动，别误删用户还在编辑的队列
            }

            var stale = new List<string>();
            foreach (var key in Queues.Keys)
                if (!open.Contains(key)) stale.Add(key);

            foreach (var key in stale)
            {
                SweepBookmarks(app, Queues[key]);
                Queues.Remove(key);
            }
        }

        // ── 小工具 ────────────────────────────────────────────────

        private static EditQueue For(string key)
        {
            if (!Queues.TryGetValue(key, out var queue))
            {
                queue = new EditQueue();
                Queues[key] = queue;
            }
            return queue;
        }

        private static string KeyOf(dynamic doc)
        {
            try
            {
                var full = WordTools.Str(doc.FullName);
                return string.IsNullOrWhiteSpace(full) ? WordTools.Str(doc.Name) : full;
            }
            catch (Exception)
            {
                return "<unknown>";
            }
        }

        private static int QidOf(JsonObject msg)
        {
            try { return msg["qid"]?.GetValue<int>() ?? 0; }
            catch (Exception) { return 0; }
        }

        private static JsonObject State(EditQueue queue, string action, string prompt, JsonArray sent, int sentCount)
        {
            var state = queue.ToJson();
            var result = new JsonObject
            {
                ["type"] = "queue",
                ["ok"] = true,
                ["action"] = action,
                ["items"] = state["items"]?.DeepClone(),
                ["count"] = state["count"]?.DeepClone(),
                ["max"] = state["max"]?.DeepClone(),
                ["sendable"] = state["sendable"]?.DeepClone(),
            };

            if (prompt != null) result["prompt"] = prompt;
            if (sent != null)
            {
                result["sent"] = sent;
                result["sent_count"] = sentCount;
            }
            return result;
        }

        private static JsonObject Fail(string message) => new()
        {
            ["type"] = "queue_error",
            ["ok"] = false,
            ["message"] = message,
        };
    }
}
