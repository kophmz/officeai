using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json.Nodes;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 修订的读 / 开关 / 决定（ADR-053，方案阶段 3 第 2 项）。
    ///
    /// 三件事一句话：面板上的**修订开关**就是文档级 <c>TrackRevisions</c>（默认关，
    /// 状态以读回为准）；面板上的**汇总条**逐条列 <c>doc.Revisions</c>；用户点接受/拒绝
    /// 时**一次只决定一条**，全部接受/拒绝才走 <c>AcceptAll</c>/<c>RejectAll</c>。
    ///
    /// 两条真机量出来的纪律（ADR-053 探针）：
    /// <list type="number">
    /// <item>每决定一条，后面条目的索引会**前移**（4 条里拒绝第 2 条后，原第 4 条变成第 3 条）。
    ///   所以不能按快照索引批量执行；单条决定前必须重验「还是原来那条」（类型 + 文本签名），
    ///   对不上就如实报「列表已变」并刷新，绝不照旧索引动手。</item>
    /// <item>整段替换正文会产生 insert + delete **两条**修订，只决定一条会留下半截语义。
    ///   这是 Word 的模型，不是缺陷；界面因此逐条列出，不把一次替换折叠成一行。</item>
    /// </list>
    ///
    /// 决定动作包在 <see cref="WordUndoScope"/> 里：逐条接受/拒绝是结构性改动，
    /// journal 反推不了，只能靠 Word 自己那一步撤销栈兜底（ADR-050 同款）。
    /// </summary>
    internal static class WordRevisions
    {
        /// <summary>
        /// 修订消息的唯一入口。WebMessage 与 <c>POST /revisions</c> 都走这里——
        /// "脚本验过的"和"用户点出来的"必须是同一份代码。
        /// </summary>
        public static JsonObject Handle(JsonObject msg)
        {
            var action = msg["action"]?.GetValue<string>() ?? "get";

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

            switch (action)
            {
                case "get":
                    return State(doc, action, null);

                case "track":
                    {
                        var on = Bool(msg, "on");
                        try { doc.TrackRevisions = on; }
                        catch (Exception ex) { return Fail("改不了修订开关：" + ex.Message); }

                        // 读回：不以"我设过了"为准。文档保护 / 兼容模式都可能让它设不上。
                        bool now;
                        try { now = IsTrue(doc.TrackRevisions); }
                        catch (Exception ex) { return Fail("改完读不回来：" + ex.Message); }

                        if (now != on)
                            return Fail("修订开关没能" + (on ? "打开" : "关闭") + "（文档可能被保护了）");

                        return State(doc, action, new JsonObject { ["track"] = now, ["on"] = on });
                    }

                case "decide":
                    return Decide(doc, msg);

                // 批量决定：ids 多选 / 按作者组合
                case "decide_many":
                    return DecideMany(doc, msg);

                default:
                    return Fail("不认识的修订操作：" + action);
            }
        }

        // ── 决定 ──────────────────────────────────────────────────

        private static JsonObject Decide(dynamic doc, JsonObject msg)
        {
            var mode = msg["mode"]?.GetValue<string>() ?? string.Empty;
            if (mode is not ("accept" or "reject")) return Fail("mode 只能是 accept / reject");

            var total = Count(doc);
            if (total == 0) return Fail("现在没有待处理的修订");

            if (Bool(msg, "all"))
            {
                using (WordUndoScope.Begin())
                {
                    if (mode == "accept") doc.Revisions.AcceptAll();
                    else doc.Revisions.RejectAll();
                }

                var left = Count(doc);
                if (left != 0) return Fail("全部" + (mode == "accept" ? "接受" : "拒绝") + "之后还剩 " + left + " 条修订");

                return State(doc, "decide_all", new JsonObject
                {
                    ["mode"] = mode,
                    ["count"] = total,
                });
            }

            var index = Int(msg, "index");
            if (index < 1 || index > total)
            {
                return Stale(doc, "第 " + index + " 条修订已经不在了（现在共 " + total + " 条）");
            }

            int type;
            string text;
            try
            {
                dynamic revision = doc.Revisions[index];
                type = Convert.ToInt32(revision.Type, CultureInfo.InvariantCulture);
                text = WordTools.Clean(WordTools.Str(revision.Range.Text));
            }
            catch (Exception ex)
            {
                return Fail("读不到第 " + index + " 条修订：" + ex.Message);
            }

            /* 重验目标（本项目最容易栽的地方：按过期索引动手）。
             * 页面把 Get 时看到的 type / text 一起送回来，这里比对签名；
             * 对不上说明文档在两次点击之间被改过（包括 AI 又写了一批），
             * 宁可让用户重新看一眼，也不去接受/拒绝"另一条"。 */
            var expectType = NullableInt(msg, "expect_type");
            if (expectType is not null && expectType != type)
                return Stale(doc, "第 " + index + " 条已经换成别的修订了");

            var expectText = msg["expect_text"]?.GetValue<string>();
            if (!string.IsNullOrEmpty(expectText)
                && !SameSignature(expectText!, text))
                return Stale(doc, "第 " + index + " 条的原文已经变了");

            try
            {
                using (WordUndoScope.Begin())
                {
                    dynamic revision = doc.Revisions[index];
                    if (mode == "accept") revision.Accept();
                    else revision.Reject();
                }
            }
            catch (Exception ex)
            {
                return Fail("第 " + index + " 条没能" + (mode == "accept" ? "接受" : "拒绝") + "：" + ex.Message);
            }

            var after = Count(doc);
            if (after >= total)
            {
                // 正常情况决定一条至少让对应修订消失（整段替换的两条不会同时没，所以只判"没减少")
                return Fail("第 " + index + " 条点完之后修订数没变（" + after + " 条），可能没生效");
            }

            return State(doc, "decide", new JsonObject
            {
                ["mode"] = mode,
                ["index"] = index,
                ["kind"] = RevisionView.KindOf(type),
                ["text"] = RevisionView.Clip(text),
                ["count"] = 1,
            });
        }

        /// <summary>
        /// 签名比对：两边都是 <see cref="RevisionView.Clip"/> 的产物（页面把收到的字符串原样送回），
        /// 所以按前缀比就够；用前缀而不是全等，是为了容忍 Word 在决定别的修订后重算段落标记。
        /// </summary>
        /// <summary>
        /// 批量决定（ids 多选 / author 组合）。
        ///
        /// 仍然守 ADR-053 那条纪律：**不按快照索引盲动**。先按身份（类型 + 文本签名）记下目标，
        /// 从大索引往小索引逐条决定（每决定一条后面的索引会前移），每条动手前再读一次当条
        /// 重验签名；对不上就跳过并回进 <c>skipped</c>，绝不"顺手"改到别的条目上。
        /// </summary>
        private static JsonObject DecideMany(dynamic doc, JsonObject msg)
        {
            var mode = msg["mode"]?.GetValue<string>() ?? string.Empty;
            if (mode is not ("accept" or "reject")) return Fail("mode 只能是 accept / reject");

            var author = msg["author"]?.GetValue<string>();
            var wanted = new List<int>();
            if (msg["indexes"] is JsonArray given)
            {
                foreach (var node in given)
                {
                    if (node is JsonValue v && v.TryGetValue<int>(out var n)) wanted.Add(n);
                }
            }

            if (string.IsNullOrWhiteSpace(author) && wanted.Count == 0)
                return Fail("按作者决定给 author，按选中条目决定给 indexes");

            var targets = new List<(int Index, int Type, string Text, string Author)>();
            var total = Count(doc);
            for (var i = 1; i <= total; i++)
            {
                try
                {
                    dynamic revision = doc.Revisions[i];
                    targets.Add((i,
                        Convert.ToInt32(revision.Type, CultureInfo.InvariantCulture),
                        WordTools.Clean(WordTools.Str(revision.Range.Text)),
                        WordTools.Str(revision.Author)));
                }
                catch (Exception) { /* 读不到的条目跳过，不拖累其它决定 */ }
            }

            targets.RemoveAll(t =>
                !(wanted.Contains(t.Index)
                  || (!string.IsNullOrWhiteSpace(author)
                      && string.Equals(t.Author, author, StringComparison.OrdinalIgnoreCase))));

            if (targets.Count == 0) return Stale(doc, "选中的修订已经不在了，列表已刷新");

            targets.Sort((a, b) => b.Index.CompareTo(a.Index));

            var done = 0;
            var skipped = new JsonArray();
            foreach (var target in targets)
            {
                var index = target.Index;
                if (index > Count(doc))
                {
                    skipped.Add(new JsonObject { ["index"] = index, ["reason"] = "索引已经前移" });
                    continue;
                }

                int type;
                string text;
                try
                {
                    dynamic revision = doc.Revisions[index];
                    type = Convert.ToInt32(revision.Type, CultureInfo.InvariantCulture);
                    text = WordTools.Clean(WordTools.Str(revision.Range.Text));
                }
                catch (Exception ex)
                {
                    skipped.Add(new JsonObject { ["index"] = index, ["reason"] = ex.Message });
                    continue;
                }

                if (type != target.Type || !SameSignature(target.Text, text))
                {
                    skipped.Add(new JsonObject { ["index"] = index, ["reason"] = "原文已经变了" });
                    continue;
                }

                try
                {
                    using (WordUndoScope.Begin())
                    {
                        dynamic revision = doc.Revisions[index];
                        if (mode == "accept") revision.Accept();
                        else revision.Reject();
                    }
                    done++;
                }
                catch (Exception ex)
                {
                    skipped.Add(new JsonObject { ["index"] = index, ["reason"] = ex.Message });
                }
            }

            if (done == 0) return Stale(doc, "选中的修订都没能动，列表已刷新");

            return State(doc, "decide_many", new JsonObject
            {
                ["mode"] = mode,
                ["count"] = done,
                ["skipped"] = skipped,
                ["author"] = author,
            });
        }

        private static bool SameSignature(string expected, string actual)
        {
            var want = RevisionView.Clip(expected, RevisionView.SignatureChars).TrimEnd('…');
            var got = RevisionView.Clip(actual, RevisionView.SignatureChars).TrimEnd('…');
            if (want.Length == 0) return true;
            return got.StartsWith(want, StringComparison.Ordinal)
                || want.StartsWith(got, StringComparison.Ordinal);
        }

        // ── 读 ────────────────────────────────────────────────────

        private static JsonObject State(dynamic doc, string action, JsonObject decided)
        {
            bool track;
            try { track = IsTrue(doc.TrackRevisions); }
            catch (Exception) { track = false; }

            var total = Count(doc);
            var items = new JsonArray();
            var shown = Math.Min(total, RevisionView.MaxItems);

            // **别用 doc.Revisions[i] 逐条索引**：Word 每次按索引取都从头枚举一遍，
            // 累计是 O(n²)。实测（200 段文档、真实修订）10 条 0.18s / 30 条 1.28s / 60 条 7.6s，
            // 改成一次枚举（IEnumVARIANT）后 200 条 1.58s。索引仍按枚举顺序给 1..n。
            // 段号只在条数少时逐条算：StartParagraph 是 O(文档段数)，200 条修订实测要 8s
            // （会话里开着 20 个文档时更慢），面板会假死。条数多就**不算**——页面不显示段号，
            // 不猜、也不给错的号。条数少时逐条算很快（几毫秒），不影响体验。
            var exactParagraph = total < 20;
            var index = 0;
            foreach (var raw in (System.Collections.IEnumerable)doc.Revisions)
            {
                index++;
                if (index > shown) break;

                try
                {
                    dynamic revision = raw;
                    var type = Convert.ToInt32(revision.Type, CultureInfo.InvariantCulture);
                    // 每条只取一次 Range：revision.Range 每次都新建一个 COM 对象，取两次是白花钱
                    dynamic range = revision.Range;
                    var text = WordTools.Clean(WordTools.Str(range.Text));
                    var start = Convert.ToInt32(range.Start, CultureInfo.InvariantCulture);

                    items.Add(new JsonObject
                    {
                        ["index"] = index,
                        ["type"] = type,
                        ["kind"] = RevisionView.KindOf(type),
                        ["author"] = WordTools.Str(revision.Author),
                        ["date"] = WordTools.Str(revision.Date),
                        ["text"] = RevisionView.Clip(text),
                        ["paragraph"] = exactParagraph
                            ? WordEditQueue.StartParagraph(doc, start)
                            : 0,
                    });
                }
                catch (Exception ex)
                {
                    WordAddIn.Error("revisions:item", ex);
                }
            }

            var payload = new JsonObject
            {
                ["type"] = "revisions",
                ["ok"] = true,
                ["action"] = action,
                ["track"] = track,
                ["total"] = total,
                ["returned"] = items.Count,
                ["truncated"] = total > shown,
                ["max"] = RevisionView.MaxItems,
                ["items"] = items,
            };

            if (decided != null) payload["decided"] = decided;
            return payload;
        }

        // ── 小工具 ────────────────────────────────────────────────

        private static JsonObject Fail(string message) => new()
        {
            ["type"] = "revisions_error",
            ["ok"] = false,
            ["message"] = message,
        };

        /// <summary>
        /// 目标已不是原来那条。**带上最新状态一起回**：页面拿到就能直接重绘，
        /// 不用再多跑一次 get；用户也不会对着一份过期列表反复点。
        /// </summary>
        private static JsonObject Stale(dynamic doc, string message)
        {
            var state = State(doc, "decide", null);
            state["ok"] = false;
            state["stale"] = true;
            state["message"] = message;
            return state;
        }

        private static int Count(dynamic doc)
        {
            try { return Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return 0; }
        }

        private static bool IsTrue(object value)
        {
            try { return Convert.ToBoolean(value, CultureInfo.InvariantCulture); }
            catch (Exception) { return false; }
        }

        private static bool Bool(JsonObject msg, string key)
        {
            try { return msg[key]?.GetValue<bool>() ?? false; }
            catch (Exception) { return false; }
        }

        private static int Int(JsonObject msg, string key)
        {
            try { return msg[key]?.GetValue<int>() ?? 0; }
            catch (Exception) { return 0; }
        }

        private static int? NullableInt(JsonObject msg, string key)
        {
            try { return msg[key]?.GetValue<int?>(); }
            catch (Exception) { return null; }
        }
    }
}
