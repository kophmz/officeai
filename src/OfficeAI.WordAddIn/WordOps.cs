using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 的写批：<c>word_apply_ops</c> 的执行层。
    ///
    /// 结构与 Excel 的 <see cref="OfficeAI.ExcelAddIn.ExcelOps"/> 完全一致（规划 → 确认 → 执行 →
    /// 回读），因为规矩是同一套：
    /// 1. **段落索引全部按"批前状态"解释**——所以结构性 op（插段/删段/插表/插目录）必须最后一条，
    ///    这条在 <see cref="WordApplyOpsArgs.Preflight"/> 里开流前就拦掉了；
    /// 2. 覆盖已有正文不问人（和 Excel 同一条规矩，ADR-049/050）：快照进 journal，
    ///    结构性改动靠 Word 自己的撤销单元退，回执给宿主撤销批号；
    /// 3. `dry_run` 与真实执行共用同一份 plan。
    ///
    /// 与 Excel 不同的地方只有一个：**改文字会丢段内局部格式**。
    /// 用 `Range.Text = ...` 是整段替换，段内某几个字上的加粗/颜色会跟正文一起被抹平；
    /// 而 `Find` 只替换命中的那几处，能保住格式。所以 replace_text 走 Find，不走字符串替换。
    /// </summary>
    internal static class WordOps
    {
        // WdHeaderFooterIndex / WdFieldType / WdSectionBreak / WdCollapse 的数值常量。
        // 全按真机探测结果写死，不用 Application 的枚举（中文 Word 的 late binding 更认数字）。
        private const int WdHeaderFooterPrimary = 1;
        private const int WdHeaderFooterFirstPage = 2;
        private const int WdHeaderFooterEvenPages = 3;
        private const int WdFieldPage = 33;
        private const int WdFieldNumPages = 26;
        private const int WdCollapseStart = 1;
        private const double PointsPerCm = 72.0 / 2.54;

        private sealed class OpPlan
        {
            internal WordOpItem Op;
            internal int Index;
            internal bool Ok = true;

            /// <summary>
            /// 会盖掉 / 带走已有内容。**不拦**（<see cref="Record"/> 已拍，改错了靠撤销退），
            /// 只进回包让界面能写「已应用 N 项，其中 M 项覆盖了原有内容」。
            ///
            /// 删段 / 删表行列 / 接受或拒绝全部修订也在这类里（ADR-050）：这几类 journal
            /// 反推不了，但 Word 把它们包在同一个自定义撤销单元里，宿主撤销一步就能退；
            /// 回执给的 <see cref="WordUndoUnit.HostIdKey"/> 让面板的撤销按钮也退得动。
            /// </summary>
            internal bool Overwrites;

            internal string Code;
            internal string Message;
            internal string Suggestion;
            internal string Text;
            internal JsonObject Record;
        }

        /* 宿主撤销批号（ADR-050）：只对**最近一批**有效——Word 的撤销栈没有历史，
         * 退只能退最后一步。所以这里只留一份；新批覆盖后旧批号一律被拒，
         * 不会出现"点了撤销把两批一起退掉"。
         *
         * 记指纹（字数 + 段数）是为了判断「这批改完之后，文档又被编辑过没有」：
         * 变过就不自动退——盲退一步会把用户自己的编辑退掉，而静默改错比撤不干净更糟。
         * 指纹只在本进程内有效；加载项重启后批号自然失效，按钮点下去会如实报错。 */
        private static readonly object HostUndoGate = new object();
        private static string _hostUndoId;
        private static string _hostUndoDigest;
        private static int _hostUndoChars = -1;      // 只给失败 detail 做诊断，不再当判据
        private static int _hostUndoParagraphs = -1;

        /* 本轮落了多少个撤销单元（ADR-054）。面板的「回滚」要一次退整轮，
         * 而 Word 只能按步数退（`Undo(n)`），所以这个数必须自己数准：
         * 探针实测 `Undo` 给多了**不报错，直接把文档清空**（`Undo(20)` 只剩一个空段）。
         *
         * 一轮 chat 里可能落好几批（模型分几次调 apply_ops），每批一个单元，
         * 所以要累加；换文档就归零——不同文档的撤销栈是两回事。
         * 只在内存里：加载项重启后回退点上的 units 会因为指纹对不上而被拒。 */
        private static string _writeUnitsDoc;
        private static int _writeUnits;

        private static void NoteWriteUnit(string docKey)
        {
            lock (HostUndoGate)
            {
                if (!string.Equals(_writeUnitsDoc, docKey, StringComparison.Ordinal))
                {
                    _writeUnitsDoc = docKey;
                    _writeUnits = 0;
                }

                _writeUnits++;
            }
        }

        /// <summary>文档标识，只用来判断"是不是同一份文档"——换了文档，撤销单元数必须归零。</summary>
        private static string DocKeyOf(dynamic doc)
        {
            try
            {
                var full = Convert.ToString(doc.FullName, CultureInfo.InvariantCulture);
                if (!string.IsNullOrWhiteSpace(full)) return full;

                return Convert.ToString(doc.Name, CultureInfo.InvariantCulture) ?? string.Empty;
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }

        /// <summary>本轮累计的撤销单元数。面板在 chat 收尾时取走，写进回退点。</summary>
        public static int WriteUnits
        {
            get
            {
                lock (HostUndoGate) return _writeUnits;
            }
        }

        /// <summary>一轮开始前清零。必须由面板在**跑模型之前**调用，否则上一轮的数会累进来。</summary>
        public static void ResetWriteUnits()
        {
            lock (HostUndoGate)
            {
                _writeUnits = 0;
                _writeUnitsDoc = null;
            }
        }

        /// <summary>
        /// 全文指纹（SHA256 前 16 位十六进制）。
        ///
        /// 为什么不用「字数 + 段数」：同长度的替换拦不住，而那正是改写最常见的样子
        /// （把一段换成另一段，字数刚好一样）。回滚是**不可撤销的破坏性动作**，
        /// 判据不能这么松。
        ///
        /// 只覆盖正文 <c>Content.Text</c>：表格里的文字算在正文里，页眉页脚、批注、脚注不算。
        /// 够用——回退点要防的是「这一轮之后有人改过正文」，不是做文档校验和。
        /// </summary>
        public static string DocumentDigest(dynamic doc)
        {
            if (doc == null) return null;

            try
            {
                var text = WordTools.Str(doc.Content.Text);
                using (var sha = System.Security.Cryptography.SHA256.Create())
                {
                    var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(text ?? string.Empty));
                    var sb = new StringBuilder(16);
                    for (var i = 0; i < 8; i++) sb.Append(bytes[i].ToString("x2", CultureInfo.InvariantCulture));
                    return sb.ToString();
                }
            }
            catch (Exception ex)
            {
                WordAddIn.Error("document_digest", ex);
                return null;
            }
        }

        /// <summary>
        /// 当前文档的指纹快照，给面板写「回退点」用（ADR-054）。
        /// 只能读、不改文档；读不到就返回空对象，调用方据此不挂按钮（而不是挂一个点不动的）。
        /// </summary>
        public static JsonObject Snapshot()
        {
            var row = new JsonObject();

            dynamic doc;
            try { doc = ActiveDocument(); }
            catch (Exception) { doc = null; }

            if (doc == null) return row;

            var digest = DocumentDigest(doc);
            if (string.IsNullOrEmpty(digest)) return row;

            row["digest"] = digest;
            row["chars"] = SafeChars(doc);
            row["paragraphs"] = TotalParagraphs(doc);
            return row;
        }

        /// <summary>
        /// 按轮回滚（ADR-054）：一次退掉本轮落下的 <paramref name="units"/> 个撤销单元。
        ///
        /// 与 <see cref="UndoHost"/> 的区别不是"多退几步"，而是**判据强度不同**：
        /// 那个只比对字数 + 段数、只认最近一批；这里要求全文指纹与这一轮结束时**完全一致**。
        /// 指纹对不上就拒绝——探针实证，中间夹了用户的手工编辑时 `Undo(1)` 退的是用户那次编辑，
        /// 不是 AI 的改动。盲退等于替用户改他自己的文档，比"退不了"糟得多。
        /// </summary>
        public static ToolEnvelope HostRollback(int units, string digest, int chars, int paragraphs)
        {
            if (units <= 0)
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "这一轮没有可回滚的改动", "没有改动就没有回滚");

            // 防脏数据：给多了会清空文档，所以先把天花板焊死
            if (units > 50)
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                    "回滚步数超出合理范围", "在 Word 里按 Ctrl+Z 一步步退");

            dynamic doc;
            try { doc = ActiveDocument(); }
            catch (Exception) { doc = null; }

            if (doc == null)
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先在 Word 里打开一个文档");

            var now = DocumentDigest(doc);
            if (string.IsNullOrEmpty(now))
                return ToolEnvelope.Failure(ErrorCodes.Internal,
                    "读不到文档内容，没法确认现在退是否安全",
                    "在 Word 里按 Ctrl+Z 退到想要的位置");

            if (!string.Equals(now, digest, StringComparison.OrdinalIgnoreCase))
            {
                /* message 上界面，只说结论；两个指纹和字数段数进 detail，给排查用。 */
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "这一轮之后文档又被改过，再回滚会把后来的改动一起退掉",
                    "在文档里按 Ctrl+Z 退到想要的位置；或者告诉我改成什么样，我重新写",
                    new JsonObject
                    {
                        ["host_rollback"] = true,
                        ["digest_before"] = digest,
                        ["digest_now"] = now,
                        ["chars_before"] = chars,
                        ["chars_now"] = SafeChars(doc),
                        ["paragraphs_before"] = paragraphs,
                        ["paragraphs_now"] = TotalParagraphs(doc),
                    });
            }

            try
            {
                doc.Undo(units);
            }
            catch (Exception ex)
            {
                WordAddIn.Error("host_rollback", ex);
                return ToolEnvelope.Failure(ErrorCodes.Internal,
                    "Word 拒绝了这次回滚：" + ex.Message,
                    "在文档里按 Ctrl+Z 试试；再不行就告诉我改哪里，我重新写一遍");
            }

            // 用掉就作废：回退点是「一次退一整轮」，再点一次不该继续往前退
            lock (HostUndoGate)
            {
                _hostUndoId = null;
                _hostUndoDigest = null;
                _writeUnits = 0;
            }

            return ToolEnvelope.Success("rollback",
                ["已回滚到这一轮之前（Word 自己的撤销记录，" + units + " 步）"],
                new JsonObject
                {
                    ["host_rollback"] = true,
                    ["undo_steps"] = units,
                    ["paragraphs_after"] = TotalParagraphs(doc),
                    ["chars_after"] = SafeChars(doc),
                    ["digest_after"] = DocumentDigest(doc),
                });
        }

        private static int SafeChars(dynamic doc)
        {
            try { return Convert.ToInt32(doc.Characters.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return -1; }
        }

        private static void RememberHostUndo(dynamic doc, string id, int paragraphs)
        {
            var chars = SafeChars(doc);
            // 与 HostRollback 共用同一份全文指纹（ADR-054 收尾）：字数+段数拦不住同长度替换
            var digest = DocumentDigest(doc);
            lock (HostUndoGate)
            {
                _hostUndoId = id;
                _hostUndoDigest = digest;
                _hostUndoChars = chars;
                _hostUndoParagraphs = paragraphs;
            }
        }

        /// <summary>wdStatistic / 段落数的计算走 ComputeStatistics，统一出口。</summary>
        public static ToolEnvelope Apply(WordApplyOpsArgs args)
        {
            var dryRun = args.EffectiveDryRun;
            var atomic = args.EffectiveCommitMode == CommitModes.Atomic;

            dynamic doc;
            try
            {
                doc = ActiveDocument();
            }
            catch (Exception)
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先在 Word 里打开一个文档");
            }

            if (doc == null)
            {
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先在 Word 里打开一个文档");
            }

            var plans = new List<OpPlan>();
            var failures = new JsonArray();
            var overwrote = new JsonArray();

            // 批前总段数：所有段落索引都按它解释（结构性 op 之后不再解析索引）
            var total = Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture);

            /* 失败详情（P0-4）：valid_range 里的段数/表数来自 COM，字段名来自契约 record，
             * op 名来自 OpCatalog——模型看到失败就能一次改对，不用再猜一轮。
             * 只有真出现失败才去数表，成功的写批不多这一次调用。 */
            // 加载项项目未开 nullable 上下文：这里不写 `?`，运行时的 null 语义不变
            FailureHintContext hints = null;

            void AddFailure(OpPlan plan, string code, string message, string fix = null)
            {
                if (hints is null)
                {
                    int tables;
                    try { tables = Convert.ToInt32(doc.Tables.Count, CultureInfo.InvariantCulture); }
                    catch (Exception) { tables = 0; }

                    int sections;
                    try { sections = Convert.ToInt32(doc.Sections.Count, CultureInfo.InvariantCulture); }
                    catch (Exception) { sections = 0; }

                    int comments;
                    try { comments = Convert.ToInt32(doc.Comments.Count, CultureInfo.InvariantCulture); }
                    catch (Exception) { comments = 0; }

                    hints = FailureHints.Context(ToolHosts.Word,
                        FailureHints.WordRange(total, tables, sections, comments));
                }

                failures.Add(hints.Failure(
                    plan.Op.Op, plan.Index, code, message, fix, FailureHints.Submitted(plan.Op)));
            }

            for (var i = 0; i < args.Ops.Count; i++)
            {
                var plan = Plan(doc, args.Ops[i], i, total);
                plans.Add(plan);

                if (!plan.Ok)
                {
                    // plan.Suggestion 以前算完就丢了；现在它进 failures[].fix
                    AddFailure(plan, plan.Code, plan.Message, plan.Suggestion);
                    continue;
                }

                if (plan.Overwrites) overwrote.Add(plan.Index + 1);
            }

            /* 写批一律不问人（ADR-050，接着 ADR-049 往下拆）：
             * 覆盖类快照在规划阶段就拍好了；删段 / 删表行列 / 接受拒绝修订这几类 journal
             * 反推不了，但整批被包成一个 Word 自定义撤销单元，宿主撤销一步全退。
             * 真机验收（verify_word_ops.py §20）逐项证实：这四类 + 删段，一次 Undo 就回到原样。
             * 所以闸门收干净：只剩真正取不回来的东西才问（break_links 那个独立工具）。 */
            if (atomic && failures.Count > 0)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.NeedFix,
                    "有 " + failures.Count + " 条 op 规划失败，atomic 模式下整批未执行",
                    "按 detail.failures 修正后重提；确实要部分成功就用 commit_mode=best_effort",
                    new JsonObject { ["failures"] = failures, ["dry_run"] = dryRun });
            }

            WordAddIn.Log("word_apply_ops_plan", row =>
            {
                var names = new JsonArray();
                foreach (var plan in plans) names.Add(JsonValue.Create(plan.Op.Op));
                row["ops"] = names;
                row["dry_run"] = dryRun;
                row["paragraphs"] = total;
            });

            if (dryRun)
            {
                var dryLines = new List<string>();
                foreach (var plan in plans)
                {
                    if (plan.Ok) dryLines.Add(plan.Text);
                }

                dryLines.Insert(0, "预演（一个字都没改）：" + dryLines.Count + " 条 op"
                    + (failures.Count > 0 ? "，" + failures.Count + " 条有问题" : string.Empty));

                var dryDetail = new JsonObject
                {
                    ["dry_run"] = true,
                    ["commit_mode"] = atomic ? "atomic" : "best_effort",
                    ["ops"] = args.Ops.Count,
                    ["failures"] = failures,
                    ["estimated_undo_records"] = CountRecords(plans),
                };

                if (overwrote.Count > 0) dryDetail["overwrites"] = overwrote;

                return dryLines.Count > 0 && failures.Count == 0
                    ? ToolEnvelope.Success("word_apply_ops", dryLines, dryDetail)
                    : ToolEnvelope.Failure(
                        failures.Count > 0 ? ErrorCodes.NeedFix : ErrorCodes.Internal,
                        dryLines[0],
                        "按 detail.failures 修正后重提",
                        dryDetail);
            }

            // ── 阶段二：执行 ──
            var lines = new List<string>();
            var records = new JsonArray();
            var applied = 0;

            /* 宿主级撤销单元（r2 §3 P1-附 / ADR-042）：把这一次写批在 Word 自己的撤销栈里
             * 合成一条自定义记录，用户按一次 Ctrl+Z 就整批退回——journal 反推撤不了的
             * 结构性改动、页眉 / 页面设置 / 分节也一并退。
             * 三条硬约束收在 WordUndoScope 里（Start 先于任何 COM 写、End 严格配对、防残留）。 */
            var undoScope = plans.Exists(p => p.Ok) ? WordUndoScope.Begin() : null;

            /* 这一批会不会落成修订，真值有**两个来源**（ADR-053）：
             *   1. 模型显式传了 track_changes=true；
             *   2. 文档本来就开着修订——用户可能在面板上开了开关，也可能自己在 Word 里开的。
             * 第 2 条必须算进来。否则面板开关打开后，改动明明已经是修订了，这边还按
             * 「非修订」去写 journal、按旧段落索引反推，撤销时会把内容重写一遍，
             * 和仍挂着的修订叠成两份。TrackRevisions 是文档级持久开关（AcceptAll 之后
             * 仍为 True，探测 4-E 实证），所以只在「本批临时打开」时才需要在 finally 里恢复。 */
            bool docTracking;
            try { docTracking = IsTrue(doc.TrackRevisions); }
            catch (Exception) { docTracking = false; }

            var track = args.EffectiveTrackChanges || docTracking;
            if (args.EffectiveTrackChanges && !docTracking)
            {
                try { doc.TrackRevisions = true; }
                catch (Exception ex) { WordAddIn.Error("set_track_revisions", ex); }
            }

            var revisionsBefore = 0;
            try { revisionsBefore = Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { revisionsBefore = 0; }

            try
            {
                foreach (var plan in plans)
                {
                    if (!plan.Ok)
                    {
                        if (atomic) break;
                        continue;
                    }

                    try
                    {
                        Execute(doc, plan.Op, plan);
                        applied++;
                        lines.Add(plan.Text);
                        if (plan.Record != null) records.Add(plan.Record);
                    }
                    catch (Exception ex)
                    {
                        AddFailure(plan, ErrorCodes.Internal, ex.Message);

                        WordAddIn.Error("word_op:" + plan.Op.Op, ex);
                        if (atomic) break;
                    }
                }

                if (applied == 0 && failures.Count > 0)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.Internal,
                        "一条 op 都没成功",
                        "看 detail.failures 里第一条的 message",
                        new JsonObject { ["failures"] = failures });
                }

                // journal 必须真的落盘：detail 里报 "undo_records: 2" 却没写文件，
                // 等于告诉用户"可以撤销"然后撤不了——这比不报更糟。
                // track 批次不写 journal：改动是修订，去留由 accept_changes/reject_changes 决定，
                // 两套撤销机制并存只会互相打架（按旧索引恢复会写错段落）。
                var journalRecords = track ? 0 : records.Count;
                var journalNote = journalRecords > 0 ? WriteJournal(records) : null;

                int revisions = 0;
                try { revisions = Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture); }
                catch (Exception) { revisions = 0; }

                var after = TotalParagraphs(doc);
                var detailOut = new JsonObject
                {
                    ["journal"] = journalNote,
                    ["dry_run"] = false,
                    ["commit_mode"] = atomic ? "atomic" : "best_effort",
                    ["applied_ops"] = applied,
                    ["undo_records"] = journalRecords,
                    ["failures"] = failures,
                    ["paragraphs_before"] = total,
                    ["paragraphs_after"] = after,
                    ["track_changes"] = track,
                    ["track_source"] = args.EffectiveTrackChanges ? "batch" : (docTracking ? "document" : "off"),
                    ["revisions_before"] = revisionsBefore,
                    ["revisions"] = revisions,
                    ["revisions_delta"] = revisions - revisionsBefore,
                };

                // 覆盖了哪些 op：界面据此写「已应用 N 项（其中 M 项覆盖了原有正文）」。
                // 拆掉确认闸门之后，这是用户还能看见"我刚盖掉了东西"的地方。
                if (overwrote.Count > 0) detailOut["overwrote"] = overwrote;

                // 如实告诉模型这批在 Word 里是一个撤销单元（字段与名字只从 WordUndoUnit 出）；
                // 同时给一个**能再交给 undo 的批号**，让面板的撤销按钮也退得动结构性改动。
                if (undoScope?.Active == true && applied > 0)
                {
                    detailOut[WordUndoUnit.DetailKey] = WordUndoUnit.RecordName;

                    var hostId = WordUndoUnit.NewHostId();
                    RememberHostUndo(doc, hostId, after);
                    detailOut[WordUndoUnit.HostIdKey] = hostId;

                    // 回滚要按「本轮几个单元」退（ADR-054）；这个数只能在真的落下之后数
                    NoteWriteUnit(DocKeyOf(doc));
                    detailOut["write_units"] = WriteUnits;
                }

                if (track)
                {
                    detailOut["journal_skip_reason"] = "改动以修订形式落下，请用 accept_changes / reject_changes 决定去留，不要用 undo";
                }

                /* 修订条数报**增量 + 总量**：文档本来就挂着 9 条修订时，只说"12 条"会让模型
                 * 以为这一批写了 12 处。零增量的情况（比如这批只是接受/拒绝）也要如实。 */
                var delta = revisions - revisionsBefore;
                var summary = "已执行 " + applied + " 条 op"
                    + (journalRecords > 0 ? "，记下 " + journalRecords + " 条撤销记录" : string.Empty)
                    + (track
                        ? "，作为修订落下（本次 " + (delta >= 0 ? "+" : string.Empty) + delta
                          + " 条，文档共 " + revisions + " 条），用 accept_changes / reject_changes 定去留"
                        : string.Empty)
                    + "；段数 " + total + " → " + after;

                lines.Insert(0, summary);
                return ToolEnvelope.Success("word_apply_ops", lines, detailOut);
            }
            finally
            {
                // 先结束撤销单元，再恢复文档级开关；两个都是"必须发生"的收尾
                undoScope?.Dispose();

                // 只有"本批临时打开的"才恢复；用户本来就开着的（docTracking）不动
                if (args.EffectiveTrackChanges && !docTracking)
                {
                    try { doc.TrackRevisions = false; }
                    catch (Exception ex) { WordAddIn.Error("restore_track_revisions", ex); }
                }
            }
        }

        /// <summary>
        /// 撤销一次写批。两条路：
        ///
        /// 1. **宿主撤销**（task_id 是 <see cref="WordUndoUnit.HostIdKey"/> 那种批号）：调
        ///    <c>doc.Undo()</c> 退一步。结构性改动（删段 / 删表行列 / 接受拒绝修订）只有这条
        ///    路走得通——journal 按旧段落索引回放会把内容写到错段落上。只对最近一批有效。
        /// 2. **journal 反推**（task_id 来自 detail.journal）：用记下的改动前值重写一遍，
        ///    能给更早的批次用，但结构类一律如实不撤。
        ///
        /// 默认只预览（confirm=false）：撤销本身会覆盖当前内容，先让用户看清要恢复什么。
        /// 用户明确说"撤回"时，调用方（模型）应该直接带 confirm=true。
        /// </summary>
        public static ToolEnvelope Undo(UndoArgs args)
        {
            if (WordUndoUnit.IsHostId(args.TaskId)) return UndoHost(args);

            var journal = new Journal(AppPaths.DataDir);

            var taskId = args.TaskId;
            if (string.IsNullOrWhiteSpace(taskId))
            {
                taskId = journal.LatestTaskId();
                if (string.IsNullOrWhiteSpace(taskId))
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.InvalidArgs,
                        "还没有可撤销的写批",
                        "只有真落盘的 word_apply_ops 才会记 journal；先改一次再撤");
                }
            }

            if (!journal.Exists(taskId))
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "journal 里没有任务 " + taskId,
                    "task_id 来自写工具的 detail.journal，形如 word-20261109-203946:1");
            }

            var plan = journal.PlanUndo(taskId);

            if (plan.Ops.Count == 0)
            {
                return ToolEnvelope.Success("undo", ["这个任务没有可以自动恢复的改动", .. plan.Skipped],
                    new JsonObject
                    {
                        ["task_id"] = taskId,
                        ["records"] = plan.Records,
                        ["restore_ops"] = 0,
                        ["skipped"] = new JsonArray([.. plan.Skipped.ConvertAll(s => (JsonNode)JsonValue.Create(s)!)]),
                    },
                    [Warnings.UndoNothingRestorable]);
            }

            // 把恢复计划交给写批执行：校验、need_confirm、journal 都只有一份实现
            var ops = new List<WordOpItem>();
            foreach (var node in plan.Ops)
            {
                var item = JsonSerializer.Deserialize<WordOpItem>(node.ToJsonString(), CoreJson.Options);
                if (item != null) ops.Add(item);
            }

            // 预览走 dry_run（只规划），不要走"执行但被 need_confirm 挡"——
            // 撤销本来就要覆盖当前内容，拿 need_confirm 当预览等于什么都没告诉用户
            var result = Apply(new WordApplyOpsArgs
            {
                Ops = ops,
                DryRun = !args.EffectiveConfirm,
            });

            var detail = new JsonObject
            {
                ["task_id"] = taskId,
                ["records"] = plan.Records,
                ["restore_ops"] = ops.Count,
                ["dry_run"] = !args.EffectiveConfirm,
                ["skipped"] = new JsonArray([.. plan.Skipped.ConvertAll(s => (JsonNode)JsonValue.Create(s)!)]),
            };

            var lines = new List<string>
            {
                args.EffectiveConfirm
                    ? "已按 journal 恢复任务 " + taskId + " 的 " + ops.Count + " 处改动"
                    : "将按 journal 恢复 " + ops.Count + " 处（预览；confirm=true 才真写）",
            };
            lines.AddRange(plan.Lines);
            lines.AddRange(plan.Skipped);

            // 恢复失败时把 Apply 的 detail 带上：failures 在里面，不然只有一句"整批未执行"
            if (!result.Ok) detail["apply"] = result.Detail?.DeepClone();

            return result with { Op = "undo", Plan = lines, Detail = detail };
        }

        /// <summary>
        /// 宿主撤销：按 <see cref="WordUndoUnit.HostIdKey"/> 退最近一批（ADR-050）。
        ///
        /// 三条硬约束：
        /// 1. **只认最近一批**。批号对不上就拒——Word 没有可枚举的撤销栈，退"某一步"做不到；
        /// 2. **指纹对不上就不退**。写完以后文档又变过，盲退一步会退掉用户自己的编辑，
        ///    那比"撤不干净"糟得多；
        /// 3. **退完就作废**，再点一次不会连更早的一起退。
        /// </summary>
        private static ToolEnvelope UndoHost(UndoArgs args)
        {
            string current, digest;
            int chars, paragraphs;
            lock (HostUndoGate)
            {
                current = _hostUndoId;
                digest = _hostUndoDigest;
                chars = _hostUndoChars;
                paragraphs = _hostUndoParagraphs;
            }

            if (string.IsNullOrEmpty(current) || !string.Equals(current, args.TaskId, StringComparison.Ordinal))
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "这批已经退过了，或者后面又落了新的写批——宿主撤销只能退最近一批",
                    "要退更早的改动就把 detail.journal 传给 undo（journal 能反推的那部分能退）；"
                    + "结构性改动请让用户在文档里按 Ctrl+Z 一步步退");
            }

            if (!args.EffectiveConfirm)
            {
                return ToolEnvelope.Success("undo",
                    ["将退回最近一批（Word 撤销栈一步；预览，confirm=true 才真退）"],
                    new JsonObject
                    {
                        ["task_id"] = args.TaskId,
                        ["host_undo"] = true,
                        ["dry_run"] = true,
                    });
            }

            dynamic doc;
            try { doc = ActiveDocument(); }
            catch (Exception) { doc = null; }

            if (doc == null)
                return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的文档", "先在 Word 里打开一个文档");

            /* 判据与 HostRollback 同源：SHA256(Content.Text)。
               字数 + 段数拦不住「改写一段但字数刚好一样」，那种盲退会退掉用户自己的编辑。 */
            var nowDigest = DocumentDigest(doc);
            if (string.IsNullOrEmpty(nowDigest) || string.IsNullOrEmpty(digest)
                || !string.Equals(nowDigest, digest, StringComparison.OrdinalIgnoreCase))
            {
                /* message 是要上一点界面的（面板把 skipped[].message 直接显示），所以只说结论；
                 * 字数 / 段数的前后值放 detail，给模型和技术排查用，别挤在气泡里。 */
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "这批改完之后文档又被编辑过，自动退一步会把你自己的改动一起退掉",
                    "在文档里按 Ctrl+Z，退到想要的位置；或者把要改的地方说出来，我重新写一遍",
                    new JsonObject
                    {
                        ["task_id"] = args.TaskId,
                        ["host_undo"] = true,
                        ["digest_before"] = digest,
                        ["digest_now"] = nowDigest,
                        ["chars_before"] = chars,
                        ["chars_now"] = SafeChars(doc),
                        ["paragraphs_before"] = paragraphs,
                        ["paragraphs_now"] = TotalParagraphs(doc),
                    });
            }

            try
            {
                doc.Undo();
            }
            catch (Exception ex)
            {
                WordAddIn.Error("host_undo", ex);
                return ToolEnvelope.Failure(ErrorCodes.Internal,
                    "Word 拒绝了这次撤销：" + ex.Message,
                    "在文档里按 Ctrl+Z 试试；再不行就告诉我改哪里，我重新写一遍");
            }

            // 用掉就作废：再点一次不能把更早的一步也退掉
            lock (HostUndoGate) { _hostUndoId = null; _hostUndoDigest = null; }

            return ToolEnvelope.Success("undo",
                ["已退回最近一批（Word 自己的撤销记录，一步）"],
                new JsonObject
                {
                    ["task_id"] = args.TaskId,
                    ["host_undo"] = true,
                    ["undo_steps"] = 1,
                    ["dry_run"] = false,
                    ["paragraphs_before"] = paragraphs,
                    ["paragraphs_after"] = TotalParagraphs(doc),
                    ["chars_after"] = SafeChars(doc),
                });
        }

        // ── 规划 ──────────────────────────────────────────────

        private static OpPlan Plan(dynamic doc, WordOpItem op, int index, int total)
        {
            var plan = new OpPlan { Op = op, Index = index };
            var at = "第 " + (index + 1) + " 条（" + op.Op + "）";

            try
            {
                switch (op.Op)
                {
                    case "set_paragraph_text":
                    case "restore_block":
                        PlanSetText(doc, plan, op, at, total);
                        break;

                    case "replace_text":
                        PlanReplace(doc, plan, op, at, total);
                        break;

                    case "set_style":
                    case "set_font":
                    case "set_paragraph_format":
                        PlanFormat(doc, plan, op, at, total);
                        break;

                    case "insert_paragraph":
                        PlanInsertParagraph(plan, op, at, total);
                        break;

                    case "delete_paragraphs":
                        PlanDeleteParagraphs(doc, plan, op, at, total);
                        break;

                    case "insert_table":
                        PlanInsertTable(plan, op, at);
                        break;

                    // 八个表格 op 共用一份「表序号 → 结构 → 坐标」的规划（ADR-039）。
                    // 拆开写就会漏掉合并表防护，而漏掉的后果是 COM 抛异常 / 改错格子。
                    case "delete_table_column":
                    case "insert_table_row":
                    case "delete_table_row":
                    case "insert_table_column":
                    case "merge_table_cells":
                    case "split_table_cell":
                    case "set_table_cell_format":
                    case "set_table_style":
                        PlanTableOp(doc, plan, op, at);
                        break;

                    case "insert_toc":
                        PlanInsertToc(plan, op, at);
                        break;

                    case "update_fields":
                        PlanUpdateFields(doc, plan);
                        break;

                    case "insert_bookmark":
                        PlanInsertBookmark(doc, plan, op, at, total);
                        break;

                    case "set_header_footer":
                        PlanHeaderFooter(doc, plan, op, at);
                        break;

                    case "set_page_setup":
                        PlanPageSetup(doc, plan, op, at);
                        break;

                    case "insert_section_break":
                        PlanSectionBreak(doc, plan, op, at, total);
                        break;

                    case "add_comment":
                        PlanAddComment(doc, plan, op, at, total);
                        break;

                    case "reply_comment":
                        PlanReplyComment(doc, plan, op, at);
                        break;

                    case "resolve_comment":
                        PlanResolveComment(doc, plan, op, at);
                        break;

                    case "accept_changes":
                    case "reject_changes":
                        PlanChanges(doc, plan, op, at);
                        break;

                    case "delete_comment":
                        PlanDeleteComment(doc, plan, op, at);
                        break;

                    default:
                        Fail(plan, ErrorCodes.Unsupported, at + "：这个宿主还没实现 " + op.Op,
                            "当前支持：" + string.Join(" / ", WordApplyOpsArgs.KnownOps));
                        break;
                }
            }
            catch (Exception ex)
            {
                Fail(plan, ErrorCodes.Internal, at + " 规划失败：" + ex.Message, null);
                WordAddIn.Error("word_plan:" + op.Op, ex);
            }

            return plan;
        }

        private static void PlanSetText(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            var n = TargetParagraph(op);
            if (n < 1 || n > total)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + n + " 段不存在（共 " + total + " 段）",
                    "用 read_document 确认段落索引（1-based）");
                return;
            }

            var text = op.Text ?? string.Empty;

            // 含段落标记就意味着一句 op 会插入/删除段落，后面的索引全乱——直接拒
            if (text.IndexOf('\r') >= 0 || text.IndexOf('\n') >= 0 || text.IndexOf('\v') >= 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：text 里不能带换行（会把一段变成多段，后面的段落索引全错位）",
                    "要拆成多段请用 insert_paragraph；一段内的软换行用 Shift+Enter（这里不支持）");
                return;
            }

            dynamic range = doc.Paragraphs[n].Range;
            var before = Clean(Str(range.Text));

            if (string.Equals(before, text, StringComparison.Ordinal))
            {
                plan.Text = "p" + n + " 内容相同，跳过";
                return;
            }

            var overwrites = before.Trim().Length > 0;
            plan.Overwrites = overwrites;
            plan.Text = "p" + n + " ← " + Clip(text, 40)
                + (overwrites ? "（覆盖现有 " + before.Length + " 字）" : string.Empty);

            plan.Record = Record(op.Op, "p" + n, before);
        }

        private static void PlanReplace(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            if (string.IsNullOrEmpty(op.Find))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：find 不能是空串", "要查什么就传什么");
                return;
            }

            // 预扫命中数：一是让模型知道命中几处，二是"一处没命中"要在 plan 里说清楚
            var indexes = TargetIndexes(op, total);
            var replace = op.Replace ?? string.Empty;
            var comparison = op.MatchCase == true ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

            var hits = 0;
            var scans = 0;

            foreach (var n in indexes)
            {
                dynamic range = doc.Paragraphs[n].Range;
                var text = Clean(Str(range.Text));
                scans++;

                var count = CountOccurrences(text, op.Find!, comparison);
                if (count > 0)
                {
                    hits += count;
                    if (plan.Record == null) plan.Record = Record(op.Op, "p" + n, text);
                }
            }

            if (hits == 0)
            {
                plan.Text = "扫描 " + scans + " 段，一处也没命中「" + Clip(op.Find!, 20) + "」，不改动";
                return;
            }

            // 命中就要改原文 = 覆盖（Record 上面已拍），靠 undo 退，不问人
            plan.Overwrites = true;
            plan.Text = "「" + Clip(op.Find!, 20) + "」→「" + Clip(replace, 20) + "」，命中 " + hits + " 处";
        }

        private static void PlanFormat(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            if (op.Op == "set_style")
            {
                if (string.IsNullOrWhiteSpace(op.StyleBuiltIn) && string.IsNullOrWhiteSpace(op.Style))
                {
                    Fail(plan, ErrorCodes.InvalidArgs, at + "：style 或 style_built_in 必须给一个",
                        "英文内置名如 Heading1 / Heading2 / Title / Normal / ListParagraph");
                    return;
                }
            }

            if (op.Op == "set_font" && op.Font is not JsonObject)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：font 必须是对象",
                    "如 {\"bold\":true,\"size\":12}");
                return;
            }

            if (op.Op == "set_paragraph_format" && op.Format is not JsonObject)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：format 必须是对象",
                    "如 {\"alignment\":\"center\",\"space_after\":12}");
                return;
            }

            var indexes = TargetIndexes(op, total);
            if (indexes.Count == 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：没给目标段落", "给 paragraphs 或 from + to");
                return;
            }

            if (indexes[indexes.Count - 1] > total)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + indexes[indexes.Count - 1] + " 段不存在（共 " + total + " 段）",
                    "用 read_document 确认段落索引");
                return;
            }

            plan.Text = op.Op switch
            {
                "set_style" => "p" + JoinNumbers(indexes) + " ← 样式 "
                    + (op.StyleBuiltIn ?? op.Style),
                "set_font" => "p" + JoinNumbers(indexes) + " ← 字体 " + DescribeFont(op.Font),
                _ => "p" + JoinNumbers(indexes) + " ← 段落格式 " + DescribeFormat(op.Format),
            };
        }

        private static void PlanInsertParagraph(OpPlan plan, WordOpItem op, string at, int total)
        {
            if (op.Text is null)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：缺 text", "新段落要写成什么就传什么");
                return;
            }

            var where = op.At ?? total + 1;
            if (where < 1 || where > total + 1)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：at=" + where + " 超出范围（1.." + (total + 1) + "）",
                    "插到文档末尾就填「总段数+1」或省略 at");
                return;
            }

            var after = string.Equals(op.Position ?? "before", "after", StringComparison.OrdinalIgnoreCase);
            plan.Text = (after ? "在第 " + where + " 段之后插一段" : "在第 " + where + " 段之前插一段")
                + "：" + Clip(op.Text, 40);
        }

        private static void PlanDeleteParagraphs(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            var indexes = TargetIndexes(op, total);
            if (indexes.Count == 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：没给要删的段落", "给 paragraphs 或 from + to");
                return;
            }

            if (indexes[indexes.Count - 1] > total)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + indexes[indexes.Count - 1] + " 段不存在（共 " + total + " 段）",
                    "用 read_document 确认段落索引");
                return;
            }

            if (indexes.Count >= total)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：要删掉全部 " + total + " 段——文档至少要留一段",
                    "要清空内容用 set_paragraph_text 把正文写成空串，别删段");
                return;
            }

            var chars = 0;
            foreach (var n in indexes)
            {
                dynamic range = doc.Paragraphs[n].Range;
                chars += Clean(Str(range.Text)).Length;
            }

            // 删段把整段文字带走，Record 只有段落号、没有内容（结构变了号就不可信），
            // journal 反推不回来——**但仍然不问人**：整批被包成一个 Word 撤销单元，
            // 宿主撤销一步就退回来（ADR-050，verify_word_ops.py §20 实证）。
            plan.Overwrites = chars > 0;
            plan.Text = "删 " + indexes.Count + " 段（p" + JoinNumbers(indexes) + "）"
                + (chars > 0 ? "，共 " + chars + " 字" : string.Empty);

            if (chars > 0) plan.Record = Record(op.Op, "p" + JoinNumbers(indexes), null);
        }

        private static void PlanInsertTable(OpPlan plan, WordOpItem op, string at)
        {
            if (op.Rows is null or < 1 || op.Columns is null or < 1)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：rows 和 columns 都必须 ≥1", "如 rows=3, columns=4");
                return;
            }

            if (op.Values is { Count: > 0 })
            {
                if (op.Values.Count != op.Rows || op.Values[0].Count != op.Columns)
                {
                    Fail(plan, ErrorCodes.InvalidArgs,
                        at + "：values 是 " + op.Values.Count + "×" + op.Values[0].Count
                        + "，与 rows×columns（" + op.Rows + "×" + op.Columns + "）不一致",
                        "要么补齐 values，要么去掉 values 只建空表");
                    return;
                }
            }

            plan.Text = "文档末尾插 " + op.Rows + "×" + op.Columns + " 表格"
                + (op.Values is { Count: > 0 } ? "（含内容）" : string.Empty);
        }

        private sealed class TableShape
        {
            internal dynamic Table;
            internal int Rows;
            internal int Columns;
            internal int Cells;

            /// <summary>
            /// 「规整表」判据（ADR-039 真机探测）：合并或拆分过的表，格子数少于 行数×列数。
            /// Word 会把合并后那一行的坐标重排，且 Columns 集合直接拒绝对混合宽度表的访问。
            /// </summary>
            internal bool Uniform => Cells == Rows * Columns;
        }

        /// <summary>
        /// 八个表格 op 的共同规划。**只删整行/整列空白是安全的**，有内容必须让人点头；
        /// 结构改动不记 journal：删掉的行/列没法用段落级 restore_block 回放，硬撤会写到错格子里。
        /// </summary>
        private static void PlanTableOp(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            // 套样式不按坐标寻址，合并过的表也能套；其余七个都要求规整表
            var needUniform = op.Op != "set_table_style";
            // 显式声明 out：方法的 doc 参数是 dynamic，隐式 out var 会让编译器无法推断（CS8197）
            TableShape shape;
            if (!TryGetTable(doc, op, at, plan, needUniform, out shape)) return;

            var t = op.Table ?? 0;
            var count = op.Count ?? 1;

            switch (op.Op)
            {
                case "insert_table_row":
                    {
                        var row = op.Row ?? 0;
                        if (row < 1 || row > shape.Rows + 1)
                        {
                            Fail(plan, ErrorCodes.InvalidRange,
                                at + "：row=" + row + " 越界（第 " + t + " 张表 " + shape.Rows
                                    + " 行，可插 1.." + (shape.Rows + 1) + "）",
                                "插到表格末尾就填「行数+1」");
                            return;
                        }

                        plan.Text = "第 " + t + " 张表第 " + row + " 行前插 " + count + " 行";
                        return;
                    }

                case "delete_table_row":
                    {
                        var row = op.Row ?? 0;
                        var end = row + count - 1;
                        if (row < 1 || end > shape.Rows)
                        {
                            Fail(plan, ErrorCodes.InvalidRange,
                                at + "：第 " + row + ".." + end + " 行越界（第 " + t + " 张表共 "
                                    + shape.Rows + " 行）",
                                "row 1-based；count 从 row 起连续往后数");
                            return;
                        }

                        if (count >= shape.Rows)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs,
                                at + "：不能把一整张表都删掉（共 " + shape.Rows + " 行）",
                                "要清内容就逐格写空串，别删表");
                            return;
                        }

                        var nonBlank = new List<int>();
                        for (var r = row; r <= end; r++)
                        {
                            if (!RowBlank(shape.Table, r, shape.Columns)) nonBlank.Add(r);
                        }

                        // 删表行/列会把有内容的格子挤掉，没有逐格快照，journal 撤不回来；
                        // 宿主撤销一步能退（ADR-050），所以只标覆盖、不拦人。
                        if (nonBlank.Count > 0) plan.Overwrites = true;

                        plan.Text = "删第 " + t + " 张表第 " + row
                            + (count > 1 ? ".." + end : string.Empty) + " 行（"
                            + (nonBlank.Count > 0
                                ? "第 " + JoinNumbers(nonBlank) + " 行有内容，会被删掉"
                                : "都是空行")
                            + "）";
                        return;
                    }

                case "insert_table_column":
                    {
                        var column = op.Column ?? 0;
                        if (column < 1 || column > shape.Columns + 1)
                        {
                            Fail(plan, ErrorCodes.InvalidRange,
                                at + "：column=" + column + " 越界（第 " + t + " 张表 "
                                    + shape.Columns + " 列，可插 1.." + (shape.Columns + 1) + "）",
                                "插到表格末尾就填「列数+1」");
                            return;
                        }

                        plan.Text = "第 " + t + " 张表第 " + column + " 列前插 " + count + " 列";
                        return;
                    }

                case "delete_table_column":
                    {
                        var start = op.Column ?? 0;
                        var end = start + count - 1;
                        if (start < 1 || end > shape.Columns)
                        {
                            Fail(plan, ErrorCodes.InvalidRange,
                                at + "：第 " + start + ".." + end + " 列越界（第 " + t + " 张表共 "
                                    + shape.Columns + " 列）",
                                "column 1-based；count 从 column 起连续往后数");
                            return;
                        }

                        if (count >= shape.Columns)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs,
                                at + "：不能把一整张表都删掉（共 " + shape.Columns + " 列）",
                                "删到留 1 列以上，或让用户自己在 Word 里删表");
                            return;
                        }

                        var nonBlank = new List<int>();
                        for (var c = start; c <= end; c++)
                        {
                            if (!ColumnBlank(shape.Table, c)) nonBlank.Add(c);
                        }

                        // 删表行/列会把有内容的格子挤掉，没有逐格快照，journal 撤不回来；
                        // 宿主撤销一步能退（ADR-050），所以只标覆盖、不拦人。
                        if (nonBlank.Count > 0) plan.Overwrites = true;

                        plan.Text = "删第 " + t + " 张表第 " + start
                            + (count > 1 ? ".." + end : string.Empty) + " 列（"
                            + (nonBlank.Count > 0
                                ? "第 " + JoinNumbers(nonBlank) + " 列有内容，会被删掉"
                                : "都是空列")
                            + "）";
                        return;
                    }

                case "merge_table_cells":
                    {
                        if (!TryRect(shape, op, at, plan, out var toRow, out var toColumn)) return;

                        plan.Text = "合并第 " + t + " 张表 " + op.Row + "," + op.Column
                            + " → " + toRow + "," + toColumn + "（内容会拼接，不是覆盖）";
                        return;
                    }

                case "split_table_cell":
                    {
                        var row = op.Row ?? 0;
                        var column = op.Column ?? 0;
                        if (row < 1 || row > shape.Rows || column < 1 || column > shape.Columns)
                        {
                            Fail(plan, ErrorCodes.InvalidRange,
                                at + "：格子 " + row + "," + column + " 不存在（表是 "
                                    + shape.Rows + "×" + shape.Columns + "）",
                                "行列都是 1-based");
                            return;
                        }

                        plan.Text = "把第 " + t + " 张表 (" + row + "," + column + ") 拆成 "
                            + op.Rows + "×" + op.Columns;
                        return;
                    }

                case "set_table_cell_format":
                    {
                        if (!TryRect(shape, op, at, plan, out var toRow, out var toColumn)) return;

                        var bad = ValidateCellFormat(op.CellFormat as JsonObject);
                        if (bad is not null)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs, at + "：" + bad, null);
                            return;
                        }

                        plan.Text = "第 " + t + " 张表 " + op.Row + "," + op.Column
                            + " → " + toRow + "," + toColumn + " 设单元格格式 "
                            + DescribeFormat(op.CellFormat);
                        return;
                    }

                case "set_table_style":
                    {
                        try { ResolveTableStyle(doc, op.TableStyle); }
                        catch (Exception ex)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs, at + "：" + ex.Message,
                                "可用表格样式：" + string.Join(" / ", ListTableStyles(doc)));
                            return;
                        }

                        plan.Text = "第 " + t + " 张表套样式 " + op.TableStyle;
                        return;
                    }
            }
        }

        /// <summary>表序号 → COM 真值（行列数 / 格子数）。越界与混合宽度表都在规划阶段挡住。</summary>
        private static bool TryGetTable(
            dynamic doc, WordOpItem op, string at, OpPlan plan, bool needUniform, out TableShape shape)
        {
            shape = null;
            int tables;
            try { tables = Convert.ToInt32(doc.Tables.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { tables = 0; }

            var t = op.Table ?? 0;
            if (t < 1 || t > tables)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + t + " 张表不存在（共 " + tables + " 张）",
                    "表序号 1-based，顺序与 read_document 的 tables 一致");
                return false;
            }

            try
            {
                dynamic table = doc.Tables[t];
                var rows = Convert.ToInt32(table.Rows.Count, CultureInfo.InvariantCulture);
                var columns = Convert.ToInt32(table.Columns.Count, CultureInfo.InvariantCulture);
                var cells = Convert.ToInt32(table.Range.Cells.Count, CultureInfo.InvariantCulture);
                shape = new TableShape { Table = table, Rows = rows, Columns = columns, Cells = cells };
            }
            catch (Exception ex)
            {
                Fail(plan, ErrorCodes.Internal,
                    at + "：读不到第 " + t + " 张表的结构：" + ex.Message, null);
                return false;
            }

            if (needUniform && !shape.Uniform)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：第 " + t + " 张表有合并或拆分过的单元格（" + shape.Rows + "×"
                        + shape.Columns + " 网格里只有 " + shape.Cells + " 个格子）",
                    "按行列坐标的编辑只在规整表上做；请先在 Word 里把表格结构改回来，或新建一张规整表");
                return false;
            }

            return true;
        }

        /// <summary>矩形终点：省略 to_* 就是单格；右下角不能超出表格。</summary>
        private static bool TryRect(
            TableShape shape, WordOpItem op, string at, OpPlan plan, out int toRow, out int toColumn)
        {
            var row = op.Row ?? 0;
            var column = op.Column ?? 0;
            toRow = op.ToRow ?? row;
            toColumn = op.ToColumn ?? column;

            if (row < 1 || column < 1 || toRow < row || toColumn < column
                || toRow > shape.Rows || toColumn > shape.Columns)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：矩形 " + row + "," + column + " → " + toRow + "," + toColumn
                        + " 越界（表是 " + shape.Rows + "×" + shape.Columns + "）",
                    "行列都是 1-based，右下角不能超出表格");
                return false;
            }

            return true;
        }

        /// <summary>
        /// 单元格格式的值校验（键名由 Preflight 的 CheckObject 挡）。
        /// 颜色在这里先过一遍 OleColor，免得执行到一半才抛异常留下半张改过的表。
        /// </summary>
        private static string ValidateCellFormat(JsonObject format)
        {
            if (format is null) return "cell_format 要是对象";

            foreach (var pair in format)
            {
                switch (pair.Key)
                {
                    case "shading":
                    case "font_color":
                        if (pair.Value is not JsonValue color || !color.TryGetValue<string>(out var hex) || hex is null)
                        {
                            return pair.Key + " 要是 #RRGGBB 字符串";
                        }

                        try { OleColor(hex); }
                        catch (Exception)
                        {
                            return pair.Key + " 要是 #RRGGBB 字符串，收到 " + hex;
                        }

                        break;

                    case "vertical_alignment":
                        if (!IsOneOf(pair.Value, "top", "center", "bottom"))
                        {
                            return "vertical_alignment 只能是 top / center / bottom";
                        }

                        break;

                    case "alignment":
                        if (!IsOneOf(pair.Value, "left", "center", "right", "justify"))
                        {
                            return "alignment 只能是 left / center / right / justify";
                        }

                        break;

                    case "bold":
                    case "italic":
                        if (pair.Value is not JsonValue flag || !flag.TryGetValue<bool>(out _))
                        {
                            return pair.Key + " 要是布尔值";
                        }

                        break;

                    case "font_size":
                        if (pair.Value is not JsonValue size || !size.TryGetValue<double>(out var points) || points <= 0)
                        {
                            return "font_size 要是大于 0 的数字（磅）";
                        }

                        break;
                }
            }

            return null;
        }

        private static bool IsOneOf(JsonNode node, params string[] values)
        {
            if (node is not JsonValue value || !value.TryGetValue<string>(out var text) || text is null)
            {
                return false;
            }

            return Array.IndexOf(values, text.Trim().ToLowerInvariant()) >= 0;
        }

        /// <summary>
        /// 表格样式名 → COM 能接受的值。真机探测：中文 Word 认本地化名（「网格型」）
        /// 与内置数字 id（-155），**不认英文 `Table Grid`**；`table_grid` 是本项目给的别名。
        /// 规划与执行共用这一份解析，不会出现"规划说行、执行失败"。
        /// </summary>
        private static object ResolveTableStyle(dynamic doc, string name)
        {
            var key = (name ?? string.Empty).Trim();
            if (string.Equals(key, "table_grid", StringComparison.OrdinalIgnoreCase)) return -155;
            if (int.TryParse(key, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id)) return id;

            dynamic style;
            try { style = doc.Styles[key]; }
            catch (Exception)
            {
                throw new InvalidOperationException(
                    "认不出表格样式「" + key + "」（中文 Word 要用本地化样式名；Table Grid 不认）");
            }

            if (Convert.ToInt32(style.Type, CultureInfo.InvariantCulture) != 3)
            {
                throw new InvalidOperationException("「" + key + "」不是表格样式");
            }

            return key;
        }

        /// <summary>失败时给模型一份真样式名，别让它再猜一轮。</summary>
        private static string[] ListTableStyles(dynamic doc)
        {
            var names = new List<string> { "table_grid" };
            for (var id = -100; id >= -320 && names.Count < 8; id--)
            {
                try
                {
                    dynamic style = doc.Styles[id];
                    if (Convert.ToInt32(style.Type, CultureInfo.InvariantCulture) == 3)
                    {
                        names.Add(Str(style.NameLocal));
                    }
                }
                catch (Exception) { /* 该内置 id 在这台 Word 不存在，跳过 */ }
            }

            return names.ToArray();
        }

        private static bool ColumnBlank(dynamic table, int column)
        {
            int rows;
            try { rows = Convert.ToInt32(table.Rows.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return false; }

            for (var r = 1; r <= rows; r++)
            {
                string cell;
                try { cell = Clean(Str(table.Cell(r, column).Range.Text)); }
                catch (Exception) { continue; }   // 合并单元格取不到，按空处理

                if (cell.Length > 0) return false;
            }

            return true;
        }

        private static bool RowBlank(dynamic table, int row, int columns)
        {
            // 规整表已经被 TryGetTable 验过，这里取不到格子属于异常状态，按空处理会让删行少要一次确认
            for (var c = 1; c <= columns; c++)
            {
                string cell;
                try { cell = Clean(Str(table.Cell(row, c).Range.Text)); }
                catch (Exception) { return false; }

                if (cell.Length > 0) return false;
            }

            return true;
        }

        private static void PlanInsertToc(OpPlan plan, WordOpItem op, string at)
        {
            var upper = op.UpperHeadingLevel ?? 1;
            var lower = op.LowerHeadingLevel ?? 3;

            if (upper < 1 || lower < upper || lower > 9)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：标题级别不合法（upper=" + upper + ", lower=" + lower + "）",
                    "upper 默认 1，lower 默认 3，要求 1 <= upper <= lower <= 9");
                return;
            }

            plan.Text = "在文档开头插目录（" + upper + "~" + lower + " 级标题）";
        }

        /// <summary>
        /// 刷新域的规划：只报一下当前有多少个目录 / 域，不动文档。
        /// 真机实测：<c>doc.Fields.Update()</c> 返回 0 但 TOC 条目纹丝不动，
        /// 必须逐个 <c>TablesOfContents[i].Update()</c> 才会重算条目（ADR-038）。
        /// </summary>
        private static void PlanUpdateFields(dynamic doc, OpPlan plan)
        {
            int tocs;
            int fields;
            try { tocs = Convert.ToInt32(doc.TablesOfContents.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { tocs = 0; }
            try { fields = Convert.ToInt32(doc.Fields.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { fields = 0; }

            plan.Text = "刷新全文域（" + tocs + " 个目录、" + fields + " 个域）";
        }

        /// <summary>
        /// 书签规划：同名必须拒绝——COM 的 <c>Bookmarks.Add</c> 遇到同名会静默覆盖旧书签，
        /// 不新增也不报错，用户会以为加了一个其实挪走了原来那个。
        /// </summary>
        private static void PlanInsertBookmark(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            var name = op.BookmarkName ?? string.Empty;
            var n = op.Paragraph ?? 0;

            if (n < 1 || n > total)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + n + " 段不存在（共 " + total + " 段）",
                    "段落索引 1-based；插过目录/表格后段数会变，要重新 read_document 拿新索引");
                return;
            }

            bool exists;
            try { exists = Convert.ToBoolean(doc.Bookmarks.Exists(name), CultureInfo.InvariantCulture); }
            catch (Exception) { exists = false; }

            if (exists)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：书签 " + name + " 已存在",
                    "换个名字；COM 同名 Add 会静默覆盖旧书签，所以工具替你挡住");
                return;
            }

            plan.Text = "在第 " + n + " 段插书签 " + name;
        }

        /// <summary>
        /// 页眉/页脚规划：节序号用 COM 真值判；已有内容直接覆盖（不确认，靠撤销兜底）。
        /// 第 2 节起默认链接到前一节，执行时会自动断开（见 <see cref="SetHeaderFooter"/>）——
        /// 真机探测：不断开就写，会把第 1 节的页眉一起改掉。
        /// </summary>
        private static void PlanHeaderFooter(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            var sections = SectionCount(doc);
            var n = op.Section ?? 1;

            if (n < 1 || n > sections)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + n + " 节不存在（共 " + sections + " 节）",
                    "section 1-based，不传就是第 1 节；插过分节符要重新 read_document");
                return;
            }

            var target = TargetName(op.Target);
            var kind = KindName(op.Kind);

            if (op.LinkToPrevious == true)
            {
                if (n <= 1)
                {
                    Fail(plan, ErrorCodes.InvalidArgs,
                        at + "：第 1 节没有前一节，link_to_previous=true 用不上",
                        "给第 1 节写页眉就传 text；沿用只适用于第 2 节及以后");
                    return;
                }

                plan.Text = "让第 " + n + " 节的" + target + "[" + kind + "] 沿用第 " + (n - 1) + " 节";
                return;
            }

            string before;
            var linked = false;
            try
            {
                dynamic hf = HeaderFooterOf(doc, n, op.Target, op.Kind);
                before = Clean(Str(hf.Range.Text));
                linked = n > 1 && IsTrue(hf.LinkToPrevious);
            }
            catch (Exception ex)
            {
                Fail(plan, ErrorCodes.Internal, at + "：读不到这一节的" + target + "：" + ex.Message, null);
                return;
            }

            var text = op.Text ?? string.Empty;

            // 链接到前一节时读到的是**前一节**的文字；工具会先断开再写，碰不到前一节，
            // 所以这不是「覆盖本节已有内容」，不该误报去烦用户。
            var overwrites = !linked && before.Trim().Length > 0;
            plan.Overwrites = overwrites;
            plan.Text = "第 " + n + " 节" + target + "[" + kind + "] ← " + Clip(text, 40)
                + (overwrites ? "（覆盖现有 " + before.Length + " 字）" : string.Empty)
                + (linked ? "；先断开与前一节的链接" : string.Empty);
        }

        /// <summary>
        /// 页面设置规划：只判节序号。键名与值域在 <c>CheckPageOp</c> 判过一次，
        /// 这里不重复写第二份清单。
        /// </summary>
        private static void PlanPageSetup(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            var sections = SectionCount(doc);
            var n = op.Section ?? 1;

            if (op.Section is int && (n < 1 || n > sections))
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + n + " 节不存在（共 " + sections + " 节）",
                    "section 1-based；不传就是对所有节生效");
                return;
            }

            plan.Text = (op.Section is int ? "第 " + n + " 节" : "全部 " + sections + " 节")
                + " 页面设置：" + DescribeFormat(op.PageSetup);
        }

        /// <summary>
        /// 分节符规划：真机探测插完 <c>Sections.Count</c> +1、<c>Paragraphs.Count</c> +1，
        /// 所以它是结构性 op，必须本批最后一条（Preflight 已挡）。
        /// </summary>
        private static void PlanSectionBreak(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            var sections = SectionCount(doc);
            var n = op.At ?? 0;

            if (op.At is int && (n < 1 || n > total))
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + n + " 段不存在（共 " + total + " 段）",
                    "at 1-based，插到这一段之前；不传就插到文末");
                return;
            }

            plan.Text = (op.At is int ? "在第 " + n + " 段之前" : "在文末")
                + "插分节符（" + (op.BreakType ?? "next_page") + "）：节数 " + sections
                + " → " + (sections + 1) + "、段数 " + total + " → " + (total + 1);
        }

        private static void PlanAddComment(dynamic doc, OpPlan plan, WordOpItem op, string at, int total)
        {
            var indexes = TargetIndexes(op, total);
            if (indexes.Count == 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：没给目标段落", "给 paragraph 或 paragraphs");
                return;
            }

            if (indexes[indexes.Count - 1] > total)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + indexes[indexes.Count - 1] + " 段不存在（共 " + total + " 段）", null);
                return;
            }

            if (string.IsNullOrWhiteSpace(op.Text))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：批注内容不能为空", "text 就是批注正文");
                return;
            }

            plan.Text = "给 p" + JoinNumbers(indexes) + " 挂批注：" + Clip(op.Text, 40);

            // 撤销记录：ADR-041 之前这里根本没设 plan.Record，Journal 里
            // 「按批注 id 精确删」那段是永远进不去的死代码。COM 没有 Comment.Id，
            // 只有会重排的 Index——执行后用 Add 返回对象的真值回填，撤销时倒序删。
            plan.Record = new JsonObject
            {
                ["op"] = op.Op,
                ["address"] = "p" + JoinNumbers(indexes),
                ["before"] = new JsonObject
                {
                    ["inserted_comment"] = true,
                    ["comment_indexes"] = new JsonArray(),
                },
            };
        }

        private static void PlanDeleteComment(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            var count = CommentCount(doc);
            var index = op.CommentIndex ?? 0;
            if (index < 1 || index > count)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + index + " 条批注不存在（共 " + count + " 条）",
                    "comment_index 1-based，来自 add_comment 的 undo_records[].before.comment_index");
                return;
            }

            plan.Text = "删除第 " + index + " 条批注（含回复）";
        }

        /// <summary>
        /// 批注寻址：COM 里 <c>Comment.Id</c> 不存在，只有 <c>Index</c>（1-based，
        /// 顶层 Comments 集合顺序）。回复也会进这个集合，所以 index 会随增删重排——
        /// 规划全部按批前状态解释，撤销时多条 delete_comment 必须倒序（见 Journal）。
        /// </summary>
        private static int CommentCount(dynamic doc)
        {
            try { return Convert.ToInt32(doc.Comments.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return 0; }
        }

        private static dynamic CommentAt(dynamic doc, int index, OpPlan plan, string at)
        {
            var count = CommentCount(doc);
            if (index < 1 || index > count)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：第 " + index + " 条批注不存在（共 " + count + " 条）",
                    "comment_index 1-based，顺序与 list_comments 的 index 一致；先用 list_comments 读一遍");
                return null;
            }

            return doc.Comments[index];
        }

        private static void PlanReplyComment(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            dynamic comment = CommentAt(doc, op.CommentIndex ?? 0, plan, at);
            if (comment is null) return;

            var text = Clean(Str(comment.Range.Text));
            plan.Text = "回复第 " + op.CommentIndex + " 条批注（" + Clip(text, 30) + "）← " + Clip(op.Text, 40);
        }

        private static void PlanResolveComment(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            dynamic comment = CommentAt(doc, op.CommentIndex ?? 0, plan, at);
            if (comment is null) return;

            var done = op.Done ?? true;
            var before = IsTrue(comment.Done);
            plan.Text = "第 " + op.CommentIndex + " 条批注线程 " + (done ? "设为已解决" : "重新打开")
                + "（原 " + (before ? "已解决" : "未解决") + "；整条线程一起翻）";
        }

        /// <summary>
        /// 接受/拒绝全文修订。只走 <c>doc.Revisions.AcceptAll/RejectAll</c>——
        /// 逐条 Accept/Reject 会留下半截修订甚至删掉整段（四轮 COM 探测实证），
        /// 按段 <c>Range.Revisions.AcceptAll</c> 同样会留半截。零修订时两个调用都安全。
        /// </summary>
        private static void PlanChanges(dynamic doc, OpPlan plan, WordOpItem op, string at)
        {
            int revisions;
            try { revisions = Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture); }
            catch (Exception)
            {
                Fail(plan, ErrorCodes.Internal, at + "：读不到修订数", null);
                return;
            }

            // 影响全文：接受会把修订并进正文，拒绝会丢掉用户的改动。journal 撤不回来，
            // 但整批是一个 Word 撤销单元，宿主撤销一步能退（ADR-050）。
            plan.Overwrites = revisions > 0;
            plan.Text = (op.Op == "accept_changes" ? "接受全部 " : "拒绝全部 ") + revisions + " 条修订"
                + (revisions > 0
                    ? (op.Op == "accept_changes" ? "（修订并进正文）" : "（改动会被丢掉）")
                    : "（当前没有修订，无需改动）");
        }

        // ── 执行 ──────────────────────────────────────────────

        private static void Execute(dynamic doc, WordOpItem op, OpPlan plan)
        {
            switch (op.Op)
            {
                case "set_paragraph_text":
                case "restore_block":
                    {
                        var n = TargetParagraph(op);
                        dynamic range = doc.Paragraphs[n].Range;
                        var text = op.Text ?? string.Empty;

                        if (string.Equals(Clean(Str(range.Text)), text, StringComparison.Ordinal)) return;

                        // 末尾补段落标记：只写正文会把这一段的标记一起换掉，和下一段合并
                        range.Text = text + "\r";
                        break;
                    }

                case "replace_text":
                    ReplaceText(doc, op);
                    break;

                case "set_style":
                    ApplyStyle(doc, op);
                    break;

                case "set_font":
                    ApplyFont(doc, op);
                    break;

                case "set_paragraph_format":
                    ApplyParagraphFormat(doc, op);
                    break;

                case "insert_paragraph":
                    InsertParagraph(doc, op);
                    break;

                case "delete_paragraphs":
                    DeleteParagraphs(doc, op);
                    break;

                case "insert_table":
                    InsertTable(doc, op);
                    break;

                case "delete_table_column":
                case "insert_table_row":
                case "delete_table_row":
                case "insert_table_column":
                case "merge_table_cells":
                case "split_table_cell":
                case "set_table_cell_format":
                case "set_table_style":
                    ExecuteTableOp(doc, op);
                    break;

                case "insert_toc":
                    InsertToc(doc, op);
                    break;

                case "update_fields":
                    UpdateFields(doc);
                    break;

                case "insert_bookmark":
                    InsertBookmark(doc, op);
                    break;

                case "set_header_footer":
                    SetHeaderFooter(doc, op);
                    break;

                case "set_page_setup":
                    SetPageSetup(doc, op);
                    break;

                case "insert_section_break":
                    InsertSectionBreak(doc, op);
                    break;

                case "add_comment":
                    AddComment(doc, op, plan);
                    break;

                case "reply_comment":
                    ReplyComment(doc, op);
                    break;

                case "resolve_comment":
                    ResolveComment(doc, op);
                    break;

                case "accept_changes":
                case "reject_changes":
                    ResolveChanges(doc, op);
                    break;

                case "delete_comment":
                    DeleteComment(doc, op);
                    break;

                default:
                    throw new InvalidOperationException("没实现的 op：" + op.Op);
            }
        }

        private static void ReplaceText(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var indexes = TargetIndexes(op, total);

            // 走 Find 而不是字符串替换：Find 只动命中的那几处，能保住段内局部格式
            foreach (var n in indexes)
            {
                dynamic find = doc.Paragraphs[n].Range.Find;
                find.ClearFormatting();
                find.Replacement.ClearFormatting();
                find.Text = op.Find;
                find.Replacement.Text = op.Replace ?? string.Empty;
                find.Forward = true;
                find.Wrap = 0;   // wdFindStop
                find.MatchCase = op.MatchCase == true;
                find.MatchWholeWord = false;
                find.MatchWildcards = false;

                // 位置参数：dynamic 调 COM 不支持命名参数（D7），参数表见 Word VBA 文档
                find.Execute(op.Find, op.MatchCase == true, false, false, false, false,
                    true, 0, false, op.Replace ?? string.Empty, 2 /*wdReplaceAll*/);
            }
        }

        private static void ApplyStyle(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var indexes = TargetIndexes(op, total);

            object style = null;
            var builtIn = (op.StyleBuiltIn ?? string.Empty).Trim();

            if (builtIn.Length > 0)
            {
                var id = BuiltInStyleId(builtIn);
                if (id != 0) style = id;
            }

            if (style == null && !string.IsNullOrWhiteSpace(op.Style))
            {
                // 本地化样式名（"标题 1"）：走 Styles 集合
                style = doc.Styles[op.Style];
            }

            if (style == null)
            {
                throw new InvalidOperationException("认不出这个样式名：" + (op.StyleBuiltIn ?? op.Style));
            }

            foreach (var n in indexes)
            {
                doc.Paragraphs[n].Style = style;
            }
        }

        /// <summary>
        /// 英文内置样式名 → WdBuiltinStyle 数值。
        /// 数字而不是名字：中文版 Word 的本地名是"标题 1"，英文名不一定解析得到。
        /// </summary>
        private static int BuiltInStyleId(string name)
        {
            switch (name.Replace(" ", string.Empty).ToLowerInvariant())
            {
                case "normal": return -1;
                case "heading1": return -2;
                case "heading2": return -3;
                case "heading3": return -4;
                case "heading4": return -5;
                case "heading5": return -6;
                case "heading6": return -7;
                case "heading7": return -8;
                case "heading8": return -9;
                case "heading9": return -10;
                case "title": return -63;
                case "subtitle": return -74;
                case "listparagraph": return -180;
                case "quote": return -181;
                case "intensequote": return -182;
                default: return 0;
            }
        }

        private static void ApplyFont(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var indexes = TargetIndexes(op, total);
            var font = op.Font as JsonObject;

            foreach (var n in indexes)
            {
                dynamic target = doc.Paragraphs[n].Range.Font;

                if (font?["bold"] is JsonValue bold && bold.TryGetValue<bool>(out var isBold))
                {
                    target.Bold = isBold ? -1 : 0;
                }

                if (font?["italic"] is JsonValue italic && italic.TryGetValue<bool>(out var isItalic))
                {
                    target.Italic = isItalic ? -1 : 0;
                }

                if (font?["size"] is JsonValue size && size.TryGetValue<double>(out var points) && points > 0)
                {
                    target.Size = (float)points;
                }

                if (font?["name"] is JsonValue nameValue && nameValue.TryGetValue<string>(out var fontName)
                    && !string.IsNullOrWhiteSpace(fontName))
                {
                    target.Name = fontName;
                }

                if (font?["color"] is JsonValue colorValue && colorValue.TryGetValue<string>(out var hex)
                    && !string.IsNullOrWhiteSpace(hex))
                {
                    target.Color = OleColor(hex!);
                }

                if (font?["underline"] is JsonNode underline)
                {
                    var mode = underline.GetValue<object>();
                    if (mode is bool flag)
                    {
                        target.Underline = flag ? 1 : 0;
                    }
                    else
                    {
                        var text = Convert.ToString(mode, CultureInfo.InvariantCulture) ?? string.Empty;
                        switch (text.Trim().ToLowerInvariant())
                        {
                            case "single": target.Underline = 1; break;
                            case "double": target.Underline = 3; break;
                            case "none": target.Underline = 0; break;
                            default:
                                if (int.TryParse(text, out var raw)) target.Underline = raw;
                                break;
                        }
                    }
                }
            }
        }

        private static void ApplyParagraphFormat(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var indexes = TargetIndexes(op, total);
            var format = op.Format as JsonObject;

            foreach (var n in indexes)
            {
                dynamic target = doc.Paragraphs[n].Format;

                if (format?["alignment"] is JsonValue alignValue && alignValue.TryGetValue<string>(out var align))
                {
                    switch ((align ?? string.Empty).Trim().ToLowerInvariant())
                    {
                        case "left": target.Alignment = 0; break;
                        case "center": target.Alignment = 1; break;
                        case "right": target.Alignment = 2; break;
                        case "justify": target.Alignment = 3; break;
                    }
                }

                if (format?["space_before"] is JsonValue before && before.TryGetValue<double>(out var beforePoints))
                {
                    target.SpaceBefore = (float)beforePoints;
                }

                if (format?["space_after"] is JsonValue after && after.TryGetValue<double>(out var afterPoints))
                {
                    target.SpaceAfter = (float)afterPoints;
                }

                if (format?["line_spacing"] is JsonValue spacing && spacing.TryGetValue<double>(out var spacingValue))
                {
                    // wdLineSpaceExactly：数值按磅解释，和模型/用户的直觉一致
                    target.LineSpacingRule = 4;
                    target.LineSpacing = (float)spacingValue;
                }

                if (format?["left_indent"] is JsonValue left && left.TryGetValue<double>(out var leftPoints))
                {
                    target.LeftIndent = (float)leftPoints;
                }

                if (format?["first_line_indent"] is JsonValue first && first.TryGetValue<double>(out var firstPoints))
                {
                    target.FirstLineIndent = (float)firstPoints;
                }
            }
        }

        /// <summary>
        /// 插一段。四种写法里只有两种是对的，这里都是**实测过的**（见 ADR-029）：
        ///
        /// | 写法 | 结果 |
        /// |---|---|
        /// | `Paragraphs.Add()` | 返回的是**最后一段**，赋值等于把它覆盖掉 —— 会丢内容 |
        /// | `Paragraphs(n).Range.InsertParagraphAfter()` | 段数不变，文字并进了下一段 |
        /// | `Paragraphs(n).Range.InsertBefore(text+"\r")` | 正确，段数 +1 |
        /// | 末尾：`InsertParagraphAfter()` + 写 `Paragraphs(last+1)`（**不带 \r**） | 正确 |
        /// </summary>
        private static void InsertParagraph(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var at = op.At ?? total + 1;
            var text = op.Text ?? string.Empty;
            var after = string.Equals(op.Position ?? "before", "after", StringComparison.OrdinalIgnoreCase);

            if (at > total)
            {
                // 末尾追加：InsertParagraphAfter 在这里会创建一个新段，写文本**不能带 \r**
                // （带了会再多一个空段，段数 +2）
                doc.Paragraphs(total).Range.InsertParagraphAfter();
                doc.Paragraphs(total + 1).Range.Text = text;
                return;
            }

            // 前插/后插都换算成"在某一号段之前插入"——这是唯一实测可靠的写法
            var before = after ? at + 1 : at;
            if (before > total)
            {
                doc.Paragraphs(total).Range.InsertParagraphAfter();
                doc.Paragraphs(total + 1).Range.Text = text;
                return;
            }

            doc.Paragraphs(before).Range.InsertBefore(text + "\r");
        }

        private static void DeleteParagraphs(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var indexes = TargetIndexes(op, total);

            // 从后往前删：正着删会让后面的索引全部错位。
            // Paragraphs(n).Range.Delete() 实测对最后一段也有效（段数真减一），
            // 不需要"删前一段的标记"那种绕法——那种会两段合并、内容错乱（试过）。
            for (var i = indexes.Count - 1; i >= 0; i--)
            {
                var n = indexes[i];
                if (n > TotalParagraphs(doc)) continue;
                if (TotalParagraphs(doc) <= 1) break;

                doc.Paragraphs[n].Range.Delete();
            }
        }

        private static void InsertTable(dynamic doc, WordOpItem op)
        {
            var rows = op.Rows ?? 1;
            var cols = op.Columns ?? 1;

            // 插到文档末尾：Content.End 指向最后一个段落标记之后，往前挪一格。
            // ADR-044：文末已经紧贴着一张表时，这个锚点会被 Word 并进上一张表内部
            // （2x2 再插 3x3 → 5x3 混合怪表）。判据与锚点只在 WordTableAnchor 定义一次，
            // 这里按 COM 真值调用：紧贴表尾就先补一个分隔段落，再取新的 End。
            // 表格后本来有正文段落时 gap 很大，旧写法安全，不追加空段（现有行为零变化）。
            var end = Convert.ToInt32(doc.Content.End, CultureInfo.InvariantCulture);
            var tableCount = Convert.ToInt32(doc.Tables.Count, CultureInfo.InvariantCulture);
            var lastTableEnd = 0;
            if (tableCount > 0)
            {
                dynamic lastTable = doc.Tables[tableCount];
                lastTableEnd = Convert.ToInt32(lastTable.Range.End, CultureInfo.InvariantCulture);
            }

            if (WordTableAnchor.NeedsTrailingParagraph(tableCount, end, lastTableEnd))
            {
                doc.Content.InsertParagraphAfter();
                end = Convert.ToInt32(doc.Content.End, CultureInfo.InvariantCulture);
            }

            var anchor = WordTableAnchor.AnchorOf(end);
            dynamic range = doc.Range(anchor, anchor);

            dynamic table = doc.Tables.Add(range, rows, cols);

            if (op.Values is { Count: > 0 })
            {
                for (var r = 0; r < rows; r++)
                {
                    for (var c = 0; c < cols; c++)
                    {
                        table.Cell(r + 1, c + 1).Range.Text = op.Values[r][c] ?? string.Empty;
                    }
                }
            }
        }

        /// <summary>
        /// 表格 op 的执行。API 形状全部来自 ADR-039 的独立 COM 探测：
        /// `Rows(2).Add()` 不是有效调用（Row 没有 Add），要用 `table.Rows.Add(BeforeRow)`；
        /// `Columns.Add(BeforeColumn)` 同理；删行列倒序执行，避免后面的索引整体左移。
        /// </summary>
        private static void ExecuteTableOp(dynamic doc, WordOpItem op)
        {
            dynamic table = doc.Tables[op.Table.Value];
            var count = op.Count ?? 1;

            switch (op.Op)
            {
                case "insert_table_row":
                    {
                        var rows = Convert.ToInt32(table.Rows.Count, CultureInfo.InvariantCulture);
                        var row = op.Row ?? rows + 1;
                        for (var i = 0; i < count; i++)
                        {
                            if (row > rows) table.Rows.Add();
                            else table.Rows.Add(table.Rows[row]);
                        }

                        break;
                    }

                case "delete_table_row":
                    {
                        var start = op.Row.Value;
                        for (var r = start + count - 1; r >= start; r--)
                        {
                            table.Rows[r].Delete();
                        }

                        break;
                    }

                case "insert_table_column":
                    {
                        var columns = Convert.ToInt32(table.Columns.Count, CultureInfo.InvariantCulture);
                        var column = op.Column ?? columns + 1;
                        for (var i = 0; i < count; i++)
                        {
                            if (column > columns) table.Columns.Add();
                            else table.Columns.Add(table.Columns[column]);
                        }

                        break;
                    }

                case "delete_table_column":
                    {
                        var start = op.Column.Value;
                        for (var c = start + count - 1; c >= start; c--)
                        {
                            table.Columns[c].Delete();
                        }

                        break;
                    }

                case "merge_table_cells":
                    table.Cell(op.Row.Value, op.Column.Value)
                        .Merge(table.Cell(op.ToRow.Value, op.ToColumn.Value));
                    break;

                case "split_table_cell":
                    table.Cell(op.Row.Value, op.Column.Value).Split(op.Rows.Value, op.Columns.Value);
                    break;

                case "set_table_cell_format":
                    {
                        var toRow = op.ToRow ?? op.Row.Value;
                        var toColumn = op.ToColumn ?? op.Column.Value;
                        var format = op.CellFormat as JsonObject;

                        for (var r = op.Row.Value; r <= toRow; r++)
                        {
                            for (var c = op.Column.Value; c <= toColumn; c++)
                            {
                                ApplyCellFormat(table.Cell(r, c), format);
                            }
                        }

                        break;
                    }

                case "set_table_style":
                    table.Style = ResolveTableStyle(doc, op.TableStyle);
                    break;
            }
        }

        /// <summary>单元格格式：值已在 ValidateCellFormat 验过，这里只做 COM 赋值。</summary>
        private static void ApplyCellFormat(dynamic cell, JsonObject format)
        {
            if (format?["shading"] is JsonValue shade && shade.TryGetValue<string>(out var shadeHex) && shadeHex is not null)
            {
                cell.Shading.BackgroundPatternColor = OleColor(shadeHex);
            }

            if (format?["font_color"] is JsonValue fontColor && fontColor.TryGetValue<string>(out var colorHex) && colorHex is not null)
            {
                cell.Range.Font.Color = OleColor(colorHex);
            }

            if (format?["vertical_alignment"] is JsonValue va && va.TryGetValue<string>(out var vertical) && vertical is not null)
            {
                switch (vertical.Trim().ToLowerInvariant())
                {
                    case "top": cell.VerticalAlignment = 0; break;
                    case "center": cell.VerticalAlignment = 1; break;
                    case "bottom": cell.VerticalAlignment = 2; break;
                }
            }

            if (format?["alignment"] is JsonValue align && align.TryGetValue<string>(out var alignText) && alignText is not null)
            {
                switch (alignText.Trim().ToLowerInvariant())
                {
                    case "left": cell.Range.ParagraphFormat.Alignment = 0; break;
                    case "center": cell.Range.ParagraphFormat.Alignment = 1; break;
                    case "right": cell.Range.ParagraphFormat.Alignment = 2; break;
                    case "justify": cell.Range.ParagraphFormat.Alignment = 3; break;
                }
            }

            if (format?["bold"] is JsonValue bold && bold.TryGetValue<bool>(out var isBold))
            {
                cell.Range.Font.Bold = isBold ? -1 : 0;
            }

            if (format?["italic"] is JsonValue italic && italic.TryGetValue<bool>(out var isItalic))
            {
                cell.Range.Font.Italic = isItalic ? -1 : 0;
            }

            if (format?["font_size"] is JsonValue size && size.TryGetValue<double>(out var points) && points > 0)
            {
                cell.Range.Font.Size = (float)points;
            }
        }

        private static void InsertToc(dynamic doc, WordOpItem op)
        {
            var total = TotalParagraphs(doc);
            var at = op.At ?? 1;
            if (at < 1) at = 1;
            if (at > total) at = total;

            dynamic range = doc.Paragraphs[at].Range;
            range.Collapse(1);   // wdCollapseStart：目录插在这一段之前

            doc.TablesOfContents.Add(
                range,
                op.UseBuiltInHeadingStyles != false,
                op.UpperHeadingLevel ?? 1,
                op.LowerHeadingLevel ?? 3,
                false,                                  // UseFields
                string.Empty,                           // TableID
                op.RightAlignPageNumbers != false,
                op.IncludePageNumbers != false,
                string.Empty,                           // AddedStyles
                true,                                   // UseHyperlinks
                true,                                   // HidePageNumbersInWeb
                true);                                  // UseOutlineLevels
        }

        /// <summary>
        /// 刷新所有域。**顺序不能反**：先逐个 TOC 重算条目，再刷主文域，最后刷页眉页脚。
        /// <c>doc.Fields.Update()</c> 不包含 <c>TablesOfContents</c>——真机造脏验证过，
        /// 只调它时新增标题不会进目录（返回 0 也不代表刷了 TOC）。
        /// </summary>
        private static void UpdateFields(dynamic doc)
        {
            int tocs;
            try { tocs = Convert.ToInt32(doc.TablesOfContents.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { tocs = 0; }

            for (var t = 1; t <= tocs; t++) doc.TablesOfContents[t].Update();

            try { doc.Fields.Update(); }
            catch (Exception) { /* 没有域可刷时个别版本会抛，不影响 TOC 已经刷完 */ }

            int sections;
            try { sections = Convert.ToInt32(doc.Sections.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { sections = 0; }

            for (var s = 1; s <= sections; s++)
            {
                dynamic section;
                try { section = doc.Sections[s]; }
                catch (Exception) { continue; }

                UpdateStoryFields(section.Headers);
                UpdateStoryFields(section.Footers);
            }
        }

        /// <summary>页眉页脚的页码域不在 <c>doc.Fields</c> 里，要按 story 单独刷。</summary>
        private static void UpdateStoryFields(dynamic collection)
        {
            int count;
            try { count = Convert.ToInt32(collection.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return; }

            for (var i = 1; i <= count; i++)
            {
                try { collection[i].Range.Fields.Update(); }
                catch (Exception) { /* 该 story 在当前节不存在时 COM 会抛，跳过 */ }
            }
        }

        private static void InsertBookmark(dynamic doc, WordOpItem op)
        {
            dynamic para = doc.Paragraphs[op.Paragraph.Value].Range;
            var start = Convert.ToInt32(para.Start, CultureInfo.InvariantCulture);
            var end = Convert.ToInt32(para.End, CultureInfo.InvariantCulture) - 1;  // 去掉段落标记
            var name = op.BookmarkName;
            var expected = Clean(Str(para.Text));

            doc.Bookmarks.Add(name, doc.Range(start, end));

            // 真机复现：段落紧跟在 TOC 域后时，域的结束标记占一个位置，
            // Word 会把书签起点一路吸附到文档开头（段落 4 的书签变成 0..252）。
            // 只有在**确实被吸附**时才把起点后移一格——普通段落盲移会吃掉第一个字。
            var actualStart = Convert.ToInt32(doc.Bookmarks[name].Range.Start, CultureInfo.InvariantCulture);
            if (actualStart != start && start + 1 <= end)
            {
                doc.Bookmarks[name].Delete();
                doc.Bookmarks.Add(name, doc.Range(start + 1, end));
            }

            // 工具自称成功不算数：读回范围文本与目标段逐字比对，对不上就撤回并报错，
            // 绝不留一个悄悄覆盖了整篇的书签。
            var text = Clean(Str(doc.Bookmarks[name].Range.Text));
            if (!string.Equals(text, expected, StringComparison.Ordinal))
            {
                doc.Bookmarks[name].Delete();
                throw new InvalidOperationException(
                    "书签范围没对准目标段落（读到「" + text + "」，应为「" + expected + "」），已撤回本次插入");
            }
        }

        /// <summary>
        /// 页眉/页脚执行。真机探测的四条结论都在这里兑现：
        /// ① 文本里的 {PAGE} / {NUMPAGES} 先写纯文本、再 Find 定位、再 <c>Fields.Add</c> 换成真域；
        /// ② 首页/偶数页要先开文档级开关；
        /// ③ 第 2 节起 <c>LinkToPrevious</c> 默认 True，必须先断开，否则前一节被一起改掉；
        /// ④ 插完域要读回 Fields.Count 核对，不能只看 COM 没抛异常。
        /// </summary>
        private static void SetHeaderFooter(dynamic doc, WordOpItem op)
        {
            var n = op.Section ?? 1;
            var kind = KindId(op.Kind);
            dynamic hf = HeaderFooterOf(doc, n, op.Target, op.Kind);

            if (op.LinkToPrevious == true)
            {
                hf.LinkToPrevious = true;
                return;
            }

            if (kind == WdHeaderFooterFirstPage) doc.PageSetup.DifferentFirstPageHeaderFooter = true;
            if (kind == WdHeaderFooterEvenPages) doc.PageSetup.OddAndEvenPagesHeaderFooter = true;

            if (n > 1 && IsTrue(hf.LinkToPrevious)) hf.LinkToPrevious = false;

            var text = op.Text ?? string.Empty;
            hf.Range.Text = text;

            ReplaceWithField(doc, hf, "{PAGE}", WdFieldPage);
            ReplaceWithField(doc, hf, "{NUMPAGES}", WdFieldNumPages);

            // 切换活动文档 / 刚新建文档时，PAGE 域结果可能还是 0；刷一次按当前排版重算
            hf.Range.Fields.Update();

            var expected = CountOccurrences(text, "{PAGE}", StringComparison.Ordinal)
                         + CountOccurrences(text, "{NUMPAGES}", StringComparison.Ordinal);
            var actual = Convert.ToInt32(hf.Range.Fields.Count, CultureInfo.InvariantCulture);
            if (actual < expected)
            {
                throw new InvalidOperationException(
                    "页眉占位没全部换成域：应有 " + expected + " 个，读回 " + actual + " 个");
            }
        }

        private static void ReplaceWithField(dynamic doc, dynamic hf, string token, int fieldType)
        {
            for (var guard = 0; guard < 20; guard++)
            {
                dynamic range = hf.Range;
                dynamic find = range.Find;
                find.ClearFormatting();
                find.Text = token;
                find.Forward = true;
                find.Wrap = 0;  // wdFindStop：只在这个 story 里找，别跑到正文去
                if (!IsTrue(find.Execute())) return;
                doc.Fields.Add(range, fieldType);
            }
        }

        /// <summary>
        /// 页面设置执行：一律走 <c>Sections(i).PageSetup</c>。真机探测：多节时
        /// <c>doc.PageSetup</c> 读回 9999999（未定义）、写它会作用到**所有**节，
        /// 所以只有「不传 section」这种明确要全改的情况才循环每一节。
        /// </summary>
        private static void SetPageSetup(dynamic doc, WordOpItem op)
        {
            if (op.PageSetup is not JsonObject spec) return;

            var sections = SectionCount(doc);
            var start = op.Section ?? 1;
            var end = op.Section ?? sections;

            for (var i = start; i <= end; i++)
            {
                dynamic ps = doc.Sections[i].PageSetup;

                // 顺序是硬的，**不能按模型给的 JSON 键顺序遍历**：真机探测到 Word 改
                // Orientation 会把四个页边距旋转 90°（L=3cm → B=3cm、R=2cm → T=2cm）。
                // 方向 / 纸型必须先设，四个边距最后设，读回才等于用户要的值。
                if (spec["orientation"] is JsonNode orientation)
                {
                    ps.Orientation = IsLandscape(orientation) ? 1 : 0;
                }

                if (spec["paper_size"] is JsonNode paper)
                {
                    ps.PaperSize = PaperSizeId(paper);
                }

                if (spec["top_margin"] is JsonNode top) ps.TopMargin = CmToPoints(top);
                if (spec["bottom_margin"] is JsonNode bottom) ps.BottomMargin = CmToPoints(bottom);
                if (spec["left_margin"] is JsonNode left) ps.LeftMargin = CmToPoints(left);
                if (spec["right_margin"] is JsonNode right) ps.RightMargin = CmToPoints(right);
            }

            if (spec["different_first_page"] is JsonValue first)
            {
                doc.PageSetup.DifferentFirstPageHeaderFooter = first.GetValue<bool>();
            }

            if (spec["odd_even_headers"] is JsonValue even)
            {
                doc.PageSetup.OddAndEvenPagesHeaderFooter = even.GetValue<bool>();
            }

            // 读回自检：四个给了的边距都逐项对账（Word 按 0.05 磅量化，容差 0.2 磅足够）。
            // 只查 left 会漏掉被 Orientation 旋转掉的另外三个。
            if (op.Section is int section)
            {
                dynamic ps = doc.Sections[section].PageSetup;
                VerifyMargin(spec, "top_margin", Convert.ToDouble(ps.TopMargin, CultureInfo.InvariantCulture), section);
                VerifyMargin(spec, "bottom_margin", Convert.ToDouble(ps.BottomMargin, CultureInfo.InvariantCulture), section);
                VerifyMargin(spec, "left_margin", Convert.ToDouble(ps.LeftMargin, CultureInfo.InvariantCulture), section);
                VerifyMargin(spec, "right_margin", Convert.ToDouble(ps.RightMargin, CultureInfo.InvariantCulture), section);
            }
        }

        private static void VerifyMargin(JsonObject spec, string key, double actual, int section)
        {
            if (spec[key] is not JsonNode node) return;

            var expected = CmToPoints(node);
            if (Math.Abs(actual - expected) > 0.2)
            {
                throw new InvalidOperationException(
                    "第 " + section + " 节 " + key + " 没设上：期望 "
                    + expected.ToString("F2", CultureInfo.InvariantCulture) + " 磅，读回 "
                    + actual.ToString("F2", CultureInfo.InvariantCulture) + " 磅");
            }
        }

        /// <summary>
        /// 插分节符。at 给定时要先把 Range 收缩到段首再插——否则 InsertBreak 会
        /// **替换掉整段内容**（真机探测）。插完读回节数，没 +1 就报错。
        /// </summary>
        private static void InsertSectionBreak(dynamic doc, WordOpItem op)
        {
            var before = SectionCount(doc);
            var type = BreakTypeId(op.BreakType);

            dynamic range;
            if (op.At is int at && at >= 1)
            {
                range = doc.Paragraphs[at].Range;
                range.Collapse(WdCollapseStart);
            }
            else
            {
                var end = Convert.ToInt32(doc.Content.End, CultureInfo.InvariantCulture);
                range = doc.Range(end - 1, end - 1);
            }

            range.InsertBreak(type);

            var after = SectionCount(doc);
            if (after != before + 1)
            {
                throw new InvalidOperationException("分节符没插上：节数 " + before + " → " + after);
            }
        }

        private static void AddComment(dynamic doc, WordOpItem op, OpPlan plan)
        {
            var total = TotalParagraphs(doc);
            var indexes = TargetIndexes(op, total);

            foreach (var n in indexes)
            {
                dynamic range = doc.Paragraphs[n].Range;
                dynamic added = doc.Comments.Add(range, op.Text ?? string.Empty);

                // COM 的 Comments.Add 返回 Comment，Index 才是真实序号（1-based）。
                // 没有 Id 这个属性；Index 在前面删掉批注后会重排，撤销必须倒序。
                int index = Convert.ToInt32(added.Index, CultureInfo.InvariantCulture);
                if (plan.Record?["before"]?["comment_indexes"] is JsonArray array)
                {
                    array.Add(index);
                }
            }
        }

        private static void ReplyComment(dynamic doc, WordOpItem op)
        {
            int index = op.CommentIndex ?? 0;
            int before = CommentCount(doc);
            dynamic comment = doc.Comments[index];

            // 第一个参数用目标批注的 Scope：Replies.Add 需要一个 Range，
            // Scope 就是这条批注挂着的正文范围（四轮探测 A 组实证）。
            // 回复会进顶层 Comments 集合（Count +1），二次回复被 Word 拍平到同一线程。
            comment.Replies.Add(comment.Scope, op.Text ?? string.Empty);

            // 读回自检：回复确实进了顶层集合，否则模型会以为成功。
            int after = CommentCount(doc);
            if (after != before + 1)
            {
                throw new InvalidOperationException("回复没进 Comments 集合：" + before + " → " + after + " 条");
            }
        }

        private static void ResolveComment(dynamic doc, WordOpItem op)
        {
            int index = op.CommentIndex ?? 0;
            var done = op.Done ?? true;

            doc.Comments[index].Done = done;

            // Done 是线程级：改主批注或任一回复，整条线程一起翻。
            // 读回自检只认目标这一条，别拿工具自称成功当数。
            if (IsTrue(doc.Comments[index].Done) != done)
            {
                throw new InvalidOperationException("第 " + index + " 条批注的解决状态没设上");
            }
        }

        private static void ResolveChanges(dynamic doc, WordOpItem op)
        {
            if (op.Op == "accept_changes") doc.Revisions.AcceptAll();
            else doc.Revisions.RejectAll();

            // 归零是硬判据：逐条 Accept/Reject 会留下半截修订，按段处理也一样。
            int left = Convert.ToInt32(doc.Revisions.Count, CultureInfo.InvariantCulture);
            if (left != 0)
            {
                throw new InvalidOperationException(op.Op + " 之后还剩 " + left + " 条修订");
            }
        }

        private static void DeleteComment(dynamic doc, WordOpItem op)
        {
            int index = op.CommentIndex ?? 0;

            // 带回复的主批注用 Delete() 会抛「如果不删除此评论的答复，则无法将其删除」，
            // DeleteRecursively 能一次删掉整条线程（探测 3-C 实证）。
            doc.Comments[index].DeleteRecursively();
        }

        // ── 小工具 ────────────────────────────────────────────

        private static dynamic ActiveDocument()
        {
            dynamic app = WordAddIn.App;
            if (app == null) return null;

            try { return app.ActiveDocument; }
            catch (Exception) { return null; }
        }

        private static int TotalParagraphs(dynamic doc) =>
            Convert.ToInt32(doc.Paragraphs.Count, CultureInfo.InvariantCulture);

        // ── 页眉 / 页面设置 / 分节的小工具 ────────────────────────

        private static int SectionCount(dynamic doc)
        {
            try { return Convert.ToInt32(doc.Sections.Count, CultureInfo.InvariantCulture); }
            catch (Exception) { return 0; }
        }

        private static dynamic HeaderFooterOf(dynamic doc, int section, string target, string kind)
        {
            var index = KindId(kind);
            return Lower(target) == "footer"
                ? doc.Sections[section].Footers[index]
                : doc.Sections[section].Headers[index];
        }

        private static string Lower(string value) => value is null ? string.Empty : value.Trim().ToLowerInvariant();

        private static int KindId(string kind)
        {
            switch (Lower(kind))
            {
                case "first": return WdHeaderFooterFirstPage;
                case "even": return WdHeaderFooterEvenPages;
                default: return WdHeaderFooterPrimary;
            }
        }

        private static string KindName(string kind)
        {
            switch (Lower(kind))
            {
                case "first": return "首页";
                case "even": return "偶数页";
                default: return "普通页";
            }
        }

        private static string TargetName(string target) => Lower(target) == "footer" ? "页脚" : "页眉";

        private static int BreakTypeId(string type)
        {
            switch (Lower(type))
            {
                case "continuous": return 3;   // wdSectionBreakContinuous
                case "even_page": return 4;    // wdSectionBreakEvenPage
                case "odd_page": return 5;     // wdSectionBreakOddPage
                default: return 2;             // wdSectionBreakNextPage
            }
        }

        /// <summary>JsonValue 的字符串要拿值，不能 ToString()——那会带上 JSON 引号。</summary>
        private static string NodeText(JsonNode node)
        {
            if (node is JsonValue value && value.TryGetValue<string>(out var text) && text is not null) return text;
            return node is null ? string.Empty : node.ToString();
        }

        private static bool IsLandscape(JsonNode node) => Lower(NodeText(node)) == "landscape";

        private static int PaperSizeId(JsonNode node)
        {
            switch (Lower(NodeText(node)))
            {
                case "a3": return 6;       // wdPaperA3
                case "letter": return 2;   // wdPaperLetter
                default: return 7;         // wdPaperA4
            }
        }

        /// <summary>
        /// 厘米 → 磅。**不调 <c>Application.CentimetersToPoints</c>**：真机探测在本机
        /// 一律报 0x80004005「未指定的错误」，int/float/经 doc.Application 都一样。
        /// </summary>
        private static double CmToPoints(JsonNode node)
        {
            var text = NodeText(node);
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var cm))
            {
                throw new InvalidOperationException("页边距要写成数字（厘米）：" + text);
            }

            return cm * PointsPerCm;
        }

        private static bool IsTrue(object value)
        {
            try { return Convert.ToBoolean(value, CultureInfo.InvariantCulture); }
            catch (Exception) { return false; }
        }

        private static int TargetParagraph(WordOpItem op)
        {
            if (op.Paragraph is int single) return single;
            if (op.Paragraphs is { Count: 1 }) return op.Paragraphs[0];
            return 0;
        }

        /// <summary>
        /// 展开目标段落：paragraph / paragraphs / from+to。
        /// 与 read_blocks 同一套语义，模型不用记两份规则。
        /// </summary>
        private static List<int> TargetIndexes(WordOpItem op, int total)
        {
            var list = new List<int>();

            if (op.Paragraphs is { Count: > 0 })
            {
                foreach (var n in op.Paragraphs)
                {
                    if (n >= 1) list.Add(n);
                }
            }
            else if (op.Paragraph is int single)
            {
                if (single >= 1) list.Add(single);
            }
            else if (op.From is int from && op.To is int to)
            {
                var upper = Math.Min(to, from + 2000);
                for (var i = from; i <= upper; i++) list.Add(i);
            }

            list.Sort();
            return list;
        }

        private static void Fail(OpPlan plan, string code, string message, string suggestion)
        {
            plan.Ok = false;
            plan.Code = code;
            plan.Message = message;
            plan.Suggestion = suggestion;
            plan.Text = message;
        }

        /// <summary>
        /// 把这一批的改动记进 journal（`users/journal/`）。撤销靠它反推，
        /// 所以**必须先落盘再回复用户**——写得成不成都如实写进 detail.journal。
        /// </summary>
        private static string WriteJournal(JsonArray records)
        {
            try
            {
                var journal = new Journal(AppPaths.DataDir);
                var taskId = "word-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture);
                var written = journal.Append(taskId, "word_apply_ops", new JsonObject { ["undo_records"] = records });
                return taskId + ":" + written;
            }
            catch (Exception ex)
            {
                WordAddIn.Error("journal", ex);
                return "failed:" + ex.Message;
            }
        }

        private static JsonObject Record(string op, string address, string before) => new JsonObject
        {
            ["op"] = op,
            ["address"] = address,
            ["before"] = before is null ? null : new JsonObject { ["text"] = before },
        };

        private static int CountRecords(List<OpPlan> plans)
        {
            var count = 0;
            foreach (var plan in plans)
            {
                if (plan.Ok && plan.Record != null) count++;
            }

            return count;
        }

        private static int CountOccurrences(string text, string find, StringComparison comparison)
        {
            var count = 0;
            var index = 0;

            while (true)
            {
                var hit = text.IndexOf(find, index, comparison);
                if (hit < 0) break;

                count++;
                index = hit + find.Length;
                if (index >= text.Length) break;
            }

            return count;
        }

        /// <summary>#RRGGBB → OLE 颜色（Word 的 Color 是 BGR 整数）。</summary>
        private static int OleColor(string hex)
        {
            var value = hex.TrimStart('#');
            if (value.Length != 6) throw new InvalidOperationException("颜色要写成 #RRGGBB：" + hex);

            var r = Convert.ToInt32(value.Substring(0, 2), 16);
            var g = Convert.ToInt32(value.Substring(2, 2), 16);
            var b = Convert.ToInt32(value.Substring(4, 2), 16);

            return r + (g << 8) + (b << 16);
        }

        private static string DescribeFont(JsonNode font)
        {
            if (font is not JsonObject obj) return "（空）";

            var parts = new List<string>();
            foreach (var pair in obj)
            {
                parts.Add(pair.Key + "=" + (pair.Value?.ToString() ?? "null"));
            }

            return string.Join(",", parts);
        }

        private static string DescribeFormat(JsonNode format)
        {
            if (format is not JsonObject obj) return "（空）";

            var parts = new List<string>();
            foreach (var pair in obj)
            {
                parts.Add(pair.Key + "=" + (pair.Value?.ToString() ?? "null"));
            }

            return string.Join(",", parts);
        }

        private static string JoinNumbers(JsonArray array)
        {
            var parts = new List<string>();
            foreach (var node in array) parts.Add(node?.ToString() ?? string.Empty);
            return string.Join(",", parts);
        }

        private static string JoinNumbers(List<int> numbers)
        {
            var parts = new List<string>();
            foreach (var n in numbers) parts.Add(n.ToString(CultureInfo.InvariantCulture));
            return string.Join(",", parts);
        }

        internal static string Clean(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.TrimEnd('\r', '\n', '\a', ' ');
        }

        private static string Clip(string text, int max)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text!.Length <= max ? text : text.Substring(0, max) + "…";
        }

        internal static string Str(object value)
        {
            if (value == null || value is DBNull) return string.Empty;
            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }
    }
}
