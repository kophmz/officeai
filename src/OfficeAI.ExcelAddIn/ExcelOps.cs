using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json.Nodes;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// <c>apply_ops</c>：一批写操作的提交。
    ///
    /// 两条硬规则原样保留（ADR-007 / ADR-008）：
    /// 1. <c>dry_run</c> 默认 **true**，模型必须先预演再提交；
    /// 2. **dry_run 与真实执行共用同一个 Plan 阶段**，dry 只是不调写方法。
    ///    另写一份"预估逻辑"迟早和真实执行分叉，那种 dry_run 比没有更危险。
    ///
    /// "按**批前**状态判定覆盖"也是靠两阶段实现的：Plan 阶段先把整批的 before 快照全拍完，
    /// 执行阶段不再改判。否则"先插行再往新行写值"会被误判成覆盖已有内容。
    ///
    /// **与 Bridge 的差异（必须知道）**：Office.js 有 <c>mergeUndoGroup</c> 能把整批合成
    /// 一条原生撤销，COM 没有对应能力。所以 <c>commit_mode=atomic</c> 在这里只表示
    /// "遇到失败就停、不继续做后面的"，**不产生 Excel 原生的一条撤销**；
    /// 撤销走任务级 journal。这个降级会在 <c>warnings</c> 里明说，不假装支持。
    /// </summary>
    internal static partial class ExcelOps
    {
        /// <summary>这一版实现的 op。契约里的词表更大，其余返回 <c>unsupported</c>（不自动重试）。</summary>
        private static readonly HashSet<string> Implemented =
            new(OpCatalog.Names(ToolHosts.Excel), StringComparer.Ordinal);

        /// <summary>undo 记录里最多保存这么多格的原值，超过就标 truncated（避免 journal 撑爆）。</summary>
        private const int MaxSnapshotCells = 2000;

        public static ToolEnvelope Apply(ApplyOpsArgs args)
        {
            var dryRun = args.EffectiveDryRun;
            var confirm = args.EffectiveConfirm;
            var atomic = args.EffectiveCommitMode == CommitModes.Atomic;

            var plans = new List<OpPlan>();
            var failures = new JsonArray();
            var needConfirm = new JsonArray();
            var overwrote = new JsonArray();

            /* 失败详情（P0-4）：usage / valid_range / available / did_you_mean 全部由
             * Contracts 的 FailureHints 从 OpCatalog + 契约 record 生成，两侧宿主共用一份。
             * 只有真出现失败才去 COM 读表名，成功的写批不多这一次调用。 */
            // 加载项项目未开 nullable 上下文：这里不写 `?`，运行时的 null 语义不变
            FailureHintContext hints = null;

            void AddFailure(OpPlan plan, string code, string message, string fix = null)
            {
                hints ??= FailureHints.Context(
                    ToolHosts.Excel,
                    FailureHints.ExcelRange(),
                    new JsonObject { ["sheets"] = SheetNames() });

                failures.Add(hints.Failure(
                    plan.Op.Op, plan.Index, code, message, fix, FailureHints.Submitted(plan.Op)));
            }

            /* 本批前面刚 create_sheet 建出来的表名。
             *
             * 为什么要它：规划跑在**批前状态**上，新表这时还没进工作簿，
             * 于是"建表 + 往里写内容"这种最自然的写法必然规划失败，模型只能拆成两批
             * ——每批多一轮模型往返（约 1.5s）。真机上就是这么白花一轮的：
             * 一次 6 步的任务里，第 3 步是"3 条 op 规划失败"，第 4 步才是建表。
             * 新建的表必然是空的，所以这类 op 没有覆盖风险、也没有快照可拍，
             * 乐观放行到执行阶段（那时表已经在了）是安全的。 */
            var pending = new HashSet<string>(StringComparer.Ordinal);

            // ── 阶段一：按批前状态规划（快照也在这里拍完） ──
            for (var i = 0; i < args.Ops.Count; i++)
            {
                var plan = Plan(args.Ops[i], i, pending);
                plans.Add(plan);

                if (!plan.Ok)
                {
                    // plan.Suggestion 以前算完就丢了；现在它进 failures[].fix
                    AddFailure(plan, plan.Code, plan.Message, plan.Suggestion);
                    continue;
                }

                // 两条互斥不了：一条 op 既可能覆盖内容、又可能是销毁类（目前没有这种，但别靠假设）
                if (plan.NeedsConfirm) needConfirm.Add(plan.Index + 1);
                if (plan.Overwrites) overwrote.Add(plan.Index + 1);

                if (plan.Op.Op == "create_sheet" && !string.IsNullOrWhiteSpace(plan.Op.Name))
                {
                    pending.Add(plan.Op.Name!.Trim());
                }
            }

            /* 覆盖已有内容**不再问人**（ADR-049）。
             *
             * 快照在规划阶段就拍好了（plan.Record → 执行后进 journal），改错了 undo 能退回去；
             * 拦下来问一句只多一轮往返，用户还看不见"撤销"这个更实在的出口。
             * 语义：写就写，错了能撤。
             *
             * 只剩一类必须问：**journal 反推不回来的销毁**（删表 / 删表行）。
             * 它们没有快照，undo 撤不了，静默执行就是真的丢东西。
             * break_links 同属这一类（见 LinkTools）。 */
            if (needConfirm.Count > 0 && !confirm && !dryRun)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.NeedConfirm,
                    "第 " + JoinNumbers(needConfirm) + " 条会销毁结构（删表 / 删表行），"
                    + "这类改动 journal 撤不回来，需要用户确认",
                    "把这批会删掉什么告诉用户，得到同意后再用 confirm=true 重提；"
                    + "只是覆盖内容的话不需要确认，直接提就行",
                    new JsonObject { ["ops"] = needConfirm, ["destructive"] = true });
            }

            // atomic：任何一条规划失败就整批不做，避免"改了一半"
            if (atomic && failures.Count > 0)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.NeedFix,
                    "有 " + failures.Count + " 条 op 规划失败，atomic 模式下整批未执行",
                    "按 detail.failures 修正后重提；确实要部分成功就用 commit_mode=best_effort",
                    new JsonObject { ["failures"] = failures, ["dry_run"] = dryRun });
            }

            // 记下这批到底要做什么 op：出问题时日志里能直接看出模型调了什么
            Diag.Write("apply_ops_plan", row =>
            {
                var names = new JsonArray();
                foreach (var plan in plans) names.Add(JsonValue.Create(plan.Op.Op));
                row["ops"] = names;
                row["dry_run"] = dryRun;
            });

            if (dryRun)
            {
                var dryLines = new List<string>();
                foreach (var plan in plans)
                {
                    if (plan.Ok) dryLines.Add(plan.Text);
                }

                dryLines.Insert(0, "预演（未改动任何格子）：" + dryLines.Count + " 条 op"
                    + (failures.Count > 0 ? "，" + failures.Count + " 条有问题" : string.Empty));

                var dryDetail = new JsonObject
                {
                    ["dry_run"] = true,
                    ["commit_mode"] = atomic ? "atomic" : "best_effort",
                    // 预估撤销条数：预演没写盘，所以用 estimated_ 前缀，不叫 applied_
                    ["estimated_undo_records"] = CountRecords(plans),
                    ["ops"] = args.Ops.Count,
                    ["failures"] = failures,
                };

                if (needConfirm.Count > 0) dryDetail["needs_confirm"] = needConfirm;
                if (overwrote.Count > 0) dryDetail["overwrites"] = overwrote;
                if (UndoTruncated(plans)) dryDetail["undo_truncated"] = true;

                return dryLines.Count > 0 && failures.Count == 0
                    ? ToolEnvelope.Success("apply_ops", dryLines, dryDetail)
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

            foreach (var plan in plans)
            {
                if (!plan.Ok)
                {
                    if (atomic) break;
                    continue;
                }

                try
                {
                    Execute(plan.Op);
                    applied++;
                    lines.Add(plan.Text);

                    if (plan.Record != null) records.Add(plan.Record);
                }
                catch (Exception ex)
                {
                    AddFailure(plan, ErrorCodes.Internal, ex.Message);

                    Diag.Error("apply_ops:" + plan.Op.Op, ex);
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

            var undoneNote = records.Count > 0 ? WriteJournal("apply_ops", records) : null;

            /* 写完立刻回读一遍：公式算出 #REF! / #VALUE! 时模型从 plan 里看不出来，
             * 会照样说"已完成"。这是"表看着改好了、其实整列错误"的最后一道拦截。 */
            var writtenErrors = ScanWrittenErrors(plans);

            var detailOut = new JsonObject
            {
                ["dry_run"] = false,
                ["commit_mode"] = atomic ? "atomic" : "best_effort",
                ["applied_ops"] = applied,
                ["undo_records"] = records.Count,
                ["failures"] = failures,
            };

            /* 覆盖了哪些 op：界面据此写「已应用 3 项修改（其中 2 项覆盖了原有内容）」。
             * 拆掉确认闸门之后，这是用户唯一还能看见"我刚盖掉了东西"的地方——不能省。 */
            if (overwrote.Count > 0) detailOut["overwrote"] = overwrote;

            /* 快照超过 2000 格时 before 是空的（只留 truncated 标记），这批撤不回来。
             * 必须如实说，否则界面会挂一个点了没用的撤销按钮。 */
            if (UndoTruncated(plans)) detailOut["undo_truncated"] = true;

            if (writtenErrors.Count > 0)
            {
                detailOut["formula_errors"] = writtenErrors;

                var samples = new List<string>();
                for (var i = 0; i < writtenErrors.Count && i < 5; i++)
                {
                    samples.Add(writtenErrors[i]!["sheet"] + "!" + writtenErrors[i]!["address"]
                        + "=" + writtenErrors[i]!["value"]);
                }

                lines.Add("⚠ 写入后有 " + writtenErrors.Count + " 个公式错误值：" + string.Join("、", samples)
                    + "。先把它修掉再收尾，别报完成。");
            }

            if (undoneNote != null) detailOut["journal"] = undoneNote;

            var warningsOut = new List<string>();

            // COM 没有 mergeUndoGroup：整批撤销要靠任务级 journal，不能假装有原生撤销
            if (atomic && applied > 1) warningsOut.Add("undo_via_journal_only");

            if (failures.Count > 0) warningsOut.Add("partial_success");
            if (writtenErrors.Count > 0) warningsOut.Add("formula_error_after_write");

            var summary = "已执行 " + applied + " 条 op"
                + (records.Count > 0 ? "，记下 " + records.Count + " 条撤销记录" : string.Empty)
                + (failures.Count > 0 ? "，" + failures.Count + " 条失败" : string.Empty);

            lines.Insert(0, summary);

            return ToolEnvelope.Success("apply_ops", lines, detailOut,
                warningsOut.Count > 0 ? warningsOut : null);
        }

        /// <summary>
        /// 失败信封里的 <c>available.sheets</c>：**真从 COM 读**，不在代码里写一份表名清单。
        /// 读不到就留空——失败详情本身不能把整批再炸一次。
        /// </summary>
        private static JsonArray SheetNames()
        {
            var names = new JsonArray();
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic sheets = app.Worksheets;
                var count = Convert.ToInt32(sheets.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count; i++)
                {
                    names.Add(Convert.ToString(sheets.Item(i).Name, CultureInfo.InvariantCulture) ?? string.Empty);
                }
            }
            catch (Exception)
            {
                // 没打开工作簿时 app.Worksheets 会抛；空清单是可接受的降级
            }

            return names;
        }

        /// <summary>
        /// 撤销一次写批。恢复计划由 <see cref="Journal.PlanUndo"/> 反推（ADR-020 那段一直没人调），
        /// 执行仍走 <see cref="Apply"/>——校验、覆盖判定、journal 只有一份实现。
        /// </summary>
        public static ToolEnvelope Undo(UndoArgs args)
        {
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
                        "只有真落盘的 apply_ops 才会记 journal；先改一次再撤");
                }
            }

            if (!journal.Exists(taskId))
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "journal 里没有任务 " + taskId,
                    "task_id 来自写工具的 detail.journal，形如 pane-20261109-191925:1");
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

            var ops = new List<OpItem>();
            foreach (var node in plan.Ops)
            {
                var item = System.Text.Json.JsonSerializer.Deserialize<OpItem>(node.ToJsonString(), CoreJson.Options);
                if (item != null) ops.Add(item);
            }

            // 预览走 dry_run（只规划），不要走"执行但被 need_confirm 挡"——
            // 撤销本来就要覆盖当前内容，拿 need_confirm 当预览等于什么都没告诉用户
            var result = Apply(new ApplyOpsArgs
            {
                Ops = ops,
                DryRun = !args.EffectiveConfirm,
                Confirm = args.EffectiveConfirm,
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

            /* 恢复失败时把 Apply 的 detail 带上。否则用户只看到
             * 「有 1 条 op 规划失败」——是哪条、为什么，全在 failures 里，被这一层
             * 新建的 detail 盖掉了，等于报错不报原因。 */
            if (!result.Ok) detail["apply"] = result.Detail?.DeepClone();

            return result with { Op = "undo", Plan = lines, Detail = detail };
        }

        // ── 规划 ──────────────────────────────────────────────

        private sealed class OpPlan
        {
            internal OpItem Op;
            internal int Index;
            internal bool Ok = true;

            /// <summary>
            /// 会盖掉已有内容或公式。**不拦**（快照已拍，改错了靠 undo 退），只进回包让界面能写
            /// 「已应用 N 项，其中 M 项覆盖了原有内容」。
            /// </summary>
            internal bool Overwrites;

            /// <summary>
            /// 会销毁结构（删表 / 删表行）。**没有快照**，journal 反推不回来，仍然停下来问人。
            /// </summary>
            internal bool NeedsConfirm;

            internal string Code;
            internal string Message;
            internal string Suggestion;
            internal string Text;
            internal JsonObject Record;
        }

        private static OpPlan Plan(OpItem op, int index, HashSet<string> pending)
        {
            var plan = new OpPlan { Op = op, Index = index };
            var at = "第 " + (index + 1) + " 条（" + op.Op + "）";

            if (!Implemented.Contains(op.Op))
            {
                return Fail(plan, ErrorCodes.Unsupported,
                    at + "：这个宿主还没实现 " + op.Op,
                    "当前支持：" + string.Join(" / ", Implemented));
            }

            // 指向「本批刚建的表」的 op：表还不在工作簿里，按批前状态规划必然失败
            if (pending.Count > 0 && PendingSheetOf(op, pending, out var pendingName))
            {
                PlanOnPendingSheet(plan, op, pendingName, at);
                return plan;
            }

            try
            {
                switch (op.Op)
                {
                    case "set_values":
                    case "set_formulas":
                        PlanWrite(plan, op, at);
                        break;

                    case "set_cell":
                        PlanSetCell(plan, op, at);
                        break;

                    case "fill_range":
                    case "copy_range":
                    case "move_range":
                    case "convert_to_values":
                        PlanBlock(plan, op, at);
                        break;

                    case "clear":
                        PlanClear(plan, op, at);
                        break;

                    case "set_number_format":
                        PlanNumberFormat(plan, op, at);
                        break;

                    case "format_range":
                        PlanRange(plan, op, at);
                        break;

                    case "merge":
                    case "unmerge":
                        PlanMerge(plan, op, at);
                        break;

                    case "insert_rows":
                    case "delete_rows":
                    case "insert_cols":
                    case "delete_cols":
                        PlanRowCol(plan, op, at);
                        break;

                    case "create_sheet":
                        PlanCreateSheet(plan, op, at);
                        break;

                    case "rename_sheet":
                        PlanRenameSheet(plan, op, at);
                        break;

                    case "set_col_width":
                        PlanColWidth(plan, op, at);
                        break;

                    case "freeze_panes":
                        PlanFreeze(plan, op, at);
                        break;

                    case "sort":
                    case "remove_duplicates":
                    case "find_replace":
                    case "create_table":
                    case "create_chart":
                        PlanOverRange(plan, op, at);
                        break;

                    case "copy_sheet":
                        PlanCopySheet(plan, op, at);
                        break;

                    case "filter":
                        PlanFilter(plan, op, at);
                        break;

                    case "conditional_format":
                        PlanConditional(plan, op, at);
                        break;

                    case "create_pivot":
                        PlanPivot(plan, op, at);
                        break;

                    // 其余 op 都在 ExcelOps.Misc.cs 里统一规划（多半是"改设置"，不算数据变更）
                    case "set_row_height":
                    case "set_rows_hidden":
                    case "set_cols_hidden":
                    case "delete_sheet":
                    case "move_sheet":
                    case "set_sheet_hidden":
                    case "protect_sheet":
                    case "clear_filter":
                    case "set_filter_criteria":
                    case "clear_conditional_formats":
                    case "add_table_row":
                    case "delete_table_row":
                    case "delete_table":
                    case "set_data_validation":
                    case "set_note":
                    case "set_hyperlink":
                    case "add_defined_name":
                    case "delete_defined_name":
                    case "set_page_setup":
                    case "edit_chart":
                    case "delete_visual":
                    case "add_sparkline":
                    case "add_shape":
                    case "refresh_pivot":
                        PlanMisc(plan, op, at);
                        break;

                    default:
                        Fail(plan, ErrorCodes.Unsupported, at + "：未实现", null);
                        break;
                }
            }
            catch (Exception ex)
            {
                Fail(plan, ErrorCodes.InvalidRange, at + "：" + ex.Message,
                    "检查工作表名与 A1 地址；跨表写用 \"表名!A1:B2\"");
            }

            return plan;
        }

        private static OpPlan Fail(OpPlan plan, string code, string message, string suggestion)
        {
            plan.Ok = false;
            plan.Code = code;
            plan.Message = message;
            plan.Suggestion = suggestion;
            return plan;
        }

        private static void PlanWrite(OpPlan plan, OpItem op, string at)
        {
            var isValues = op.Op == "set_values";
            var rows = isValues ? (op.Values?.Count ?? 0) : (op.Formulas?.Count ?? 0);
            var cols = rows > 0
                ? (isValues ? op.Values![0].Count : op.Formulas![0].Count)
                : 0;

            if (rows == 0 || cols == 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：数据是空的", "传二维数组");
                return;
            }

            dynamic range = ResolveRange(op, out var sheetName);
            var rangeRows = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
            var rangeCols = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

            // 形状必须一致：Excel 会按左上角铺开，形状不匹配会静默写错位置
            if (rangeRows != rows || rangeCols != cols)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：数据是 " + rows + "×" + cols + "，但 " + ExcelTools.Str(range.Address)
                    + " 是 " + rangeRows + "×" + rangeCols,
                    "address 写成与数据同形状的区域，如 A1:C3");
                return;
            }

            var address = ExcelTools.Str(range.Address);
            plan.Record = Snapshot(op.Op, range, rangeRows * rangeCols);

            if (HasContent(range))
            {
                plan.Overwrites = true;
                plan.Text = address + " ← 覆盖已有内容（" + rows + "×" + cols + "）";
            }
            else
            {
                plan.Text = address + " ← " + rows + "×" + cols + (isValues ? " 个值" : " 条公式");
            }
        }

        private static void PlanClear(OpPlan plan, OpItem op, string at)
        {
            var what = op.What ?? "contents";
            dynamic range = ResolveRange(op, out _);
            var address = ExcelTools.Str(range.Address);

            plan.Record = Snapshot(op.Op, range,
                Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture)
                * Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture));

            if (HasContent(range)) plan.Overwrites = true;
            plan.Text = address + " ← 清除（" + what + "）";
        }

        private static void PlanNumberFormat(OpPlan plan, OpItem op, string at)
        {
            var format = op.Format?.GetValue<string>();
            if (string.IsNullOrWhiteSpace(format))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：format 必须是格式串", "如 \"#,##0.00\"");
                return;
            }

            dynamic range = ResolveRange(op, out _);
            plan.Text = ExcelTools.Str(range.Address) + " ← 数字格式 " + format;
        }

        private static void PlanRange(OpPlan plan, OpItem op, string at)
        {
            if (op.Format is not JsonObject)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：format 必须是对象",
                    "如 {\"bold\":true,\"fill\":\"#FFF2CC\"}");
                return;
            }

            dynamic range = ResolveRange(op, out _);
            plan.Text = ExcelTools.Str(range.Address) + " ← 改格式 " + DescribeFormat(op.Format);
        }

        private static void PlanMerge(OpPlan plan, OpItem op, string at)
        {
            dynamic range = ResolveRange(op, out _);
            plan.Text = ExcelTools.Str(range.Address) + (op.Op == "merge" ? " ← 合并" : " ← 取消合并");
        }

        private static void PlanRowCol(OpPlan plan, OpItem op, string at)
        {
            var count = op.Count ?? 1;
            if (op.At is null or < 1 || count < 1)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：at 和 count 都必须 ≥1", "at 是 1-based 起始行（列）");
                return;
            }

            dynamic sheet = ExcelTools.SheetOf(op.Sheet);
            var name = ExcelTools.Str(sheet.Name);
            var isRow = op.Op.EndsWith("rows", StringComparison.Ordinal);

            plan.Text = name + " ← " + (isRow ? "第 " + op.At + " 行起 " : "第 " + op.At + " 列起 ")
                + (op.Op.StartsWith("insert", StringComparison.Ordinal) ? "插入 " : "删除 ") + count
                + (isRow ? " 行" : " 列");
        }

        /// <summary>这个 op 作用的表是不是本批刚建的（看 sheet 字段，或 address 的「表名!」前缀）。</summary>
        private static bool PendingSheetOf(OpItem op, HashSet<string> pending, out string name)
        {
            name = (op.Sheet ?? string.Empty).Trim();

            var bare = op.Address ?? string.Empty;
            var bang = bare.LastIndexOf('!');
            if (name.Length == 0 && bang >= 0) name = bare.Substring(0, bang).Trim('\'');

            name = name.Trim();
            return name.Length > 0 && pending.Contains(name);
        }

        /// <summary>
        /// 这些 op 靠 address 定位。新表的 UsedRange 只有 A1，所以空地址会写错地方——
        /// 别的 op（列宽、冻结、排序…）不靠 address，放行就行。
        /// </summary>
        private static readonly HashSet<string> NeedsExplicitAddress = new(StringComparer.Ordinal)
        {
            "set_values", "set_formulas", "set_cell", "clear",
            "format_range", "set_number_format", "merge", "unmerge",
        };

        /// <summary>
        /// 指向「本批刚建的表」的 op：不做批前校验、不拍快照（新表是空的，没东西可覆盖），
        /// 只生成一句能看懂的 plan，真正能不能做交给执行阶段。
        ///
        /// 这是"建表 + 写内容 + 调宽"能塞进同一批的前提；否则模型只能拆两批，
        /// 每批白花一轮模型往返。
        /// </summary>
        private static void PlanOnPendingSheet(OpPlan plan, OpItem op, string sheetName, string at)
        {
            var address = op.Address ?? string.Empty;
            var bang = address.LastIndexOf('!');
            if (bang >= 0) address = address.Substring(bang + 1);
            address = address.Trim();

            if (address.Length == 0 && NeedsExplicitAddress.Contains(op.Op))
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：往新建的「" + sheetName + "」写内容要给明确地址",
                    "如 总览!A1:C8；新表是空的，空地址会被当成 UsedRange（只有 A1）");
                return;
            }

            plan.Text = sheetName + (address.Length > 0 ? "!" + address : string.Empty)
                + " ← " + op.Op + "（本批新建的表，执行时已存在）";
        }

        private static void PlanCreateSheet(OpPlan plan, OpItem op, string at)
        {
            if (string.IsNullOrWhiteSpace(op.Name))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：name 必填", "给新工作表一个名字");
                return;
            }

            plan.Text = "新建工作表 " + op.Name;
        }

        private static void PlanRenameSheet(OpPlan plan, OpItem op, string at)
        {
            if (string.IsNullOrWhiteSpace(op.Sheet) || string.IsNullOrWhiteSpace(op.Name))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：sheet 和 name 都必填", "sheet 是原表名，name 是新表名");
                return;
            }

            dynamic sheet = ExcelTools.SheetOf(op.Sheet);
            if (sheet == null)
            {
                Fail(plan, ErrorCodes.SheetNotFound, at + "：找不到工作表 " + op.Sheet, "先调 list_sheets");
                return;
            }

            plan.Text = ExcelTools.Str(sheet.Name) + " ← 重命名为 " + op.Name;
        }

        private static void PlanColWidth(OpPlan plan, OpItem op, string at)
        {
            if (op.Columns is null || op.Columns.Count == 0 || op.Width is null or <= 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：columns 和 width 必填", "如 columns=[1,2], width=12");
                return;
            }

            plan.Text = "列 " + string.Join(",", op.Columns) + " ← 宽度 " + op.Width + " 字符";
        }

        private static void PlanFreeze(OpPlan plan, OpItem op, string at)
        {
            dynamic sheet = ExcelTools.SheetOf(op.Sheet);
            if (sheet == null)
            {
                Fail(plan, ErrorCodes.SheetNotFound, at + "：找不到工作表 " + op.Sheet, "先调 list_sheets");
                return;
            }

            plan.Text = ExcelTools.Str(sheet.Name) + " ← 冻结 " + (op.Rows ?? 0) + " 行 / " + (op.Cols ?? 0) + " 列";
        }

        /// <summary>
        /// 这五个 op 都作用在一块区域上，规划阶段只需要确认区域能解析出来。
        /// **不拍 before 快照**：排序/去重/替换/建表/建图的撤销语义与"写值"完全不同，
        /// 记一份原值也恢复不了，硬记只会让 journal 变大而不能用。
        /// </summary>
        private static void PlanOverRange(OpPlan plan, OpItem op, string at)
        {
            dynamic range = ResolveRange(op, out _);
            var address = ExcelTools.Str(range.Address);

            switch (op.Op)
            {
                case "sort":
                    plan.Text = address + " ← 按 " + op.Keys.Count + " 个键排序"
                        + (op.HasHeader == true ? "（首行是表头）" : string.Empty);
                    break;
                case "remove_duplicates":
                    plan.Text = address + " ← 按列 " + string.Join(",", op.Columns)
                        + " 去重" + (op.HasHeader == true ? "（首行是表头）" : string.Empty);
                    break;
                case "find_replace":
                    plan.Text = address + " ← 把「" + op.Find + "」替换成「" + (op.Replace ?? "") + "」";
                    break;
                case "create_table":
                    plan.Text = address + " ← 建成表格对象"
                        + (string.IsNullOrWhiteSpace(op.Style) ? string.Empty : "（" + op.Style + "）");
                    break;
                default:
                    plan.Text = address + " ← 插入 " + op.ChartType + " 图表";
                    break;
            }
        }

        private static void PlanFilter(OpPlan plan, OpItem op, string at)
        {
            dynamic range = ResolveRange(op, out _);
            var column = op.Filter!["column"]!.GetValue<int>();

            plan.Text = ExcelTools.Str(range.Address) + " ← 按第 " + column + " 列筛选";
        }

        private static void PlanConditional(OpPlan plan, OpItem op, string at)
        {
            dynamic range = ResolveRange(op, out _);
            var rule = op.Rule!;

            plan.Text = ExcelTools.Str(range.Address) + " ← 条件格式（"
                + (rule["type"]?.GetValue<string>() ?? "?") + "）";
        }

        /// <summary>
        /// 透视表的**预检比什么都重要**：模型给的是列名，源表没有这一列时 Excel 不会报错，
        /// 只会建出一张少字段的透视表——用户看到的是"数对不上"，而日志里一片成功。
        /// 所以先把源表表头读出来逐个核对。
        /// </summary>
        private static void PlanPivot(OpPlan plan, OpItem op, string at)
        {
            dynamic source = ResolveAddress(op.Source);
            dynamic target = ResolveRange(op, out _);

            var headers = ReadHeaders(source);

            var wanted = new List<string>();
            foreach (var field in op.PivotRows) wanted.Add(field);
            if (op.PivotColumns != null) foreach (var field in op.PivotColumns) wanted.Add(field);
            if (op.Filters != null) foreach (var field in op.Filters) wanted.Add(field);
            foreach (var value in op.ValueFields) wanted.Add(value.Field);

            var missing = new List<string>();
            foreach (var name in wanted)
            {
                if (!headers.Contains(name)) missing.Add(name);
            }

            if (missing.Count > 0)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：源表没有这些列：" + string.Join("、", missing),
                    "源表实际表头：" + string.Join("、", headers));
                return;
            }

            plan.Text = "在 " + ExcelTools.Str(target.Address) + " 建透视表「" + op.Name
                + "」：行 " + string.Join("/", op.PivotRows)
                + "，值 " + op.ValueFields.Count + " 个";
        }

        private static List<string> ReadHeaders(dynamic source)
        {
            var headers = new List<string>();

            try
            {
                dynamic row = source.Rows[1];
                var cols = Convert.ToInt32(row.Columns.Count, CultureInfo.InvariantCulture);
                var matrix = ExcelTools.AsMatrix(row.Value2, 1, cols);

                for (var c = 1; c <= cols; c++)
                {
                    var text = ExcelTools.Str(ExcelTools.CellAt(matrix, 1, c)).Trim();
                    headers.Add(text);
                }
            }
            catch (Exception)
            {
                // 读不到表头就当作"没有这一列"，让模型看到明确的失败而不是建出空表
            }

            return headers;
        }

        private static void PlanCopySheet(OpPlan plan, OpItem op, string at)
        {
            dynamic sheet = ExcelTools.SheetOf(op.Sheet);
            if (sheet == null)
            {
                Fail(plan, ErrorCodes.SheetNotFound, at + "：找不到工作表 " + op.Sheet, "先调 list_sheets");
                return;
            }

            plan.Text = "复制工作表 " + ExcelTools.Str(sheet.Name)
                + "（放在" + (op.Position == "start" ? "最前" : "最后") + "）";
        }

        // ── 执行 ──────────────────────────────────────────────

        private static void Execute(OpItem op)
        {
            switch (op.Op)
            {
                case "set_values": WriteValues(op); break;
                case "set_formulas": WriteFormulas(op); break;
                case "set_cell": WriteCell(op); break;
                case "fill_range":
                case "copy_range":
                case "move_range":
                case "convert_to_values":
                    ExecuteBlock(op);
                    break;
                case "clear": ClearRange(op); break;
                case "set_number_format": SetNumberFormat(op); break;
                case "format_range": FormatRange(op); break;
                case "merge": ResolveRange(op, out _).Merge(op.Across == true); break;
                case "unmerge": ResolveRange(op, out _).Unmerge(); break;
                case "insert_rows":
                case "delete_rows":
                case "insert_cols":
                case "delete_cols":
                    RowCol(op);
                    break;
                case "create_sheet": CreateSheet(op); break;
                case "rename_sheet": ExcelTools.SheetOf(op.Sheet).Name = op.Name; break;
                case "set_col_width": SetColWidth(op); break;
                case "freeze_panes": Freeze(op); break;
                case "sort": SortRange(op); break;
                case "copy_sheet": CopySheet(op); break;
                case "remove_duplicates": RemoveDuplicates(op); break;
                case "find_replace": FindReplace(op); break;
                case "create_table": CreateTable(op); break;
                case "create_chart": CreateChart(op); break;
                case "filter": FilterRange(op); break;
                case "conditional_format": ApplyConditional(op); break;
                case "create_pivot": CreatePivot(op); break;

                case "set_row_height":
                case "set_rows_hidden":
                case "set_cols_hidden":
                case "delete_sheet":
                case "move_sheet":
                case "set_sheet_hidden":
                case "protect_sheet":
                case "clear_filter":
                case "set_filter_criteria":
                case "clear_conditional_formats":
                case "add_table_row":
                case "delete_table_row":
                case "delete_table":
                case "set_data_validation":
                case "set_note":
                case "set_hyperlink":
                case "add_defined_name":
                case "delete_defined_name":
                case "set_page_setup":
                case "edit_chart":
                case "delete_visual":
                case "add_sparkline":
                case "add_shape":
                case "refresh_pivot":
                    ExecuteMisc(op);
                    break;
            }
        }

        private static void WriteValues(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var rows = op.Values!.Count;
            var cols = op.Values[0].Count;

            // 传 0 基数组：Excel 从区域左上角按形状铺开
            var grid = new object[rows, cols];
            var hasFormula = false;

            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    var value = op.Values[r][c] is JsonValue node && node.TryGetValue<string>(out var text)
                        ? text
                        : ToClr(op.Values[r][c]);

                    // 与用户手输一致：以 = 开头就是公式
                    if (value is string s && s.StartsWith("=", StringComparison.Ordinal)) hasFormula = true;
                    grid[r, c] = value;
                }
            }

            /* 关键：**批量**赋 Value2 时 Excel 不会把 "=A10*2" 解析成公式，
             * 会老老实实存成一串文本（Value2 读回来还是 "=A10*2"，看起来像公式，
             * 实际算不出值）。单个格子赋值才会解析。所以这里显式走 Formula。 */
            if (hasFormula) range.Formula = grid;
            else range.Value2 = grid;
        }

        private static void WriteFormulas(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var rows = op.Formulas!.Count;
            var cols = op.Formulas[0].Count;

            // 必须是 object[,]：string[,] 走 dynamic 到 COM 时不会被当成 SAFEARRAY 展开，
            // 结果整块区域只收到一个"数组对象"，公式根本没写进去。
            var grid = new object[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++) grid[r, c] = op.Formulas[r][c];
            }

            range.Formula = grid;
        }

        private static void ClearRange(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);

            // 用 DisplayAlerts 包住：清格式/整块清除时 Excel 可能弹确认框
            dynamic app = ExcelDnaUtil.Application;
            var previous = true;

            try
            {
                previous = Convert.ToBoolean(app.DisplayAlerts, CultureInfo.InvariantCulture);
                app.DisplayAlerts = false;

                switch (op.What ?? "contents")
                {
                    case "formats": range.ClearFormats(); break;
                    case "all": range.Clear(); break;
                    default: range.ClearContents(); break;
                }
            }
            finally
            {
                app.DisplayAlerts = previous;
            }
        }

        private static void SetNumberFormat(OpItem op)
        {
            ResolveRange(op, out _).NumberFormatLocal = op.Format!.GetValue<string>();
        }

        private static void SetColWidth(OpItem op)
        {
            dynamic sheet = ExcelTools.SheetOf(op.Sheet);

            foreach (var column in op.Columns!)
            {
                // ColumnWidth 的单位是**字符数**（不是磅），与模型/用户的直觉一致
                sheet.Columns[column].ColumnWidth = op.Width!.Value;
            }
        }

        private static void CreateSheet(OpItem op)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic worksheets = app.Worksheets;

            dynamic sheet = op.Position == "start"
                ? worksheets.Add(worksheets.Item(1))
                : worksheets.Add(Type.Missing, worksheets.Item(worksheets.Count));

            sheet.Name = op.Name;
        }

        private static void RowCol(OpItem op)
        {
            dynamic sheet = ExcelTools.SheetOf(op.Sheet);
            var count = op.Count ?? 1;
            var at = op.At!.Value;
            var isRow = op.Op.EndsWith("rows", StringComparison.Ordinal);

            var range = isRow
                ? sheet.Rows[at.ToString(CultureInfo.InvariantCulture) + ":"
                    + (at + count - 1).ToString(CultureInfo.InvariantCulture)]
                : sheet.Columns[at.ToString(CultureInfo.InvariantCulture) + ":"
                    + (at + count - 1).ToString(CultureInfo.InvariantCulture)];

            if (op.Op.StartsWith("insert", StringComparison.Ordinal))
            {
                // 插行时 Excel 会把公式引用跟着调整，这是我们要的
                dynamic app = ExcelDnaUtil.Application;
                var previous = Convert.ToBoolean(app.DisplayAlerts, CultureInfo.InvariantCulture);

                try
                {
                    app.DisplayAlerts = false;
                    range.Insert();
                }
                finally
                {
                    app.DisplayAlerts = previous;
                }
            }
            else
            {
                range.Delete();
            }
        }

        private static void Freeze(OpItem op)
        {
            dynamic sheet = ExcelTools.SheetOf(op.Sheet);
            dynamic app = ExcelDnaUtil.Application;

            // FreezePanes / SplitRow 都是**窗口**属性，必须先让目标表成为活动表
            sheet.Activate();
            dynamic window = app.ActiveWindow;

            window.FreezePanes = false;
            window.SplitRow = op.Rows ?? 0;
            window.SplitColumn = op.Cols ?? 0;
            window.FreezePanes = (op.Rows ?? 0) > 0 || (op.Cols ?? 0) > 0;
        }

        private static void SortRange(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var keys = op.Keys;

            // Excel 的 Range.Sort 最多吃三个键，多的忽略（模型很少给超过三个）
            object k1 = Type.Missing, o1 = Type.Missing;
            object k2 = Type.Missing, o2 = Type.Missing;
            object k3 = Type.Missing, o3 = Type.Missing;

            if (keys.Count > 0) { k1 = range.Columns[keys[0].Col]; o1 = keys[0].Ascending ? 1 : 2; }
            if (keys.Count > 1) { k2 = range.Columns[keys[1].Col]; o2 = keys[1].Ascending ? 1 : 2; }
            if (keys.Count > 2) { k3 = range.Columns[keys[2].Col]; o3 = keys[2].Ascending ? 1 : 2; }

            // Header: xlYes=1 / xlNo=2；Orientation: xlTopToBottom=1
            range.Sort(k1, o1, k2, o2, k3, o3, op.HasHeader == true ? 1 : 2, 1, false);
        }

        private static void CopySheet(OpItem op)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic sheets = app.Worksheets;
            dynamic source = ExcelTools.SheetOf(op.Sheet);

            // Copy(Before, After)：两个都传时以 Before 优先
            if (op.Position == "start") source.Copy(Type.Missing, sheets.Item(1));
            else source.Copy(Type.Missing, sheets.Item(sheets.Count));
        }

        private static void RemoveDuplicates(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);

            var columns = new int[op.Columns.Count];
            for (var i = 0; i < op.Columns.Count; i++) columns[i] = op.Columns[i];

            range.RemoveDuplicates(columns, op.HasHeader == true ? 1 : 2);
        }

        private static void FindReplace(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);

            // LookAt: xlWhole=1 / xlPart=2（默认部分匹配，与工具描述一致）
            var lookAt = op.CompleteMatch == true ? 1 : 2;

            range.Replace(
                op.Find, op.Replace ?? string.Empty, lookAt, 1,
                op.MatchCase == true, false, false, false);
        }

        private static void CreateTable(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            dynamic sheet = range.Worksheet;

            // xlSrcRange=1；HasHeader: xlYes=1 / xlNo=2
            dynamic table = sheet.ListObjects.Add(1, range, Type.Missing, op.HasHeader == false ? 2 : 1);

            if (!string.IsNullOrWhiteSpace(op.Style)) table.TableStyle = op.Style;
        }

        private static void CreateChart(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            dynamic sheet = range.Worksheet;

            dynamic chartObject = sheet.ChartObjects().Add(20, 20, 360, 240);
            chartObject.Chart.SetSourceData(range, op.SeriesBy == "rows" ? 2 : 1);
            chartObject.Chart.ChartType = ChartTypeCode(op.ChartType);
        }

        /// <summary>契约只放行这几个类型（写死在 <c>WriteTools.ChartTypes</c>），这里给对应的 XlChartType。</summary>
        private static int ChartTypeCode(string chartType)
        {
            switch (chartType)
            {
                case "ColumnClustered": return 51;
                case "ColumnStacked": return 52;
                case "BarClustered": return 57;
                case "BarStacked": return 58;
                case "Line": return 4;
                case "LineMarkers": return 65;
                case "Pie": return 5;
                case "Doughnut": return -4120;
                case "Area": return 1;
                case "Scatter": return -4169;
                case "Radar": return -4151;
                default: return 51;
            }
        }

        private static void FilterRange(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var spec = op.Filter!;

            var column = spec["column"]!.GetValue<int>();
            var criterion1 = spec["criterion1"]!.GetValue<string>();
            var criterion2 = spec["criterion2"]?.GetValue<string>();
            var isOr = string.Equals(spec["operator"]?.GetValue<string>(), "or", StringComparison.OrdinalIgnoreCase);

            // AutoFilter(Field, Criteria1, Operator, Criteria2)：Operator 只在有两个条件时才有意义
            if (criterion2 is null)
            {
                range.AutoFilter(column, criterion1, Type.Missing, Type.Missing);
            }
            else
            {
                range.AutoFilter(column, criterion1, isOr ? 2 : 1, criterion2);
            }
        }

        private static void ApplyConditional(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var rule = op.Rule!;
            var type = rule["type"]?.GetValue<string>() ?? "cell_value";

            dynamic condition;

            if (type == "contains_text")
            {
                var operate = rule["operate"]?.GetValue<string>() ?? "contains";
                var text = rule["text"]?.GetValue<string>() ?? string.Empty;

                // xlTextString = 2；Operator 用 xlContains/xlDoesNotContain/...
                condition = range.FormatConditions.Add(2, TextOperateCode(operate), text, Type.Missing);
                condition.Text = text;
            }
            else
            {
                var operate = rule["operate"]?.GetValue<string>() ?? "greater_than";
                var formula1 = rule["formula"]?.GetValue<string>() ?? "0";
                var formula2 = rule["formula2"]?.GetValue<string>();

                // xlCellValue = 1
                condition = formula2 is null
                    ? range.FormatConditions.Add(1, CellOperateCode(operate), formula1, Type.Missing)
                    : range.FormatConditions.Add(1, CellOperateCode(operate), formula1, formula2);
            }

            var fill = rule["fill"]?.GetValue<string>();
            if (!string.IsNullOrWhiteSpace(fill)) condition.Interior.Color = ToBgr(fill);

            var fontColor = rule["font_color"]?.GetValue<string>();
            if (!string.IsNullOrWhiteSpace(fontColor)) condition.Font.Color = ToBgr(fontColor);
        }

        private static void CreatePivot(OpItem op)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic source = ResolveAddress(op.Source);
            dynamic target = ResolveRange(op, out _);

            // xlDatabase = 1。**只传两个参数**：多传一个 Missing 的 Version 会报
            // "值不在预期的范围内"，而错误信息完全指不到是这个参数。
            dynamic cache = app.ActiveWorkbook.PivotCaches().Create(1, source);
            dynamic table = cache.CreatePivotTable(target, op.Name);

            foreach (var field in op.PivotRows) table.PivotFields(field).Orientation = 1;   // xlRowField
            if (op.PivotColumns != null)
            {
                foreach (var field in op.PivotColumns) table.PivotFields(field).Orientation = 2;   // xlColumnField
            }

            if (op.Filters != null)
            {
                foreach (var field in op.Filters) table.PivotFields(field).Orientation = 3;   // xlPageField
            }

            foreach (var value in op.ValueFields)
            {
                dynamic pivotField = table.PivotFields(value.Field);

                // **不要**先设 Orientation = 4：AddDataField 自己会设。
                // 先设会让字段"已是数据字段但没有汇总方式"，再 Add 就报
                // "值不在预期的范围内"——而错误信息完全指不到这里。
                try
                {
                    // Caption 传 Missing 让 Excel 自己起名（"求和项:工程量"）。
                    // 显式传与源列同名的 Caption 会撞名，报 0x800A03EC。
                    table.AddDataField(pivotField, Type.Missing, SummarizeCode(value.EffectiveSummarize));
                }
                catch (Exception ex)
                {
                    // COM 只会说"值不在预期的范围内"——真正的原因通常是这列不是数字，
                    // 求和求不了。不翻译一下，人和模型都看不出该改什么。
                    throw new InvalidOperationException(
                        "给「" + value.Field + "」建值字段失败（这一列可能不是数字，无法求和）：" + ex.Message);
                }
            }
        }

        /// <summary>契约校验认的是 **snake_case**（greater_than 这类），这里必须跟着它走。</summary>
        private static int CellOperateCode(string operate)
        {
            switch (operate)
            {
                case "between": return 1;
                case "not_between": return 2;
                case "equal_to": return 3;
                case "not_equal_to": return 4;
                case "greater_than": return 5;
                case "less_than": return 6;
                case "greater_than_or_equal": return 7;
                case "less_than_or_equal": return 8;
                default: return 5;
            }
        }

        private static int TextOperateCode(string operate)
        {
            switch (operate)
            {
                case "does_not_contain": return 1;
                case "begins_with": return 2;
                case "ends_with": return 3;
                default: return 0;   // xlContains
            }
        }

        private static int SummarizeCode(string summarize)
        {
            switch (summarize)
            {
                case "avg": return -4106;
                case "count": return -4112;
                case "max": return -4136;
                case "min": return -4139;
                default: return -4157;   // xlSum
            }
        }

        /// <summary>解析 "表名!A1:D200" 这种带表名的地址（create_pivot 的 source）。</summary>
        private static dynamic ResolveAddress(string address)
        {
            var bare = address ?? string.Empty;
            var sheetName = string.Empty;

            var bang = bare.LastIndexOf('!');
            if (bang >= 0)
            {
                sheetName = bare.Substring(0, bang).Trim('\'');
                bare = bare.Substring(bang + 1);
            }

            dynamic sheet = ExcelTools.SheetOf(sheetName.Length == 0 ? null : sheetName);
            return sheet.Range[bare.Trim()];
        }

        private static void FormatRange(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var format = (JsonObject)op.Format!;

            if (Bool(format, "bold") is bool bold) range.Font.Bold = bold;
            if (Bool(format, "italic") is bool italic) range.Font.Italic = italic;

            if (Number(format, "fontSize") is double size) range.Font.Size = size;
            if (Text(format, "fontColor") is string fontColor) range.Font.Color = ToBgr(fontColor);
            if (Text(format, "fill") is string fill) range.Interior.Color = ToBgr(fill);

            if (Text(format, "hAlign") is string hAlign) range.HorizontalAlignment = XlAlign(hAlign, true);
            if (Text(format, "vAlign") is string vAlign) range.VerticalAlignment = XlAlign(vAlign, false);
            if (Bool(format, "wrapText") is bool wrap) range.WrapText = wrap;

            ApplyBorder(range, format["border"]);
        }

        private static void ApplyBorder(dynamic range, JsonNode border)
        {
            if (border is null) return;

            // 直接给字符串 "all" 是最常用写法
            if (border is JsonValue simple && simple.TryGetValue<string>(out var edgesOnly))
            {
                PaintBorder(range, edgesOnly, null, null);
                return;
            }

            if (border is not JsonObject spec) return;

            PaintBorder(range, Text(spec, "edges") ?? "all", Text(spec, "style"), Text(spec, "color"));
        }

        private static void PaintBorder(dynamic range, string edges, string style, string color)
        {
            var lineStyle = XlLineStyle(style);
            var bgr = color == null ? (int?)null : ToBgr(color);

            // Borders 索引：7=左 8=右 9=上 10=下 11=内部横 12=内部竖
            int[] indexes;
            switch (edges)
            {
                case "outside": indexes = new[] { 7, 8, 9, 10 }; break;
                case "inside": indexes = new[] { 11, 12 }; break;
                default: indexes = new[] { 7, 8, 9, 10, 11, 12 }; break;
            }

            foreach (var index in indexes)
            {
                dynamic edge = range.Borders[index];
                edge.LineStyle = lineStyle;
                if (bgr != null) edge.Color = bgr.Value;
            }
        }

        // ── 解析与快照 ────────────────────────────────────────

        /// <summary>
        /// 解析 address（可带 <c>表名!</c> 前缀）。地址为空时落到已用区域——
        /// 与 read_range 的口径一致，模型不用记两套规则。
        /// </summary>
        internal static dynamic ResolveRange(OpItem op, out string sheetName)
        {
            var bare = op.Address ?? string.Empty;
            sheetName = op.Sheet ?? string.Empty;

            var bang = bare.LastIndexOf('!');
            if (bang >= 0)
            {
                if (sheetName.Length == 0) sheetName = bare.Substring(0, bang).Trim('\'');
                bare = bare.Substring(bang + 1);
            }

            dynamic sheet = ExcelTools.SheetOf(sheetName.Length == 0 ? null : sheetName);
            sheetName = ExcelTools.Str(sheet.Name);

            return bare.Trim().Length == 0 ? sheet.UsedRange : sheet.Range[bare.Trim()];
        }

        private static bool HasContent(dynamic range)
        {
            try
            {
                dynamic values = range.Value2;
                if (values == null) return false;

                if (values is object[,] matrix)
                {
                    var rows = matrix.GetLength(0);
                    var cols = matrix.GetLength(1);
                    var lower0 = matrix.GetLowerBound(0);
                    var lower1 = matrix.GetLowerBound(1);

                    for (var r = 0; r < rows; r++)
                    {
                        for (var c = 0; c < cols; c++)
                        {
                            if (!IsBlank(matrix[lower0 + r, lower1 + c])) return true;
                        }
                    }

                    return false;
                }

                return !IsBlank(values);
            }
            catch (Exception)
            {
                // 读不出来就当作"有内容"，宁可多要一次确认
                return true;
            }
        }

        private static bool IsBlank(object value)
        {
            if (value == null || value is DBNull) return true;
            var text = value as string;
            return text != null && text.Trim().Length == 0;
        }

        private static JsonObject Snapshot(string opName, dynamic range, int cells)
        {
            var record = new JsonObject
            {
                ["op"] = opName,
                ["address"] = ExcelTools.Str(range.Address),
            };

            /* 大区域**先判后读**：原来是把 Value2 和 Formula 两个完整矩阵都读出来、
             * 拼成 JsonNode，最后才判超限丢掉——20 万格的 fill_range 等于白读 40 万格，
             * 还要建 40 万个 JsonNode。这类"读了就扔"是纯粹的浪费，而且正好落在
             * range 级大块 op 上（它们最容易吃饱这 20 万格额度）。
             * 截断的代价是这一批撤不回来，plan 里已有 truncated 提示。 */
            if (cells > MaxSnapshotCells)
            {
                record["truncated"] = true;
                record["before"] = new JsonObject
                {
                    ["values"] = new JsonArray(),
                    ["formulas"] = new JsonArray(),
                };

                return record;
            }

            var rows = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
            var cols = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

            record["before"] = new JsonObject
            {
                ["values"] = Grid(range.Value2, rows, cols),
                ["formulas"] = Grid(range.Formula, rows, cols),
            };

            return record;
        }

        private static JsonArray Grid(object value, int rows, int cols)
        {
            var matrix = ExcelTools.AsMatrix(value, rows, cols);
            var grid = new JsonArray();

            for (var r = 1; r <= rows; r++)
            {
                var row = new JsonArray();
                for (var c = 1; c <= cols; c++)
                {
                    var cell = ExcelTools.CellAt(matrix, r, c);
                    row.Add(cell is string s
                        ? JsonValue.Create(s)
                        : ExcelTools.ToNode(cell));
                }

                grid.Add(row);
            }

            return grid;
        }

        private static string WriteJournal(string tool, JsonArray records)
        {
            try
            {
                var journal = new Journal(AppPaths.DataDir);
                var taskId = "pane-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture);
                var written = journal.Append(taskId, tool, new JsonObject { ["undo_records"] = records });
                return taskId + ":" + written;
            }
            catch (Exception ex)
            {
                // journal 写失败不能把已经改好的表回滚，但必须留痕
                Diag.Error("journal", ex);
                return "failed:" + ex.Message;
            }
        }

        // ── 值转换 ────────────────────────────────────────────

        private static object ToClr(JsonNode node)
        {
            if (node is null) return null;

            if (node is JsonValue value)
            {
                if (value.TryGetValue<string>(out var text)) return text;
                if (value.TryGetValue<bool>(out var flag)) return flag;
                if (value.TryGetValue<double>(out var number)) return number;
                if (value.TryGetValue<long>(out var integer)) return integer;
            }

            return node.ToJsonString();
        }

        private static bool? Bool(JsonObject source, string name) =>
            source[name] is JsonValue value && value.TryGetValue<bool>(out var parsed) ? parsed : (bool?)null;

        private static double? Number(JsonObject source, string name) =>
            source[name] is JsonValue value && value.TryGetValue<double>(out var parsed) ? parsed : (double?)null;

        private static string Text(JsonObject source, string name) =>
            source[name] is JsonValue value && value.TryGetValue<string>(out var parsed) ? parsed : null;

        private static string DescribeFormat(JsonNode format) =>
            format is JsonObject obj ? string.Join(",", Keys(obj)) : "格式";

        private static IEnumerable<string> Keys(JsonObject obj)
        {
            foreach (var pair in obj) yield return pair.Key;
        }

        /// <summary>#RRGGBB → Excel 的 BGR 整数（低字节是 R）。</summary>
        private static int ToBgr(string hex)
        {
            var text = hex.TrimStart('#');
            if (text.Length != 6) throw new FormatException("颜色要写成 #RRGGBB：" + hex);

            var red = Convert.ToInt32(text.Substring(0, 2), 16);
            var green = Convert.ToInt32(text.Substring(2, 2), 16);
            var blue = Convert.ToInt32(text.Substring(4, 2), 16);

            return red | (green << 8) | (blue << 16);
        }

        private static int XlAlign(string value, bool horizontal)
        {
            switch (value.ToLowerInvariant())
            {
                case "left": return -4131;
                case "center": return -4108;
                case "right": return -4152;
                case "justify": return -4130;
                case "top": return -4160;
                case "bottom": return -4107;
                default:
                    return horizontal ? -4108 : -4107;
            }
        }

        private static int XlLineStyle(string style)
        {
            switch ((style ?? "thin").ToLowerInvariant())
            {
                case "none": return -4142;
                case "medium": return -4138;
                case "thick": return 4;
                case "dashed": return -4115;
                case "dotted": return -4118;
                case "double": return -4119;
                default: return 1;
            }
        }

        private static int CountRecords(List<OpPlan> plans)
        {
            var total = 0;
            foreach (var plan in plans)
            {
                if (plan.Ok && plan.Record != null) total++;
            }

            return total;
        }

        /// <summary>
        /// 这批里有没有"拍了快照但内容被截断"的 op（超过 <see cref="MaxSnapshotCells"/>）。
        /// 有就说明 undo 只能恢复个空壳——如实告诉界面，别让撤销按钮看起来能用。
        /// </summary>
        private static bool UndoTruncated(List<OpPlan> plans)
        {
            foreach (var plan in plans)
            {
                if (plan.Ok && plan.Record?["truncated"]?.GetValue<bool>() == true) return true;
            }

            return false;
        }

        private static string JoinNumbers(JsonArray values)
        {
            var parts = new List<string>();
            foreach (var node in values) parts.Add(ExcelTools.Str(node?.ToString()));
            return string.Join("、", parts);
        }
    }
}
