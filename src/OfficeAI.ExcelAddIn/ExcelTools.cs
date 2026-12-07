using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json.Nodes;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// P2 的第一批 COM 读工具：<c>read_selection</c> / <c>read_range</c> / <c>list_sheets</c>。
    ///
    /// 三个刻意的约束：
    /// 1. **只在 Excel 主线程执行**。Excel 的 COM 对象是 STA，从线程池摸它必炸（D7）。
    ///    调用方（<see cref="PaneControl"/>）负责 marshal，这里不做线程判断。
    /// 2. **TSV 只用 Core 的 <c>Tsv.FromJson</c> 生成**。转义规则只有一份，
    ///    不在这儿另写一遍——两份实现迟早对不上，而模型是靠 TSV 读表的。
    /// 3. **参数校验走 ToolRegistry**。schema、拒收未知字段、范围校验和 Core 是同一条路，
    ///    否则模型在两种宿主里会收到两种错误语义。
    /// </summary>
    internal static partial class ExcelTools
    {
        private static ToolRegistry _registry;

        /// <summary>工具表只建一次：反射生成 schema 不便宜，而且每次重建没意义。</summary>
        public static ToolRegistry Registry => _registry ?? (_registry = ToolRegistry.CreateDefault());

        /// <summary>
        /// 当前宿主实现覆盖的工具名（诊断端点 / 探针 / 错误提示共用这一份）。
        /// **只从注册表生成**：手写清单曾漏掉后加的 <c>undo</c>，诊断端点因此一直报 23 而实际 24。
        /// </summary>
        public static readonly string[] Implemented =
            Registry.ForHost(ToolHosts.Excel).Select(d => d.Name).ToArray();

        /// <summary>
        /// 附件库。落盘在 users/attachments，read_attachment 从这里分页读。
        /// 前端用 FileReader 读出文本后走 WebMessage 交过来——进程内没有上传通道。
        /// </summary>
        internal static readonly Attachments Files = new Attachments(AppPaths.DataDir);

        private static readonly string[] ErrorTexts = { "#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!" };

        private static readonly string[] Placeholders = { "待定", "待补", "待确认", "TBD", "TODO", "???", "??", "xxx", "XXX" };

        /// <summary>合并区最多细查这么多处：整表都合并的表极少，但逐格扫会慢到用户以为卡死。</summary>
        private const int MaxMergedAreas = 200;

        // 与 addin/excel-tools.js 的口径逐字对齐：模型在两个宿主里看到的数据形状必须一样，
        // 否则同一个提示词在新旧架构下会得到不同行为。
        private const int MetaMaxCols = 60;
        private const int MetaMaxCells = 800;
        private const int LayoutMaxRowsChecked = 500;
        private const int LayoutMaxOddRows = 50;
        private const double LayoutShortRow = 14;
        private const double LayoutTallRow = 30;

        /// <summary>xlSheetVisible / xlSheetHidden 之类的 COM 常量，只用到这两个。</summary>
        private const int XlSheetVisible = -1;

        public static ToolEnvelope Execute(ToolCall call)
        {
            JsonNode args;
            try
            {
                args = string.IsNullOrWhiteSpace(call.ArgumentsJson)
                    ? null
                    : JsonNode.Parse(call.ArgumentsJson);
            }
            catch (Exception ex)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "参数不是合法 JSON：" + ex.Message,
                    "重新生成一次参数；字符串要带引号");
            }

            // 未知字段、类型、范围一次性拦在开流前——和 Bridge 同一条校验路径
            var invalid = Registry.TryBind(call.Name, args, out var bound);
            if (invalid != null) return invalid;

            try
            {
                switch (call.Name)
                {
                    case "read_selection":
                        return ReadSelection((ReadSelectionArgs)bound!);

                    case "read_range":
                        return ReadRange((ReadRangeArgs)bound!);

                    case "read_used_range":
                        return ReadUsedRange((ReadUsedRangeArgs)bound!);

                    case "get_cell_meta":
                        return GetCellMeta((GetCellMetaArgs)bound!);

                    case "get_layout":
                        return GetLayout((GetLayoutArgs)bound!);

                    case "check_workbook":
                        return CheckWorkbook((CheckWorkbookArgs)bound!);

                    case "apply_ops":
                        return ExcelOps.Apply((ApplyOpsArgs)bound!);

                    case "undo":
                        return ExcelOps.Undo((UndoArgs)bound!);

                    case "list_sheets":
                        return ListSheets((ListSheetsArgs)bound!);

                    case "read_attachment":
                        return ReadAttachment((ReadAttachmentArgs)bound!);

                    case "select_range":
                        return SelectRange((SelectRangeArgs)bound!);

                    case "get_workbook_context":
                        return GetWorkbookContext((GetWorkbookContextArgs)bound!);

                    case "find_cells":
                        return FindCells((FindCellsArgs)bound!);

                    case "read_sheet_features":
                        return ReadSheetFeatures((ReadSheetFeaturesArgs)bound!);

                    case "aggregate_range":
                        return AggregateRange((AggregateRangeArgs)bound!);

                    case "read_formats":
                        return ReadFormats((ReadFormatsArgs)bound!);

                    case "trace_precedents":
                        return TraceFormula((TracePrecedentsArgs)bound!, true);

                    case "trace_dependents":
                        return TraceFormula((TraceDependentsArgs)bound!, false);

                    case "load_guide":
                        return LoadGuide((LoadGuideArgs)bound!);

                    case "write_range":
                        return WriteRange((WriteRangeArgs)bound!);

                    case "set_formula":
                        return SetFormula((SetFormulaArgs)bound!);

                    case "clear_range":
                        return ClearRange((ClearRangeArgs)bound!);

                    case "export_pdf":
                        return ExportPdf((ExportPdfArgs)bound!);

                    case "export_sheet":
                        return ExportSheet((ExportSheetArgs)bound!);

                    case "read_links":
                        return ReadLinks((ReadLinksArgs)bound!);

                    case "update_links":
                        return UpdateLinks((UpdateLinksArgs)bound!);

                    case "break_links":
                        return BreakLinks((BreakLinksArgs)bound!);

                    default:
                        return Registry.UnknownTool(ToolHosts.Excel, call.Name);
                }
            }
            catch (Exception ex)
            {
                Diag.Error("tool_" + call.Name, ex);
                return ToolEnvelope.Failure(
                    ErrorCodes.Internal,
                    call.Name + " 执行失败：" + ex.Message,
                    "先确认有没有打开的工作簿、选区是不是单元格区域");
            }
        }

        private static ToolEnvelope ReadSelection(ReadSelectionArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;

            /* 任务开始时冻结过一次选区就按冻结的走。
             *
             * 为什么：模型跑的时候用户会顺手点别处（很正常），如果 read_selection 实时读，
             * 模型拿到的"这块"和用户说"这块"时的目标就不是同一块了——它会照着新选区改，
             * 改错地方还没人察觉。选区是"发送那一刻冻结、整轮不变"。
             *
             * 但**要告诉模型用户现在选在哪**：它可能需要据此提醒用户"你换了选区，
             * 我按发送时那块做的"。 */
            if (FrozenAddress is not null)
            {
                var nowAddress = CurrentSelectionAddress(app);

                var frozenSheet = SheetOf(FrozenSheet);
                if (frozenSheet is not null)
                {
                    dynamic frozen = frozenSheet.Range[FrozenAddress];

                    var drift = nowAddress is not null && !string.Equals(nowAddress, FrozenAddress, StringComparison.OrdinalIgnoreCase)
                        ? "（用户在任务中途改选了 " + nowAddress + "；这次仍按发送时选的 " + FrozenAddress + " 处理）"
                        : null;

                    return GridEnvelope("read_selection", FrozenAddress, ReadGrid(frozen), args.EffectiveMaxRows, 0, drift);
                }
            }

            dynamic selection = app.Selection;
            if (selection == null)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidRange, "当前没有选区", "先在工作表里选中一块区域");
            }

            dynamic sheet = selection.Worksheet;

            // 参数是 dynamic 时 out var / 弃元都推不出类型（CS8197 / CS8183），全部显式声明
            string note;
            List<string> ignoredNames;
            dynamic clamped = ClampToDataExtent(selection, sheet, out note, out ignoredNames);

            var address = Str(clamped.Address).Replace("$", string.Empty);
            return GridEnvelope("read_selection", address, ReadGrid(clamped), args.EffectiveMaxRows, 0, note);
        }

        /// <summary>任务开始时冻结的选区（A1 记法，无 $）。null = 没冻结过。</summary>
        internal static string FrozenAddress { get; private set; }

        internal static string FrozenSheet { get; private set; }

        /// <summary>发请求前调一次：把"用户说的这块"钉住，整轮不变。</summary>
        internal static void FreezeSelection()
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic selection = app.Selection;

                if (selection is null)
                {
                    FrozenSheet = null;
                    FrozenAddress = null;
                    return;
                }

                FrozenSheet = Str(selection.Worksheet.Name);
                FrozenAddress = Str(selection.Address).Replace("$", string.Empty);
            }
            catch (Exception ex)
            {
                Diag.Error("freeze_selection", ex);
                FrozenSheet = null;
                FrozenAddress = null;
            }
        }

        /// <summary>任务结束清掉：下一轮重新冻结，否则用户换了表还在读旧地址。</summary>
        internal static void ClearFrozenSelection()
        {
            FrozenSheet = null;
            FrozenAddress = null;
        }

        /// <summary>
        /// 页面选区 chip 的数据（ADR-051）。**只给事实**，中文文案在页面 T 表里写死。
        ///
        /// 两个「不骗人」的约束：
        /// 1. 单格不显示 chip（只在刻意的多格选区上挂它），所以这里给 has=false；
        /// 2. 点列头拿到的 A:A 有一百万行，必须走 <see cref="ClampToDataExtent"/>
        ///    收到数据区，并把表头名一起给页面——chip 上写「金额」比写「A1:A1048576」有用。
        ///
        /// 全程只读 COM，不改选区、不激活任何单元格。
        /// </summary>
        public static JsonObject DescribeSelection()
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                var picked = SafeSelection(app);
                if (picked is null) return EmptySelection();

                dynamic selection = app.Selection;
                dynamic sheet = selection.Worksheet;
                string ignoredNote;
                List<string> columnNames;
                dynamic clamped = ClampToDataExtent(selection, sheet, out ignoredNote, out columnNames);

                var address = Str(clamped.Address).Replace("$", string.Empty);
                var rows = Convert.ToInt32(clamped.Rows.Count, CultureInfo.InvariantCulture);
                var cols = Convert.ToInt32(clamped.Columns.Count, CultureInfo.InvariantCulture);
                var names = new JsonArray();
                foreach (var name in columnNames) names.Add(name);

                return new JsonObject
                {
                    ["host"] = ToolHosts.Excel,
                    ["has"] = rows * cols > 1,
                    ["a1"] = address,
                    ["rows"] = rows,
                    ["cols"] = cols,
                    ["clamped"] = !string.Equals(address, picked.Address, StringComparison.OrdinalIgnoreCase),
                    ["column_names"] = names,
                    ["sheet"] = Str(sheet.Name),
                };
            }
            catch (Exception ex)
            {
                Diag.Error("describe_selection", ex);
                return EmptySelection();
            }
        }

        private static JsonObject EmptySelection() => new()
        {
            ["host"] = ToolHosts.Excel,
            ["has"] = false,
            ["a1"] = string.Empty,
            ["rows"] = 0,
            ["cols"] = 0,
            ["clamped"] = false,
            ["column_names"] = new JsonArray(),
            ["sheet"] = string.Empty,
        };

        private static string CurrentSelectionAddress(dynamic app)
        {
            try
            {
                dynamic selection = app.Selection;
                if (selection is null) return null;

                var address = Str(selection.Address);
                return address.Length == 0 ? null : address.Replace("$", string.Empty);
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>
        /// 把"整列 / 整行"的选区收到数据区，并把整列的列名说出来。
        ///
        /// 为什么必须裁：点一下列头，Excel 给的是 <c>A1:A1048576</c>——一百万行。
        /// 直接把这句话交给模型，它要么读一大片（爆上下文），要么照着这个地址去写
        /// （写到一百万行外）。<c>clampBoundsToExtent</c> 就是干这个的。
        ///
        /// **只裁触到表边的那一维，且起点在数据内**：手工拖出来的块哪怕很空也保持原样，
        /// 否则"从 A1 往上拖一点"会被缩成 A1。两个轴各判各的。
        /// </summary>
        private static dynamic ClampToDataExtent(
            dynamic selection, dynamic sheet, out string note, out List<string> columnNames)
        {
            note = null;
            columnNames = new List<string>();

            try
            {
                dynamic used = sheet.UsedRange;

                var dataFirstRow = Convert.ToInt32(used.Row, CultureInfo.InvariantCulture);
                var dataLastRow = dataFirstRow + Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture) - 1;
                var dataLastCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture)
                    + Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture) - 1;

                var sheetRows = Convert.ToInt32(sheet.Rows.Count, CultureInfo.InvariantCulture);
                var sheetCols = Convert.ToInt32(sheet.Columns.Count, CultureInfo.InvariantCulture);

                var r1 = Convert.ToInt32(selection.Row, CultureInfo.InvariantCulture);
                var c1 = Convert.ToInt32(selection.Column, CultureInfo.InvariantCulture);
                var r2 = r1 + Convert.ToInt32(selection.Rows.Count, CultureInfo.InvariantCulture) - 1;
                var c2 = c1 + Convert.ToInt32(selection.Columns.Count, CultureInfo.InvariantCulture) - 1;

                var reachBottom = r2 >= sheetRows - 1 && r1 <= dataLastRow;
                var reachRight = c2 >= sheetCols - 1 && c1 <= dataLastCol;

                if (!reachBottom && !reachRight) return selection;

                var newR2 = reachBottom ? Math.Min(r2, dataLastRow) : r2;
                var newC2 = reachRight ? Math.Min(c2, dataLastCol) : c2;

                dynamic clamped = sheet.Range[sheet.Cells[r1, c1], sheet.Cells[newR2, newC2]];

                var what = reachBottom && reachRight ? "整表" : reachBottom ? "整列" : "整行";
                note = "（原本选的是" + what + "，已按数据区收到 " + Str(clamped.Address).Replace("$", string.Empty) + "）";

                // 整列时给列名：用户说"这一列"指的是哪一列，模型不用回去推
                if (reachBottom && !reachRight && r1 <= dataFirstRow)
                {
                    // 同一份表头名：note 给模型读，columnNames 给页面 chip 用（ADR-051）。
                    // 不解析 note 的字符串——那等于把一份事实拆成两份再拼回去。
                    columnNames = HeaderNames(sheet, c1, c2);
                    if (columnNames.Count > 0)
                        note = note.Substring(0, note.Length - 1) + "，这一列是「" + string.Join("」「", columnNames) + "」）";
                }

                return clamped;
            }
            catch (Exception ex)
            {
                Diag.Error("clamp_selection", ex);
                return selection;
            }
        }

        /// <summary>表头行里从 <paramref name="fromCol"/> 到 <paramref name="toCol"/> 的列名（跳过空的）。</summary>
        private static List<string> HeaderNames(dynamic sheet, int fromCol, int toCol)
        {
            var names = new List<string>();
            if (toCol < fromCol || toCol - fromCol > 3) return names;

            try
            {
                dynamic range = sheet.Range[sheet.Cells[1, fromCol], sheet.Cells[1, toCol]];
                var matrix = range.Value2 as object[,];

                /* 单列（点一个列头）时 COM 给的 Value2 是**标量**，不是 1×1 的 object[,]。
                 * 以前这里直接 return，于是「整列选区」的列名一直是空的：
                 * read_selection 的说明里少一句，chip 上更拿不到表头名（ADR-051 真机撞出）。 */
                if (matrix is null)
                {
                    var single = ScalarOf(range.Value2).Trim();
                    if (single.Length > 0 && toCol == fromCol)
                        names.Add(single.Length > 24 ? single.Substring(0, 24) + "…" : single);
                    return names;
                }

                for (var c = 0; c <= toCol - fromCol; c++)
                {
                    var text = ScalarOf(matrix[matrix.GetLowerBound(0), matrix.GetLowerBound(1) + c]).Trim();
                    if (text.Length > 0) names.Add(text.Length > 24 ? text.Substring(0, 24) + "…" : text);
                }
            }
            catch (Exception ex)
            {
                Diag.Error("header_names", ex);
            }

            return names;
        }

        private static ToolEnvelope ReadRange(ReadRangeArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;

            dynamic sheet = string.IsNullOrWhiteSpace(args.Sheet)
                ? app.ActiveSheet
                : app.Worksheets.Item(args.Sheet);

            if (sheet == null)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.SheetNotFound, "找不到工作表：" + args.Sheet, "先调 list_sheets 看有哪些表");
            }

            dynamic range = string.IsNullOrWhiteSpace(args.Address)
                ? sheet.UsedRange
                : sheet.Range[args.Address];

            var address = Str(range.Address);
            return GridEnvelope("read_range", address, ReadGrid(range), args.EffectiveMaxRows, args.EffectiveOffset);
        }

        private static ToolEnvelope ListSheets(ListSheetsArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic sheets = app.Worksheets;

            var names = new JsonArray();
            var count = Convert.ToInt32(sheets.Count, CultureInfo.InvariantCulture);

            for (var i = 1; i <= count; i++)
            {
                dynamic sheet = sheets.Item(i);
                // xlSheetVisible = -1；隐藏（0）与深度隐藏（2）都按 include_hidden 过滤
                var visible = Convert.ToInt32(sheet.Visible, CultureInfo.InvariantCulture) == -1;
                if (!visible && !args.EffectiveIncludeHidden) continue;

                names.Add(JsonValue.Create(Str(sheet.Name)));
            }

            var detail = new JsonObject
            {
                ["sheets"] = names,
                ["count"] = names.Count,
                ["active"] = ActiveSheetName(app),
            };

            return ToolEnvelope.Success("list_sheets", new[] { "共 " + names.Count + " 张工作表" }, detail);
        }

        /// <summary>
        /// 截断 + 转 TSV + 组装 detail。**三处共用一份**，否则三个工具的行列数与 truncated
        /// 语义会各自漂移，模型在分页时就会拿到不一致的 next_offset。
        /// </summary>
        private static ToolEnvelope GridEnvelope(
            string op, string address, JsonArray grid, int maxRows, int offset, string note = null)
        {
            var totalRows = grid.Count;

            // offset 是"跳过前多少行"（0 起），先切窗口再判截断
            var start = Math.Min(Math.Max(offset, 0), totalRows);
            var window = new JsonArray();
            for (var i = start; i < totalRows && window.Count < maxRows; i++)
            {
                window.Add(grid[i]?.DeepClone());
            }

            var truncated = start + window.Count < totalRows;
            var tsv = Tsv.FromJson(window, out var rows, out var cols);

            var detail = new JsonObject
            {
                ["address"] = address,
                ["rows"] = rows,
                ["cols"] = cols,
                ["tsv"] = tsv,
                ["truncated"] = truncated,
            };

            if (truncated) detail["next_offset"] = start + rows;

            if (note != null) detail["note"] = note;

            var plan = address + " ← " + rows + " 行 × " + cols + " 列"
                + (truncated ? "（还有更多，next_offset=" + (start + rows) + "）" : string.Empty)
                + (note ?? string.Empty);

            return ToolEnvelope.Success(op, new[] { plan }, detail);
        }

        /// <summary>
        /// COM 的 <c>Value2</c> 是 <c>object[,]</c>（1-based 的二维数组），
        /// 单个格子则直接给标量。两种都要转成"数组的数组"。
        /// </summary>
        private static JsonArray ToGrid(object value)
        {
            var grid = new JsonArray();

            if (value is object[,] matrix)
            {
                var rows = matrix.GetLength(0);
                var cols = matrix.GetLength(1);

                for (var r = 1; r <= rows; r++)
                {
                    var row = new JsonArray();
                    for (var c = 1; c <= cols; c++)
                    {
                        row.Add(ToNode(matrix[r, c]));
                    }

                    grid.Add(row);
                }

                return grid;
            }

            var single = new JsonArray { ToNode(value) };
            grid.Add(single);
            return grid;
        }

        /// <summary>
        /// 读一块区域的网格，**公式格显示成 `值 [=公式]`**。
        ///
        /// 为什么必须显示：<c>Value2</c> 只给计算结果。模型看到 500 不知道那格是
        /// <c>=A1*1.1</c>，改写时就会把公式当成固定值覆盖掉——"这表怎么不会算了"
        /// 最常见的来源就是这个：单元格存的是公式算出的值（"computed value (formula)"）。
        ///
        /// 代价：只有区域内确实有公式时才多读一次 <c>Formula</c>（先问 <c>HasFormula</c>），
        /// 纯数值表一分钱不花。
        /// </summary>
        private static JsonArray ReadGrid(dynamic range)
        {
            var grid = ToGrid(range.Value2);

            /* HasFormula 是 Variant：**全无公式 = False，全有 = True，混合 = Null**。
             * 用 Convert.ToBoolean 会把 Null 变成异常、进而被当成"没有公式"，
             * 于是 A 列数值 + B 列公式这种最常见的表反而读不出公式。
             * 和 `NumberFormatLocal` 在混合区域的坑是同一类：Null ≠ False。 */
            try
            {
                var probe = range.HasFormula;

                // 只有"明确 false"才跳过；Null / True 都去读 Formula
                if (probe is bool flag && !flag) return grid;
            }
            catch (Exception)
            {
                return grid;
            }

            object formulas;

            try
            {
                formulas = range.Formula;
            }
            catch (Exception)
            {
                return grid;
            }

            if (formulas is not object[,] matrix) return grid;

            var lower0 = matrix.GetLowerBound(0);
            var lower1 = matrix.GetLowerBound(1);

            for (var r = 0; r < grid.Count; r++)
            {
                if (grid[r] is not JsonArray row) continue;

                for (var c = 0; c < row.Count; c++)
                {
                    if (matrix[lower0 + r, lower1 + c] is not string formula) continue;
                    if (!formula.StartsWith("=", StringComparison.Ordinal)) continue;

                    var valueText = row[c] is null ? string.Empty : Str(row[c]);
                    row[c] = JsonValue.Create(valueText.Length == 0 ? formula : valueText + " [" + formula + "]");
                }
            }

            return grid;
        }

        internal static JsonNode ToNode(object value)
        {
            switch (value)
            {
                case null: return null;
                case bool b: return JsonValue.Create(b);
                case double d: return JsonValue.Create(d);
                case float f: return JsonValue.Create((double)f);
                case decimal m: return JsonValue.Create(m);
                case int i: return JsonValue.Create(i);
                case long l: return JsonValue.Create(l);
                case DateTime dt:
                    // 与 Tsv.FormatValue 的日期口径保持一致
                    return JsonValue.Create(dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
                case string s: return JsonValue.Create(s);
                default:
                    return JsonValue.Create(Convert.ToString(value, CultureInfo.InvariantCulture));
            }
        }

        // ── read_used_range ────────────────────────────────────

        /// <summary>
        /// 与 <c>read_range</c> 是**同一条**实现，只是不给地址时落到 UsedRange。
        /// 不另复制一份分页逻辑——复制之后两个工具的口径迟早分叉。
        /// </summary>
        private static ToolEnvelope ReadUsedRange(ReadUsedRangeArgs args)
        {
            dynamic sheet = SheetOf(args.Sheet);
            dynamic used = sheet.UsedRange;

            object raw = used.Value2;
            if (raw == null)
            {
                return ToolEnvelope.Success(
                    "read_used_range",
                    new string[] { Str(sheet.Name) + " 是空表（没有已用区域）" },
                    new JsonObject
                    {
                        ["address"] = null,
                        ["rows"] = 0,
                        ["cols"] = 0,
                        ["tsv"] = string.Empty,
                        ["truncated"] = false,
                    });
            }

            var address = Str(used.Address);
            return GridEnvelope("read_used_range", address, ReadGrid(used), args.EffectiveMaxRows, args.EffectiveOffset);
        }

        // ── get_cell_meta ─────────────────────────────────────

        private static ToolEnvelope GetCellMeta(GetCellMetaArgs args)
        {
            dynamic sheet = SheetOf(args.Sheet);
            dynamic range = sheet.Range[args.Address];

            var rowCount = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
            var colCount = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);
            var topRow = Convert.ToInt32(range.Row, CultureInfo.InvariantCulture);
            var leftCol = Convert.ToInt32(range.Column, CultureInfo.InvariantCulture);
            var address = Str(range.Address);
            if (string.IsNullOrEmpty(address)) address = args.Address;

            var cols = Math.Min(colCount, MetaMaxCols);
            var startRow = Math.Min(Math.Max(args.EffectiveOffset, 0), rowCount);
            var rowsByCellCap = Math.Max(1, MetaMaxCells / Math.Max(cols, 1));
            var takeRows = Math.Max(0, Math.Min(Math.Min(args.EffectiveMaxRows, rowsByCellCap), rowCount - startRow));

            // 四类属性各一次批量读：逐格读要 4 × 800 次跨 COM 调用，慢一个数量级。
            // Excel 的 Range.Text 在 COM 下拿不到值（实测连活动表也全空，只有 Value2/Formula 正常），
            // 所以"显示文本"一律用 Value2 兜底；真错误值另走 ErrorTextOf 映射。
            var values = AsMatrix(range.Value2, rowCount, colCount);
            var formulas = AsMatrix(range.Formula, rowCount, colCount);
            var numberFormats = ReadFormats(range, values, rowCount, colCount);

            var mergeCells = false;
            try
            {
                // 整块合并才返回 true；部分合并时 COM 给 null（Variant 空），不能直接 ToBoolean
                object merged = range.MergeCells;
                mergeCells = merged is bool flag && flag;
            }
            catch (Exception)
            {
                mergeCells = false;
            }

            var wantFormat = args.EffectiveIncludeFormat;
            var cells = new JsonArray();

            for (var r = 0; r < takeRows; r++)
            {
                var sheetRow = topRow + startRow + r;

                for (var c = 0; c < cols; c++)
                {
                    var formulaText = Convert.ToString(
                        CellAt(formulas, startRow + r + 1, c + 1), CultureInfo.InvariantCulture) ?? string.Empty;

                    var entry = new JsonObject
                    {
                        ["address"] = ColumnName(leftCol - 1 + c) + sheetRow.ToString(CultureInfo.InvariantCulture),
                        ["text"] = Str(CellAt(values, startRow + r + 1, c + 1)),
                        ["value"] = ToNode(CellAt(values, startRow + r + 1, c + 1)),
                        ["formula"] = formulaText,
                        ["is_formula"] = formulaText.StartsWith("=", StringComparison.Ordinal),
                        ["number_format_local"] = Convert.ToString(
                            CellAt(numberFormats, startRow + r + 1, c + 1), CultureInfo.InvariantCulture) ?? "General",
                    };

                    if (wantFormat)
                    {
                        dynamic cell = range.Cells[startRow + r + 1, c + 1];
                        var format = CompactFormat(cell);
                        if (format != null) entry["format"] = format;
                    }

                    cells.Add(entry);
                }
            }

            var nextOffset = startRow + takeRows;
            var truncated = nextOffset < rowCount || cols < colCount;

            var detail = new JsonObject
            {
                ["sheet"] = sheet.Name?.ToString(),
                ["address"] = address,
                ["rows"] = takeRows,
                ["cols"] = cols,
                // 只报"整块是否合并成一格"。单格是否在合并区内，交给写操作时宿主拒绝。
                ["merge_cells"] = mergeCells,
                ["cols_truncated"] = cols < colCount,
                ["cells"] = cells,
                ["truncated"] = truncated,
            };

            if (truncated) detail["next_offset"] = nextOffset;

            string plan = address + " ← " + takeRows + " 行 × " + cols + " 列共 " + cells.Count + " 格元数据"
                + (truncated ? "（已截断）" : string.Empty);

            return ToolEnvelope.Success("get_cell_meta", new string[] { plan }, detail);
        }

        // ── get_layout ────────────────────────────────────────

        /// <summary>
        /// 只给原始数据，不替模型下结论："够不够宽"取决于列里放的是什么，
        /// 那件事归 <c>check_workbook</c>；两边各说一遍必然打架。
        /// </summary>
        private static ToolEnvelope GetLayout(GetLayoutArgs args)
        {
            dynamic sheet = SheetOf(args.Sheet);
            var sheetName = Str(sheet.Name);
            dynamic used = sheet.UsedRange;

            object rawUsed = used.Value2;
            var usedRows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
            var usedCols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);

            if (rawUsed == null)
            {
                return ToolEnvelope.Success(
                    "get_layout",
                    new string[] { sheetName + " 是空表（没有已用区域）" },
                    new JsonObject
                    {
                        ["sheet"] = sheetName,
                        ["used_range"] = null,
                        ["rows"] = 0,
                        ["cols"] = 0,
                        ["freeze"] = null,
                        ["filter_range"] = null,
                        ["columns"] = new JsonArray(),
                        ["hidden_columns"] = new JsonArray(),
                        ["odd_rows"] = new JsonArray(),
                        ["tables"] = new JsonArray(),
                        ["charts"] = new JsonArray(),
                    });
            }

            var usedAddress = Str(used.Address);
            var topRow = Convert.ToInt32(used.Row, CultureInfo.InvariantCulture);
            var leftCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture);

            var maxCols = Math.Min(args.EffectiveMaxCols, usedCols);

            var columns = new JsonArray();
            var hiddenColumns = new JsonArray();

            for (var c = 0; c < maxCols; c++)
            {
                dynamic column = used.Columns[c + 1];
                var letter = ColumnName(leftCol - 1 + c);
                if (column.Hidden == true) hiddenColumns.Add(JsonValue.Create(letter));

                // COM 直接给 ColumnWidth（字符），比从磅换算准；Width 是磅，两个都给
                columns.Add(new JsonObject
                {
                    ["letter"] = letter,
                    ["width_chars"] = Math.Round(Convert.ToDouble(column.ColumnWidth, CultureInfo.InvariantCulture), 1),
                    ["width_pt"] = Math.Round(Convert.ToDouble(column.Width, CultureInfo.InvariantCulture), 2),
                });
            }

            // 行高只查前 500 行：异常行通常是"这一片被压住"，罕见出现在第 3000 行
            var rowsChecked = Math.Min(usedRows, LayoutMaxRowsChecked);
            var oddRows = new JsonArray();

            for (var r = 0; r < rowsChecked; r++)
            {
                dynamic row = used.Rows[r + 1];
                var height = Convert.ToDouble(row.RowHeight, CultureInfo.InvariantCulture);
                var hidden = row.Hidden == true;
                if (!hidden && height >= LayoutShortRow && height <= LayoutTallRow) continue;
                if (oddRows.Count >= LayoutMaxOddRows) continue;

                var entry = new JsonObject
                {
                    ["row"] = topRow + r,
                    ["height"] = Math.Round(height, 2),
                };
                if (hidden) entry["hidden"] = true;
                oddRows.Add(entry);
            }

            var tables = new JsonArray();
            dynamic listObjects = sheet.ListObjects;
            var tableCount = Convert.ToInt32(listObjects.Count, CultureInfo.InvariantCulture);
            for (var i = 1; i <= tableCount; i++)
            {
                dynamic table = listObjects.Item(i);
                var entry = new JsonObject { ["name"] = Str(table.Name) };
                try
                {
                    var style = Str(table.TableStyle.Name);
                    if (!string.IsNullOrWhiteSpace(style)) entry["style"] = style;
                }
                catch (Exception)
                {
                    // 表样式名拿不到就不报，不编一个
                }

                tables.Add(entry);
            }

            var charts = new JsonArray();
            dynamic chartObjects = sheet.ChartObjects();
            var chartCount = Convert.ToInt32(chartObjects.Count, CultureInfo.InvariantCulture);
            for (var i = 1; i <= chartCount; i++)
            {
                dynamic chartObject = chartObjects.Item(i);
                charts.Add(new JsonObject
                {
                    ["name"] = Str(chartObject.Name),
                    ["type"] = Convert.ToInt32(chartObject.Chart.ChartType, CultureInfo.InvariantCulture),
                    ["width"] = Math.Round(Convert.ToDouble(chartObject.Width, CultureInfo.InvariantCulture)),
                    ["height"] = Math.Round(Convert.ToDouble(chartObject.Height, CultureInfo.InvariantCulture)),
                });
            }

            var freeze = FreezeLocation(sheet);
            var filterRange = FilterRange(sheet);

            var lines = new List<string>
            {
                sheetName + " · " + usedAddress + " · " + usedRows + " 行 × " + usedCols + " 列"
                    + "（列宽/行高只查了前 " + maxCols + " 列 / " + rowsChecked + " 行）",
            };
            if (freeze != null) lines.Add("冻结窗格：" + freeze);
            if (filterRange != null) lines.Add("自动筛选：" + filterRange);
            if (hiddenColumns.Count > 0) lines.Add("隐藏列：" + JoinStrings(hiddenColumns));
            if (oddRows.Count > 0) lines.Add("异常行高/隐藏行 " + oddRows.Count + " 处");
            if (tables.Count > 0) lines.Add("表格对象 " + tables.Count + " 个");
            if (charts.Count > 0) lines.Add("图表 " + charts.Count + " 个");

            var detail = new JsonObject
            {
                ["sheet"] = sheetName,
                ["used_range"] = usedAddress,
                ["rows"] = usedRows,
                ["cols"] = usedCols,
                ["freeze"] = freeze,
                ["filter_range"] = filterRange,
                ["columns"] = columns,
                ["cols_truncated"] = maxCols < usedCols,
                ["hidden_columns"] = hiddenColumns,
                ["odd_rows"] = oddRows,
                ["odd_rows_truncated"] = oddRows.Count >= LayoutMaxOddRows,
                ["rows_checked"] = rowsChecked,
                ["tables"] = tables,
                ["charts"] = charts,
            };

            return ToolEnvelope.Success("get_layout", lines, detail);
        }

        /// <summary>
        /// 冻结位置。**只能从 ActiveWindow 拿**——SplitRow/SplitColumn 不是 worksheet 的属性。
        /// 目标表不是活动表时拿到的可能是别的窗口，所以异常一律返回 null（不猜）。
        /// </summary>
        private static string FreezeLocation(dynamic sheet)
        {
            try
            {
                dynamic window = sheet.Parent.ActiveWindow;
                if (window == null || window.FreezePanes != true) return null;

                var rows = Convert.ToInt32(window.SplitRow, CultureInfo.InvariantCulture);
                var columns = Convert.ToInt32(window.SplitColumn, CultureInfo.InvariantCulture);

                return rows > 0 || columns > 0
                    ? "冻结 " + rows + " 行 / " + columns + " 列"
                    : null;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static string FilterRange(dynamic sheet)
        {
            try
            {
                if (sheet.AutoFilterMode != true) return null;

                var address = Str(sheet.AutoFilter.Range.Address);
                return string.IsNullOrWhiteSpace(address) ? null : address;
            }
            catch (Exception)
            {
                return null;
            }
        }

        // ── COM 辅助 ──────────────────────────────────────────

        /// <summary>
        /// dynamic 的字符串取值。<c>x?.ToString() ?? ""</c> 在 dynamic 上下文里**仍然是 dynamic**，
        /// 会让 <c>new[]{...}</c> 被推断成 <c>dynamic[]</c>，到 ToolEnvelope 参数处类型不匹配。
        /// </summary>
        internal static string Str(object value) => Convert.ToString(value, CultureInfo.InvariantCulture);

        private static string ActiveSheetName(dynamic app)
        {
            try
            {
                return Str(app.ActiveSheet.Name);
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }

        /// <summary>
        /// 读附件的一页。**不碰 Excel**——文件在 users/attachments 下，
        /// 所以它在「本地工具」名单里，由加载项自己执行而不是派给窗格。
        /// 实现在 Core/Attachments（ADR-051）：Word 从这一轮起也走同一份，
        /// 分页口径、错误提示、plan 文案只定义一处。
        /// </summary>
        private static ToolEnvelope ReadAttachment(ReadAttachmentArgs args) => Files.ReadForTool(args);

        internal static dynamic SheetOf(string name)
        {
            dynamic app = ExcelDnaUtil.Application;
            return string.IsNullOrWhiteSpace(name) ? app.ActiveSheet : app.Worksheets.Item(name);
        }

        /// <summary>0 基列号 → 列名（0→A, 25→Z, 26→AA）。</summary>
        internal static string ColumnName(int zeroBased)
        {
            var name = string.Empty;
            var n = zeroBased;

            while (n >= 0)
            {
                name = (char)('A' + n % 26) + name;
                n = (n / 26) - 1;
            }

            return name;
        }

        /// <summary>
        /// COM 返回的二维数组下界通常是 **1**（VBA SAFEARRAY 语义），而 <c>new object[r,c]</c> 是 0。
        /// 统一按 GetLowerBound 折算，两种都能正确索引——P1.5 读选区就是踩在这里。
        /// </summary>
        internal static object[,] AsMatrix(object value, int rows, int cols)
        {
            if (value is object[,] matrix) return matrix;

            var filled = new object[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++) filled[r, c] = value;
            }

            return filled;
        }

        /// <summary>
        /// 读一块区域的 <c>NumberFormatLocal</c>。
        ///
        /// 区域级批量读在**非活动工作表上会整块返回空**（实测：同一格脚本单点读得到 "0.00"，
        /// 区域读却是空串）。所以先试批量，整块为空就退回逐格读——
        /// **只读有值的格子**，空格本来也不参与"同列格式一致性"的判据。
        /// </summary>
        private static object[,] ReadFormats(dynamic range, object[,] values, int rows, int cols)
        {
            var matrix = AsMatrix(range.NumberFormatLocal, rows, cols);

            for (var r = 1; r <= rows; r++)
            {
                for (var c = 1; c <= cols; c++)
                {
                    if (Str(CellAt(matrix, r, c)).Length > 0) return matrix;
                }
            }

            var filled = new object[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    if (Str(CellAt(values, r + 1, c + 1)).Trim().Length == 0) continue;
                    filled[r, c] = Str(range.Cells[r + 1, c + 1].NumberFormatLocal);
                }
            }

            return filled;
        }

        internal static object CellAt(object[,] matrix, int row, int col)
        {
            var r = row - 1 + matrix.GetLowerBound(0);
            var c = col - 1 + matrix.GetLowerBound(1);

            if (r > matrix.GetUpperBound(0) || c > matrix.GetUpperBound(1)) return null;
            return matrix[r, c];
        }

        private static string JoinStrings(JsonArray array)
        {
            var parts = new List<string>();
            foreach (var node in array)
            {
                var text = node?.ToString();
                if (!string.IsNullOrEmpty(text)) parts.Add(text);
            }

            return string.Join(",", parts);
        }

        /// <summary>
        /// 只报"非默认"的键。默认格一个字段都不加——否则 800 格 × 8 字段把上下文吃光，
        /// 而信息量为零（"没加粗"是常态，不需要说 800 遍）。
        /// 与 <c>addin/excel-tools.js</c> 的 compactFormat 逐键对齐。
        /// </summary>
        private static JsonObject CompactFormat(dynamic cell)
        {
            JsonObject format = null;

            dynamic font = cell.Font;
            if (font.Bold == true) { format = format ?? new JsonObject(); format["bold"] = true; }
            if (font.Italic == true) { format = format ?? new JsonObject(); format["italic"] = true; }

            var size = Convert.ToDouble(font.Size, CultureInfo.InvariantCulture);
            if (Math.Abs(size - 11) > 0.01) { format = format ?? new JsonObject(); format["size"] = size; }

            var color = ColorHex(font.Color);
            if (color != null && color != "#000000") { format = format ?? new JsonObject(); format["color"] = color; }

            var fill = ColorHex(cell.Interior.Color);
            if (fill != null && fill != "#FFFFFF") { format = format ?? new JsonObject(); format["fill"] = fill; }

            // 只报 Center/Justify：Right/Left 往往只是"按内容自动对齐"，不代表有人手动设过
            var horizontal = Convert.ToInt32(cell.HorizontalAlignment, CultureInfo.InvariantCulture);
            if (horizontal == -4108 || horizontal == -4130)
            {
                format = format ?? new JsonObject();
                format["h_align"] = horizontal == -4108 ? "Center" : "Justify";
            }

            var vertical = Convert.ToInt32(cell.VerticalAlignment, CultureInfo.InvariantCulture);
            if (vertical != -4107)
            {
                format = format ?? new JsonObject();
                format["v_align"] = vertical == -4160 ? "Top" : (vertical == -4108 ? "Center" : "Justify");
            }

            if (cell.WrapText == true) { format = format ?? new JsonObject(); format["wrap"] = true; }

            return format;
        }

        /// <summary>COM 的颜色是 BGR 整数；拿不到 RGB（主题色等）时返回 null，不猜。</summary>
        private static string ColorHex(object bgrValue)
        {
            if (bgrValue == null) return null;

            var bgr = Convert.ToInt32(bgrValue, CultureInfo.InvariantCulture);
            if (bgr < 0) return null;

            var red = bgr & 0xFF;
            var green = (bgr >> 8) & 0xFF;
            var blue = (bgr >> 16) & 0xFF;

            return "#" + red.ToString("X2", CultureInfo.InvariantCulture)
                + green.ToString("X2", CultureInfo.InvariantCulture)
                + blue.ToString("X2", CultureInfo.InvariantCulture);
        }

        // ── check_workbook ────────────────────────────────────

        /// <summary>
        /// 六条检查（ADR-012）。五条是 error，`col_too_narrow_probable` **只能是 warning**——
        /// 看不到 `###`，只能按"文本长度 vs 列宽"估，必然有误报。
        /// 判据与 <c>addin/excel-tools.js</c> 逐条对齐：新旧架构对同一张表必须给出同样结论，
        /// 否则用户会以为"换了架构以后检查变松/变严了"。
        /// </summary>
        private static ToolEnvelope CheckWorkbook(CheckWorkbookArgs args)
        {
            var targets = new List<dynamic>();

            if (args.All == true)
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic worksheets = app.Worksheets;
                var count = Convert.ToInt32(worksheets.Count, CultureInfo.InvariantCulture);

                // 隐藏表跳过：那是中间计算，查它只产生噪音
                for (var i = 1; i <= count; i++)
                {
                    dynamic sheet = worksheets.Item(i);
                    if (Convert.ToInt32(sheet.Visible, CultureInfo.InvariantCulture) == XlSheetVisible) targets.Add(sheet);
                }

                if (targets.Count == 0)
                {
                    return ToolEnvelope.Success(
                        "check_workbook",
                        new string[] { "没有可见工作表可检查（全被隐藏了）" },
                        new JsonObject
                        {
                            ["sheet"] = null,
                            ["sheets_checked"] = new JsonArray(),
                            ["rows"] = 0,
                            ["cols"] = 0,
                            ["truncated"] = false,
                            ["errors"] = new JsonArray(),
                            ["warnings"] = new JsonArray(),
                            ["counts"] = new JsonObject(),
                            ["fixable"] = 0,
                            ["rules"] = CheckRules.ForJson(ToolHosts.Excel),
                        });
                }
            }
            else
            {
                targets.Add(SheetOf(args.Sheet));
            }

            var parts = new List<JsonObject>();
            foreach (var sheet in targets) parts.Add(CheckOneSheet(sheet, args.EffectiveOffset, args.EffectiveMaxRows));

            var multi = parts.Count > 1;
            var errors = new JsonArray();
            var warnings = new JsonArray();

            foreach (var part in parts)
            {
                foreach (var node in (JsonArray)part["errors"]!) errors.Add(node?.DeepClone());
                foreach (var node in (JsonArray)part["warnings"]!) warnings.Add(node?.DeepClone());
            }

            // 工作簿级两条（断定义名称 / 图表源偏离数据）不挂在任何一张表上，
            // 单独扫一次整个簿，别塞进 CheckOneSheet 的逐表循环里（ADR-043）。
            AddWorkbookIssues(errors, targets);

            var counts = new JsonObject();
            foreach (var node in errors) CountRule(counts, node?["rule"]?.GetValue<string>());
            foreach (var node in warnings) CountRule(counts, node?["rule"]?.GetValue<string>());

            var totalRows = 0;
            var truncated = false;
            var names = new JsonArray();

            foreach (var part in parts)
            {
                totalRows += part["rows"]?.GetValue<int>() ?? 0;
                if (part["truncated"]?.GetValue<bool>() == true) truncated = true;
                names.Add(JsonValue.Create(part["sheet"]?.GetValue<string>()));
            }

            var lines = new List<string>();

            if (multi)
            {
                lines.Add("检查了 " + parts.Count + " 张表（" + JoinStrings(names) + "）："
                    + errors.Count + " 个问题，" + warnings.Count + " 个提醒");
            }
            else
            {
                var only = parts[0];
                var onlyAddress = Str(only["address"]?.GetValue<string>());
                lines.Add(onlyAddress.Length > 0
                    ? onlyAddress + " 检查完成：" + errors.Count + " 个问题，" + warnings.Count + " 个提醒"
                    : Str(only["sheet"]?.GetValue<string>()) + " 是空表，没有可检查的内容");
            }

            for (var i = 0; i < errors.Count && i < 5; i++)
            {
                var message = Str(errors[i]?["message"]?.GetValue<string>());
                lines.Add(multi ? "· [" + Str(errors[i]?["sheet"]?.GetValue<string>()) + "] " + message : "· " + message);
            }

            if (errors.Count > 5) lines.Add("· 还有 " + (errors.Count - 5) + " 个，见 detail.errors");

            var fixable = errors.Count(n => n?["suggest"] is not null)
                        + warnings.Count(n => n?["suggest"] is not null);

            if (fixable > 0)
            {
                lines.Add("其中 " + fixable + " 条带 suggest：把 issue 里的 suggest 原样放进 apply_ops 的 ops[] 就能修，改完再 check 一次。");
            }

            for (var i = 0; i < warnings.Count && i < 3; i++)
            {
                var prefix = multi ? "[" + Str(warnings[i]?["sheet"]?.GetValue<string>()) + "] " : string.Empty;
                lines.Add("· [提醒] " + prefix + Str(warnings[i]?["message"]?.GetValue<string>()));
            }

            var detail = new JsonObject
            {
                // 多表时这些字段要么重复要么没意义，给 null 免得模型以为"整批就一张表"
                ["sheet"] = multi ? null : parts[0]["sheet"]?.DeepClone(),
                ["sheets_checked"] = names,
                ["address"] = multi ? null : parts[0]["address"]?.DeepClone(),
                ["rows"] = totalRows,
                ["cols"] = multi ? null : parts[0]["cols"]?.DeepClone(),
                ["truncated"] = truncated,
                ["errors"] = errors,
                ["warnings"] = warnings,
                ["counts"] = counts,
                ["fixable"] = fixable,
                ["rules"] = CheckRules.ForJson(ToolHosts.Excel),
            };

            return ToolEnvelope.Success("check_workbook", lines, detail);
        }

        private static void CountRule(JsonObject counts, string rule)
        {
            if (string.IsNullOrEmpty(rule)) return;
            counts[rule] = (counts[rule]?.GetValue<int>() ?? 0) + 1;
        }

        /// <summary>检查单张表。多表模式就是循环调它——**检查逻辑只有一份**。</summary>
        private static JsonObject CheckOneSheet(dynamic sheet, int offset, int maxRows)
        {
            var result = new JsonObject
            {
                ["sheet"] = Str(sheet.Name),
                ["address"] = null,
                ["rows"] = 0,
                ["cols"] = 0,
                ["truncated"] = false,
                ["errors"] = new JsonArray(),
                ["warnings"] = new JsonArray(),
                ["counts"] = new JsonObject(),
            };

            var errors = (JsonArray)result["errors"]!;
            var warnings = (JsonArray)result["warnings"]!;

            dynamic used = sheet.UsedRange;
            object rawUsed = used.Value2;
            if (rawUsed == null) return result;

            var sheetName = Str(sheet.Name);
            var usedRows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
            var usedCols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);
            var topRow = Convert.ToInt32(used.Row, CultureInfo.InvariantCulture);
            var leftCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture);

            var startRow = Math.Min(Math.Max(offset, 0), usedRows);
            var takeRows = Math.Max(0, Math.Min(maxRows, usedRows - startRow));
            var cols = usedCols;

            result["address"] = Str(used.Address);
            result["rows"] = takeRows;
            result["cols"] = cols;
            result["truncated"] = startRow + takeRows < usedRows;

            if (takeRows == 0 || cols == 0) return result;

            // 文本/格式一次批量读：逐格读 2000×20 会慢到用户以为卡死
            var firstCell = ColumnName(leftCol - 1) + (topRow + startRow).ToString(CultureInfo.InvariantCulture);
            var lastCell = ColumnName(leftCol - 1 + cols - 1)
                + (topRow + startRow + takeRows - 1).ToString(CultureInfo.InvariantCulture);
            dynamic range = sheet.Range[firstCell + ":" + lastCell];

            // 同 GetCellMeta：Range.Text 在 COM 下不可用，判据一律基于 Value2
            var values = AsMatrix(range.Value2, takeRows, cols);
            var formats = ReadFormats(range, values, takeRows, cols);

            // 公式文本单独批量读一次：删掉被引用的工作表后，COM 把公式写成 =#REF!A1，
            // Value2 给的是错误码。只看值会把它当成普通 #REF! 计算错误，
            // 而真正的原因是"表没了"，得让用户去修引用（ADR-043）。
            object rawFormulas;
            try
            {
                rawFormulas = range.Formula;
            }
            catch (Exception)
            {
                rawFormulas = null;
            }
            var formulas = AsMatrix(rawFormulas, takeRows, cols);

            // ① 公式错误值  ② 占位文字残留  ③ 缺表引用（一次遍历同时判）
            for (var r = 0; r < takeRows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    var valueText = Str(CellAt(values, r + 1, c + 1));
                    var trimmed = valueText.Trim();
                    if (trimmed.Length == 0) continue;

                    var address = AddressOf(leftCol, topRow + startRow, r, c);
                    var formulaText = Str(CellAt(formulas, r + 1, c + 1));
                    var missingRef = formulaText.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0;

                    if (missingRef)
                    {
                        errors.Add(new JsonObject
                        {
                            ["rule"] = "missing_sheet_ref",
                            ["sheet"] = sheetName,
                            ["address"] = address,
                            ["text"] = formulaText,
                            ["message"] = address + " 的公式引用了已不存在的工作表：" + formulaText,
                        });
                    }

                    // 真错误值（=1/0 这类）Value2 给的是负的错误码，先映射回 "#DIV/0!" 再比
                    var errorText = ErrorTextOf(CellAt(values, r + 1, c + 1)) ?? trimmed;

                    // 缺表引用已经单独报过，别让同一个格子在两条规则里出现两次
                    if (!missingRef && Array.IndexOf(ErrorTexts, errorText) >= 0)
                    {
                        errors.Add(new JsonObject
                        {
                            ["rule"] = "formula_error",
                            ["sheet"] = sheetName,
                            ["address"] = address,
                            ["text"] = errorText,
                            ["message"] = address + " 是 " + errorText + "，公式已失效",
                        });
                    }

                    if (IsPlaceholder(trimmed))
                    {
                        errors.Add(new JsonObject
                        {
                            ["rule"] = "placeholder_left",
                            ["sheet"] = sheetName,
                            ["address"] = address,
                            ["text"] = valueText,
                            ["message"] = address + " 还是占位内容「" + valueText + "」",
                        });
                    }
                }
            }

            // ③ 数据区里的合并单元格：合并会挡住排序/筛选/写入
            AddMergedInTable(errors, used, sheetName, usedRows, cols, topRow, startRow);

            // ④ 同列数字格式不一致（空格子不参与比较）
            for (var c = 0; c < cols; c++)
            {
                var seen = new List<string>();
                for (var r = 0; r < takeRows; r++)
                {
                    if (Str(CellAt(values, r + 1, c + 1)).Trim().Length == 0) continue;

                    var format = Str(CellAt(formats, r + 1, c + 1));
                    if (format.Length > 0 && !seen.Contains(format)) seen.Add(format);
                }

                if (seen.Count <= 1) continue;

                var letter = ColumnName(leftCol - 1 + c);
                var sample = seen.GetRange(0, Math.Min(4, seen.Count));
                errors.Add(new JsonObject
                {
                    ["rule"] = "inconsistent_format",
                    ["sheet"] = sheetName,
                    ["address"] = letter + " 列",
                    ["text"] = null,
                    ["message"] = letter + " 列里有 " + seen.Count + " 种格式：" + string.Join(" / ", sample),
                    ["formats"] = ToJsonArray(seen, 8),
                });
            }

            // ④b 同列视觉格式不一致：COM 对**混合属性返回 null**，与 Office.js 同语义，
            //     所以不用逐格读两万次。表头行（used 第一行）故意排除：表头加粗是常态。
            if (usedRows >= 2)
            {
                var lastAbsoluteRow = (topRow + usedRows - 1).ToString(CultureInfo.InvariantCulture);
                var firstAbsoluteRow = (topRow + 1).ToString(CultureInfo.InvariantCulture);

                for (var c = 0; c < cols; c++)
                {
                    var hasText = false;
                    for (var r = 0; r < takeRows; r++)
                    {
                        if (Str(CellAt(values, r + 1, c + 1)).Trim().Length == 0) continue;
                        hasText = true;
                        break;
                    }

                    if (!hasText) continue;      // 空列不谈"一致性"

                    var letter = ColumnName(leftCol - 1 + c);
                    dynamic columnRange = sheet.Range[letter + firstAbsoluteRow + ":" + letter + lastAbsoluteRow];

                    // COM 的空 Variant 在 C# dynamic 下**不一定映射成 null**（可能是 DBNull），
                    // 只判 == null 会漏掉混合格式——这条判据就永远不报。
                    var bold = columnRange.Font.Bold;
                    var size = columnRange.Font.Size;

                    var mixed = new List<string>();
                    if (bold == null || bold is DBNull) mixed.Add("加粗");
                    if (size == null || size is DBNull) mixed.Add("字号");
                    if (mixed.Count == 0) continue;

                    errors.Add(new JsonObject
                    {
                        ["rule"] = "inconsistent_visual_format",
                        ["sheet"] = sheetName,
                        ["address"] = letter + " 列",
                        ["text"] = null,
                        ["message"] = letter + " 列在表头之外" + string.Join("、", mixed) + "不一致（看着会花）",
                    });
                }
            }

            // ⑤ 列宽可能不足（只能提醒）
            for (var c = 0; c < cols; c++)
            {
                double width;
                try
                {
                    // COM 的 ColumnWidth **就是字符数**，不用从磅换算（换算只能到 ±3%）
                    width = Convert.ToDouble(sheet.Columns[leftCol + c].ColumnWidth, CultureInfo.InvariantCulture);
                }
                catch (Exception)
                {
                    continue;
                }

                var longest = 0;
                var sample = string.Empty;

                for (var r = 0; r < takeRows; r++)
                {
                    var valueText = Str(CellAt(values, r + 1, c + 1));
                    if (valueText.Length > longest)
                    {
                        longest = valueText.Length;
                        sample = valueText;
                    }
                }

                // 中文字符约占两格，粗估
                var estimate = EstimateWidth(sample);
                if (longest == 0 || estimate <= width + 1) continue;

                var letter = ColumnName(leftCol - 1 + c);
                var absoluteCol = leftCol + c;
                warnings.Add(new JsonObject
                {
                    ["rule"] = "col_too_narrow_probable",
                    ["sheet"] = sheetName,
                    ["address"] = letter + " 列",
                    ["path"] = sheetName + "!" + letter + " 列",
                    ["text"] = sample,
                    ["message"] = letter + " 列宽 " + Math.Round(width, 1) + "，最长内容约需 " + estimate
                        + "，可能显示成 ###（需人工确认）",
                    // suggest 就是一条能原样塞进 ops[] 的 op：字段名由契约 record 序列化出来
                    ["suggest"] = CheckSuggest.Excel("col_too_narrow_probable", new OpItem
                    {
                        Op = "set_col_width",
                        Sheet = sheetName,
                        Columns = [absoluteCol],
                        Width = Math.Round((double)(estimate + 2), 1),
                    }),
                });
            }

            var sheetCounts = (JsonObject)result["counts"]!;
            foreach (var node in errors) CountRule(sheetCounts, node?["rule"]?.GetValue<string>());
            foreach (var node in warnings) CountRule(sheetCounts, node?["rule"]?.GetValue<string>());

            return result;
        }

        /// <summary>
        /// 找出"覆盖到数据行"的合并区。表头整块横跨是常见排版，不算问题。
        /// 先用 <c>used.MergeCells</c> 快速排除无合并的表，再按行过滤——
        /// 逐格扫整表在 2000×20 上会慢到秒级。
        /// </summary>
        private static void AddMergedInTable(
            JsonArray errors, dynamic used, string sheetName, int usedRows, int cols, int topRow, int startRow)
        {
            object merged = used.MergeCells;

            // false = 完全没有合并；只有 true / null（部分合并）才需要细查
            if (merged is bool only && !only) return;

            var seen = new List<string>();

            for (var r = 1; r <= usedRows && seen.Count < MaxMergedAreas; r++)
            {
                dynamic rowRange = used.Rows[r];
                object rowMerged = rowRange.MergeCells;
                if (rowMerged is bool none && !none) continue;

                for (var c = 1; c <= cols; c++)
                {
                    dynamic cell = used.Cells[r, c];
                    object cellMerged = cell.MergeCells;
                    if (!(cellMerged is bool inside) || !inside) continue;

                    var areaAddress = Str(cell.MergeArea.Address);
                    if (areaAddress.Length == 0 || seen.Contains(areaAddress)) continue;
                    seen.Add(areaAddress);

                    // 只把"跨行且延伸到数据行"的合并算问题
                    // dynamic 上下文里 out var 无法推断，必须显式写类型
                    if (!TryParseRowSpan(areaAddress, out int top, out int bottom)) continue;
                    if (bottom <= top || bottom <= topRow + startRow) continue;

                    errors.Add(new JsonObject
                    {
                        ["rule"] = "merged_in_table",
                        ["sheet"] = sheetName,
                        ["address"] = areaAddress,
                        ["text"] = null,
                        ["message"] = areaAddress + " 落在数据区里，会影响排序/筛选/写入",
                    });
                }
            }
        }

        private static string AddressOf(int leftCol, int firstAbsoluteRow, int r, int c)
        {
            return ColumnName(leftCol - 1 + c) + (firstAbsoluteRow + r).ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Value2 对**真错误值**返回负的错误码（VBA 的 CVErr），低 16 位就是
        /// xlErrXXX 常量（2000/2007/2015/2023/2029/2036/2042）。转回 "#REF!" 这类文本，
        /// 才能和"用户手打的字符串 #REF!"走同一条判据。
        /// </summary>
        internal static string ErrorTextOf(object value)
        {
            if (!(value is int code) || code >= 0) return null;

            switch (code & 0xFFFF)
            {
                case 2000: return "#NULL!";
                case 2007: return "#DIV/0!";
                case 2015: return "#VALUE!";
                case 2023: return "#REF!";
                case 2029: return "#NAME?";
                case 2036: return "#NUM!";
                case 2042: return "#N/A";
                default: return null;
            }
        }

        private static bool IsPlaceholder(string text)
        {
            var trimmed = Str(text).Trim();
            if (trimmed.Length == 0) return false;

            foreach (var placeholder in Placeholders)
            {
                if (string.Equals(placeholder, trimmed, StringComparison.Ordinal)) return true;
            }

            // 三个以上的连续 x / X：模板残留的典型形状
            if (trimmed.Length < 3) return false;

            foreach (var ch in trimmed)
            {
                if (ch != 'x' && ch != 'X') return false;
            }

            return true;
        }

        /// <summary>中文/全角按 2 格算，与 JS 的 <c>charCodeAt(0) &gt; 255</c> 同口径。</summary>
        private static int EstimateWidth(string text)
        {
            var width = 0;
            foreach (var ch in Str(text)) width += ch > 255 ? 2 : 1;
            return width;
        }

        /// <summary>
        /// 从 <c>$A$2:$A$3</c> 这样的地址里取首末行号。
        /// 必须先剥掉表名前缀再解析——贪婪前缀会把 <c>查!A2:A3</c> 里的 <c>:A</c> 也吃掉。
        /// </summary>
        private static bool TryParseRowSpan(string address, out int top, out int bottom)
        {
            top = 0;
            bottom = 0;

            var bare = Str(address);
            var bang = bare.LastIndexOf('!');
            if (bang >= 0) bare = bare.Substring(bang + 1);

            var parts = bare.Split(':');
            if (parts.Length == 0 || !TryRowOf(parts[0], out top)) return false;

            bottom = parts.Length > 1 && TryRowOf(parts[1], out var parsed) ? parsed : top;
            return true;
        }

        private static bool TryRowOf(string cell, out int row)
        {
            row = 0;

            var start = cell.Length;
            while (start > 0 && char.IsDigit(cell[start - 1])) start--;
            if (start == cell.Length) return false;

            return int.TryParse(cell.Substring(start), NumberStyles.Integer, CultureInfo.InvariantCulture, out row);
        }

        private static JsonArray ToJsonArray(List<string> values, int max)
        {
            var array = new JsonArray();
            for (var i = 0; i < values.Count && i < max; i++) array.Add(JsonValue.Create(values[i]));
            return array;
        }
    }
}
