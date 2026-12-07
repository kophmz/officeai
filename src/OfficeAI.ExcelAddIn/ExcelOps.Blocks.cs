using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// range 级大块操作：fill_range / copy_range / move_range / convert_to_values，
    /// 外加单格 set_cell。
    ///
    /// 为什么单开一个 partial：这四个 op 的参数形状（source/target）和"按地址解析一块区域"
    /// 的老路子不同，塞进 ExcelOps.cs 会把那里已经 1300 行的分派搅浑。
    ///
    /// **为什么要它们**：逐格 set_values 有 2000 格上限，而"把 B2 的公式填到 B800"、
    /// "整块搬到另一张表"是真实高频场景。单个 range 级 op 走 Excel 自己的
    /// AutoFill / Copy / Cut，既快（一次 COM 往返）又不会把相对引用算错。
    /// </summary>
    internal static partial class ExcelOps
    {
        /// <summary>range 级 op 单次允许的最大格数。超过就该拆成几次，而不是让 Excel 卡死。</summary>
        private const int MaxBlockCells = 200000;

        /// <summary>AutoFill 的填充类型：xlFillDefault，让 Excel 自己判断"复制"还是"序列"。</summary>
        private const int XlFillDefault = 0;

        /// <summary>
        /// 公式里的 A1 引用。前后加边界，避免把函数名里的字母数字当引用
        /// （<c>LOG10(</c> 里的 <c>G10</c>、<c>Sheet1</c> 里的 <c>eet1</c>）。
        /// </summary>
        private static readonly Regex A1Ref = new(
            @"(?<![A-Za-z0-9_$.])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])",
            RegexOptions.Compiled);

        // ── 单格 ───────────────────────────────────────────────

        private static void PlanSetCell(OpPlan plan, OpItem op, string at)
        {
            if (string.IsNullOrWhiteSpace(op.Address))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：address 必填", "set_cell 要指定一个格子，如 B2");
                return;
            }

            dynamic range = ResolveRange(op, out _);
            var rows = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
            var cols = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

            if (rows != 1 || cols != 1)
            {
                Fail(plan, ErrorCodes.InvalidArgs,
                    at + "：set_cell 只能写一个格子，" + ExcelTools.Str(range.Address) + " 是 " + rows + "×" + cols,
                    "多格改用 set_values / set_formulas，或把 address 收成单个格");
                return;
            }

            plan.Record = Snapshot(op.Op, range, 1);

            if (HasContent(range)) plan.Overwrites = true;

            var shown = op.Value is null ? "（空）" : op.Value.ToJsonString();
            plan.Text = ExcelTools.Str(range.Address) + " ← " + shown
                + (op.ExpectedValue is null && op.ExpectedFormula is null ? string.Empty : "（写前对账）");
        }

        private static void WriteCell(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);

            CheckExpectation(op, range);

            var text = op.Value is JsonValue node && node.TryGetValue<string>(out var s) ? s : null;

            if (op.Value is null)
            {
                range.ClearContents();
            }
            else if (text != null && text.StartsWith("=", StringComparison.Ordinal))
            {
                // 单格赋 Formula 才会被当成公式；Value2 会把 "=A1*2" 存成文本
                range.Formula = text;
            }
            else
            {
                range.Value2 = ToClr(op.Value);
            }
        }

        /// <summary>
        /// 写前对账：模型读完之后用户可能手工改过这一格，靠它避免静默覆盖。
        /// 不符就抛——Plan 阶段已经过了，这里的异常会变成该条 op 的 failures 条目，整条不写。
        /// </summary>
        private static void CheckExpectation(OpItem op, dynamic range)
        {
            if (op.ExpectedFormula is not null)
            {
                var address = ExcelTools.Str(range.Address);
                var actual = ExcelTools.Str(range.Formula);

                if (!string.Equals(actual, op.ExpectedFormula, StringComparison.Ordinal))
                {
                    throw new InvalidOperationException(
                        "写前对账失败：「" + address + "」的公式现在是「" + actual
                        + "」，不是期望的「" + op.ExpectedFormula + "」。可能用户刚改过这一格，请重新读一次再决定。");
                }

                return;
            }

            if (op.ExpectedValue is null) return;

            var now = ScalarText(range.Value2);
            var want = op.ExpectedValue is JsonValue jv && jv.TryGetValue<string>(out var expectedText)
                ? expectedText
                : ScalarText(ToClr(op.ExpectedValue));

            if (!string.Equals(now, want, StringComparison.Ordinal))
            {
                throw new InvalidOperationException(
                    "写前对账失败：「" + ExcelTools.Str(range.Address) + "」现在是「" + now
                    + "」，不是期望的「" + want + "」。可能用户刚改过这一格，请重新读一次再决定。");
            }
        }

        // ── 大块 ───────────────────────────────────────────────

        private static void PlanBlock(OpPlan plan, OpItem op, string at)
        {
            if (op.Op == "convert_to_values")
            {
                dynamic only = ResolveRange(op, out _);
                var cells = CountCells(only);
                if (cells > MaxBlockCells)
                {
                    Fail(plan, ErrorCodes.InvalidRange,
                        at + "：" + cells + " 格超过单次上限 " + MaxBlockCells,
                        "分几次做，或先缩小区域");
                    return;
                }

                plan.Record = Snapshot(op.Op, only, cells);
                plan.Text = ExcelTools.Str(only.Address) + " ← 公式冻结成值（" + cells + " 格）";
                return;
            }

            if (string.IsNullOrWhiteSpace(op.Source) || string.IsNullOrWhiteSpace(op.Target))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：source 和 target 都必填",
                    "如 {\"op\":\"copy_range\",\"source\":\"A1:F500\",\"target\":\"Sheet2!A1\"}");
                return;
            }

            dynamic src = RangeOf(op.SourceSheet, op.Source!, out _);
            dynamic dst = RangeOf(op.Sheet, op.Target!, out _);

            var srcRows = Convert.ToInt32(src.Rows.Count, CultureInfo.InvariantCulture);
            var srcCols = Convert.ToInt32(src.Columns.Count, CultureInfo.InvariantCulture);

            if (op.Op == "fill_range")
            {
                var dstRows = Convert.ToInt32(dst.Rows.Count, CultureInfo.InvariantCulture);
                var dstCols = Convert.ToInt32(dst.Columns.Count, CultureInfo.InvariantCulture);

                // 必须整块平铺：多出来半格就没有"源"可依，Excel 会按自己的规则瞎猜
                if (dstRows % srcRows != 0 || dstCols % srcCols != 0)
                {
                    Fail(plan, ErrorCodes.InvalidArgs,
                        at + "：目标 " + dstRows + "×" + dstCols + " 不是源 " + srcRows + "×" + srcCols
                        + " 的整数倍",
                        "把 target 收成整块，如源是 B2（1 格）就填到 B2:B800");
                    return;
                }

                var cells = dstRows * dstCols;
                if (cells > MaxBlockCells)
                {
                    Fail(plan, ErrorCodes.InvalidRange,
                        at + "：" + cells + " 格超过单次上限 " + MaxBlockCells, "分几次填");
                    return;
                }

                plan.Record = Snapshot(op.Op, dst, cells);

                /* 覆盖就是覆盖，超过 2000 格也一样——那个 `cells <= MaxSnapshotCells` 旧条件
                 * 会让大块填充既不标记覆盖、也不提示"撤不回来"，回包看起来像"什么都没盖掉"。
                 * 撤不回来由 Record 里的 truncated 单独报（见 detail.undo_truncated）。 */
                if (HasContent(dst)) plan.Overwrites = true;

                plan.Text = ExcelTools.Str(src.Address) + " → 填充 " + ExcelTools.Str(dst.Address)
                    + "（" + cells + " 格）";
                return;
            }

            // copy / move：目标给左上角就按源形状铺开；给整块则必须同形状
            var targetRows = Convert.ToInt32(dst.Rows.Count, CultureInfo.InvariantCulture);
            var targetCols = Convert.ToInt32(dst.Columns.Count, CultureInfo.InvariantCulture);

            var block = dst;
            if (targetRows != srcRows || targetCols != srcCols)
            {
                if (targetRows == 1 && targetCols == 1)
                {
                    dynamic sheet = dst.Worksheet;
                    block = sheet.Range[dst.Address].Resize[srcRows, srcCols];
                }
                else
                {
                    Fail(plan, ErrorCodes.InvalidArgs,
                        at + "：目标 " + targetRows + "×" + targetCols + " 与源 " + srcRows + "×" + srcCols
                        + " 形状不同",
                        "target 只给左上角一个格（如 H1），或者给与源同形状的整块");
                    return;
                }
            }

            var blockCells = srcRows * srcCols;
            if (blockCells > MaxBlockCells)
            {
                Fail(plan, ErrorCodes.InvalidRange,
                    at + "：" + blockCells + " 格超过单次上限 " + MaxBlockCells, "分几次搬");
                return;
            }

            if (Overlaps(src, block))
            {
                Fail(plan, ErrorCodes.InvalidArgs, at + "：源与目标重叠", "目标和源不能有交集；先把目标挪开");
                return;
            }

            // move 的撤销记录记**源**：被剪走的数据才是真正会丢的那一侧
            plan.Record = Snapshot(op.Op, op.Op == "move_range" ? src : block, blockCells);

            if (HasContent(block)) plan.Overwrites = true;

            plan.Text = ExcelTools.Str(src.Address) + (op.Op == "copy_range" ? " → 复制到 " : " → 移动到 ")
                + ExcelTools.Str(block.Address)
                + (op.Op == "move_range" ? "（源区域会清空，撤销只恢复源）" : string.Empty);
        }

        private static void ExecuteBlock(OpItem op)
        {
            if (op.Op == "convert_to_values")
            {
                dynamic range = ResolveRange(op, out _);
                dynamic values = range.Value2;
                range.Value2 = values;
                return;
            }

            dynamic src = RangeOf(op.SourceSheet, op.Source!, out _);

            if (op.Op == "fill_range")
            {
                dynamic dst = RangeOf(op.Sheet, op.Target!, out _);
                FillInto(src, dst);
                return;
            }

            dynamic anchor = RangeOf(op.Sheet, op.Target!, out _);
            var srcRows = Convert.ToInt32(src.Rows.Count, CultureInfo.InvariantCulture);
            var srcCols = Convert.ToInt32(src.Columns.Count, CultureInfo.InvariantCulture);

            dynamic block = anchor;
            if (Convert.ToInt32(anchor.Rows.Count, CultureInfo.InvariantCulture) != srcRows
                || Convert.ToInt32(anchor.Columns.Count, CultureInfo.InvariantCulture) != srcCols)
            {
                block = anchor.Resize[srcRows, srcCols];
            }

            dynamic app = ExcelDnaUtil.Application;
            var previous = true;

            try
            {
                previous = Convert.ToBoolean(app.DisplayAlerts, CultureInfo.InvariantCulture);
                app.DisplayAlerts = false;

                if (op.Op == "copy_range") src.Copy(block);
                else src.Cut(block);
            }
            finally
            {
                app.DisplayAlerts = previous;
            }
        }

        /// <summary>
        /// 填充：源正好在目标左上角时交给 Excel 的 AutoFill（相对引用位移它最靠得住）；
        /// 源和目标不共边（比如把表头复制到另一列）就自己平铺，逐块把引用位移过去。
        /// </summary>
        private static void FillInto(dynamic src, dynamic dst)
        {
            var srcTop = Convert.ToInt32(src.Row, CultureInfo.InvariantCulture);
            var srcLeft = Convert.ToInt32(src.Column, CultureInfo.InvariantCulture);
            var dstTop = Convert.ToInt32(dst.Row, CultureInfo.InvariantCulture);
            var dstLeft = Convert.ToInt32(dst.Column, CultureInfo.InvariantCulture);

            if (srcTop == dstTop && srcLeft == dstLeft)
            {
                src.AutoFill(dst, XlFillDefault);
                return;
            }

            var srcRows = Convert.ToInt32(src.Rows.Count, CultureInfo.InvariantCulture);
            var srcCols = Convert.ToInt32(src.Columns.Count, CultureInfo.InvariantCulture);
            var dstRows = Convert.ToInt32(dst.Rows.Count, CultureInfo.InvariantCulture);
            var dstCols = Convert.ToInt32(dst.Columns.Count, CultureInfo.InvariantCulture);

            var hasFormula = Convert.ToBoolean(src.HasFormula, CultureInfo.InvariantCulture);

            // 没公式时读 Value2：类型（数字/日期/文本）完整保留，比走 Formula 少一次解析
            var source = MatrixAs(hasFormula ? src.Formula : src.Value2, srcRows, srcCols);

            var grid = new object[dstRows, dstCols];
            for (var r = 0; r < dstRows; r++)
            {
                for (var c = 0; c < dstCols; c++)
                {
                    var tileRow = r % srcRows;
                    var tileCol = c % srcCols;
                    var value = source[tileRow, tileCol];

                    if (!hasFormula) grid[r, c] = value;
                    else grid[r, c] = ShiftFormula(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty, r - tileRow, c - tileCol);
                }
            }

            if (hasFormula) dst.Formula = grid;
            else dst.Value2 = grid;
        }

        /// <summary>把 COM 给的东西（可能是一格标量，也可能是 1-based 二维数组）拍平成 0-based 矩阵。</summary>
        private static object[,] MatrixAs(object raw, int rows, int cols)
        {
            var grid = new object[rows, cols];

            if (raw is object[,] matrix)
            {
                var lower0 = matrix.GetLowerBound(0);
                var lower1 = matrix.GetLowerBound(1);

                for (var r = 0; r < rows; r++)
                {
                    for (var c = 0; c < cols; c++) grid[r, c] = matrix[lower0 + r, lower1 + c];
                }

                return grid;
            }

            grid[0, 0] = raw ?? string.Empty;
            return grid;
        }

        /// <summary>
        /// 把公式里的相对引用按 (dRow, dCol) 位移。<c>$</c> 锚定的那一维不动。
        /// 引号里的内容整段跳过——<c>="见 A1"</c> 里的 A1 是文本，不是引用。
        /// </summary>
        private static string ShiftFormula(string formula, int dRow, int dCol)
        {
            if (dRow == 0 && dCol == 0) return formula;
            if (formula.IndexOf('=') != 0) return formula;

            var sb = new StringBuilder(formula.Length + 8);
            var i = 0;

            while (i < formula.Length)
            {
                if (formula[i] == '"')
                {
                    var close = formula.IndexOf('"', i + 1);
                    if (close < 0)
                    {
                        sb.Append(formula, i, formula.Length - i);
                        break;
                    }

                    sb.Append(formula, i, close - i + 1);
                    i = close + 1;
                    continue;
                }

                var segmentEnd = formula.IndexOf('"', i);
                if (segmentEnd < 0) segmentEnd = formula.Length;

                var segment = formula.Substring(i, segmentEnd - i);
                sb.Append(A1Ref.Replace(segment, m => ShiftRef(m, dRow, dCol)));
                i = segmentEnd;
            }

            return sb.ToString();
        }

        private static string ShiftRef(Match m, int dRow, int dCol)
        {
            var colAbs = m.Groups[1].Value.Length > 0;
            var colText = m.Groups[2].Value;
            var rowAbs = m.Groups[3].Value.Length > 0;
            var rowText = m.Groups[4].Value;

            var col = ColumnIndex(colText);
            var row = int.Parse(rowText, CultureInfo.InvariantCulture);

            if (!colAbs) col += dCol;
            if (!rowAbs) row += dRow;

            // 移出行列范围就是 Excel 里的 #REF!
            if (col < 1 || row < 1) return "#REF!";

            return (colAbs ? "$" : string.Empty)
                + ColumnName(col)
                + (rowAbs ? "$" : string.Empty)
                + row.ToString(CultureInfo.InvariantCulture);
        }

        private static int ColumnIndex(string letters)
        {
            var value = 0;

            foreach (var ch in letters.ToUpperInvariant())
            {
                value = value * 26 + (ch - 'A' + 1);
            }

            return value;
        }

        private static string ColumnName(int index)
        {
            var name = string.Empty;

            while (index > 0)
            {
                var rem = (index - 1) % 26;
                name = (char)('A' + rem) + name;
                index = (index - 1) / 26;
            }

            return name;
        }

        // ── 小工具 ─────────────────────────────────────────────

        /// <summary>按「表名 + 地址」解析一块区域；地址里带 <c>Sheet1!A1</c> 时以它为准。</summary>
        internal static dynamic RangeOf(string sheetName, string address, out string resolvedSheet)
        {
            var bare = address ?? string.Empty;
            resolvedSheet = sheetName ?? string.Empty;

            var bang = bare.LastIndexOf('!');
            if (bang >= 0)
            {
                if (resolvedSheet.Length == 0) resolvedSheet = bare.Substring(0, bang).Trim('\'');
                bare = bare.Substring(bang + 1);
            }

            dynamic sheet = ExcelTools.SheetOf(resolvedSheet.Length == 0 ? null : resolvedSheet);
            resolvedSheet = ExcelTools.Str(sheet.Name);

            return sheet.Range[bare.Trim()];
        }

        private static int CountCells(dynamic range) =>
            Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture)
            * Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

        private static bool Overlaps(dynamic a, dynamic b)
        {
            var aRow = Convert.ToInt32(a.Row, CultureInfo.InvariantCulture);
            var aCol = Convert.ToInt32(a.Column, CultureInfo.InvariantCulture);
            var aLast = aRow + Convert.ToInt32(a.Rows.Count, CultureInfo.InvariantCulture) - 1;
            var aLastCol = aCol + Convert.ToInt32(a.Columns.Count, CultureInfo.InvariantCulture) - 1;

            var bRow = Convert.ToInt32(b.Row, CultureInfo.InvariantCulture);
            var bCol = Convert.ToInt32(b.Column, CultureInfo.InvariantCulture);
            var bLast = bRow + Convert.ToInt32(b.Rows.Count, CultureInfo.InvariantCulture) - 1;
            var bLastCol = bCol + Convert.ToInt32(b.Columns.Count, CultureInfo.InvariantCulture) - 1;

            // 同一张表才有重叠可言
            if (!string.Equals(ExcelTools.Str(a.Worksheet.Name), ExcelTools.Str(b.Worksheet.Name), StringComparison.Ordinal))
            {
                return false;
            }

            return aRow <= bLast && bRow <= aLast && aCol <= bLastCol && bCol <= aLastCol;
        }

        private static string ScalarText(object value)
        {
            if (value is null || value is DBNull) return string.Empty;
            if (value is double d) return d.ToString("G15", CultureInfo.InvariantCulture);
            if (value is bool b) return b ? "TRUE" : "FALSE";

            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        /// <summary>
        /// 写完之后**立刻回读**刚写过的地方，把公式错误值捞出来。
        ///
        /// 为什么值得多读一次：写完 <c>=A1*1.1</c> 若变成 <c>#REF!</c> 或 <c>#VALUE!</c>，
        /// 模型从自己的 plan 里看不出来（它只知道自己写了什么，不知道算出来是什么），
        /// 于是照样回一句"已完成"。用户第二天打开表才发现整列是错误值。
        /// 只扫 2000 格以内——大块回读比写入还贵，那属于 <c>check_workbook</c> 的活。
        /// </summary>
        private static JsonArray ScanWrittenErrors(List<OpPlan> plans)
        {
            var errors = new JsonArray();

            foreach (var plan in plans)
            {
                if (!plan.Ok) continue;

                var op = plan.Op;

                if (op.Op is not ("set_values" or "set_formulas" or "set_cell" or "fill_range")) continue;

                // fill_range 的作用区在 target 上，其余在 address
                var address = op.Op == "fill_range" ? op.Target : op.Address;
                if (string.IsNullOrWhiteSpace(address)) continue;

                try
                {
                    dynamic range = RangeOf(op.Sheet, address, out var sheetName);
                    var rows = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
                    var cols = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

                    if (rows * cols > MaxSnapshotCells) continue;

                    var values = range.Value2;
                    var matrix = values as object[,];

                    var firstRow = Convert.ToInt32(range.Row, CultureInfo.InvariantCulture);
                    var firstCol = Convert.ToInt32(range.Column, CultureInfo.InvariantCulture);

                    for (var r = 0; r < rows; r++)
                    {
                        for (var c = 0; c < cols; c++)
                        {
                            object cell = matrix is null
                                ? values
                                : matrix[matrix.GetLowerBound(0) + r, matrix.GetLowerBound(1) + c];

                            var text = ExcelTools.ErrorTextOf(cell);
                            if (string.IsNullOrEmpty(text)) continue;

                            errors.Add(new JsonObject
                            {
                                ["sheet"] = sheetName,
                                ["address"] = ColumnName(firstCol + c) + (firstRow + r).ToString(CultureInfo.InvariantCulture),
                                ["value"] = text,
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    Diag.Error("scan_written_errors", ex);
                }
            }

            return errors;
        }
    }
}
