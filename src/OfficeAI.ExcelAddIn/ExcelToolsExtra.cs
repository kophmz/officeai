using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Guides;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// 第二批读工具：<c>select_range</c> / <c>find_cells</c> / <c>read_sheet_features</c> /
    /// <c>aggregate_range</c> / <c>read_formats</c> / <c>trace_precedents</c> / <c>trace_dependents</c>
    /// / <c>load_guide</c>。
    ///
    /// 单独一个 partial 的理由：这些工具解决的是同一类问题——**让模型少读、让用户看得见**。
    /// 摆在 ExcelTools.cs 里会和"逐个读表"的老工具混在一起，看不出分工。
    /// </summary>
    internal static partial class ExcelTools
    {
        // COM 常量。名字都写清楚，别在调用点上出现裸数字。
        private const int XlValues = -4163;
        private const int XlPart = 2;
        private const int XlWhole = 1;
        private const int XlByRows = 1;
        private const int XlNext = 1;
        private const int XlCellTypeFormulas = -4123;

        /// <summary>正则 / 类型精筛一次最多扫的格子数。两种扫描模式共用，别各写一个上限。</summary>
        private const int MaxScanCells = 50000;
        private const int XlCellTypeAllValidation = -4174;
        private const int XlErrors = 16;

        // ── get_workbook_context ───────────────────────────────

        /// <summary>
        /// 整本工作簿的"一眼看懂"。**返回文本行**（不是 JSON）：
        /// JSON 里那些花括号引号在 7 张表上要多花两三倍 token，而模型读这种短行毫无障碍。
        ///
        /// 存在的唯一理由是**省步数**：没有它，模型要"知道 7 张表各有什么列"就得
        /// read_range 七八次，一次一步，40 步的预算一半烧在摸路上（真机实测就是 40 步跑满还没写）。
        /// </summary>
        private static ToolEnvelope GetWorkbookContext(GetWorkbookContextArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic book = app.ActiveWorkbook;

            if (book is null)
            {
                return ToolEnvelope.Failure(ErrorCodes.Internal, "没有打开的工作簿", "先打开一个工作簿");
            }

            dynamic active = app.ActiveSheet;
            var activeName = Str(active.Name);
            (string Address, int Rows, int Cols, int FirstCol, bool Empty) activeUsed = DescribeUsed(active);

            var lines = new List<string>();
            var sheets = new JsonArray();
            var summary = new List<string>();

            var count = Convert.ToInt32(book.Worksheets.Count, CultureInfo.InvariantCulture);

            /* 表头给**每一张表**，不只是活动表。
             *
             * 这一条是被实测推翻的：最初只给活动表表头，结果"把各表的
             * 列名汇总一下"这种任务，模型还是要 read_range 六次去拿六张表的表头——
             * 六次就是六轮模型往返（约 6 秒）。而七张表、每张六列的表头总共才两三百字。
             *
             * 不给各表表头是因为在内存里读表头是毫秒级、还能按 sheetId 直取；
             * 我们的每一次读都是一轮模型往返，所以宁可一次多给。
             * 表特别多时截断：超过 MaxTablesWithHeaders 张只给前几张，剩下的让模型自己读。 */
            const int MaxTablesWithHeaders = 12;
            const int MaxTotalHeaderNames = 220;

            var headerBudget = MaxTotalHeaderNames;
            var headerShown = 0;

            for (var i = 1; i <= count; i++)
            {
                dynamic sheet = book.Worksheets.Item(i);
                var name = Str(sheet.Name);
                var visible = Convert.ToInt32(sheet.Visible, CultureInfo.InvariantCulture) == -1;
                (string Address, int Rows, int Cols, int FirstCol, bool Empty) used = DescribeUsed(sheet);

                var label = name + (used.Empty ? "（空表）" : " " + used.Address) + (visible ? string.Empty : "【隐藏】");

                // 表头：给预算内、且表数没超上限的表
                if (args.EffectiveHeaders && !used.Empty && headerShown < MaxTablesWithHeaders && headerBudget > 0)
                {
                    var headers = ReadHeaderRow(sheet, used.Cols);

                    if (headers.Count > 0)
                    {
                        // 单表列名太多时截断，别让一张宽表吃掉所有预算
                        var take = Math.Min(headers.Count, Math.Min(GetWorkbookContextArgs.MaxHeaderColumns, headerBudget));
                        var shownHeaders = headers.GetRange(0, take);

                        label += " —— " + string.Join(" | ", shownHeaders)
                            + (take < headers.Count ? " …（共 " + headers.Count + " 列）" : string.Empty);

                        headerBudget -= take;
                        headerShown++;
                    }
                }

                summary.Add(label);

                sheets.Add(new JsonObject
                {
                    ["name"] = name,
                    ["used_range"] = used.Empty ? null : used.Address,
                    ["rows"] = used.Rows,
                    ["cols"] = used.Cols,
                    ["visible"] = visible,
                    ["active"] = string.Equals(name, activeName, StringComparison.Ordinal),
                });
            }

            lines.Add("活动工作表：" + activeName
                + (activeUsed.Empty
                    ? "（空表，可以随便写）"
                    : "（已用区域 " + activeUsed.Address + "，约 " + activeUsed.Rows + " 行 × " + activeUsed.Cols + " 列）"));

            // 每张表一行：名称 + 区域 + 表头。多张表时用换行而不是顿号，读起来不挤成一团
            lines.Add("全部工作表（" + count + "）：" + (count > 1 ? "\n  " : string.Empty) + string.Join("\n  ", summary));

            // 选区判断"整列"时要用活动表的表头，顺手取一次（表清单那段已经给过，这里只要名字）
            var activeHeaders = args.EffectiveHeaders && !activeUsed.Empty
                ? ReadHeaderRow(active, activeUsed.Cols)
                : new List<string>();

            var selection = SafeSelection(app);
            if (selection is not null)
            {
                var picked = selection.Address;
                var selRows = selection.Rows;
                var selCols = selection.Cols;

                var note = string.Empty;

                // 整列选中时把列名说出来：用户说"这一列"指的是哪一列，模型不用自己回去推
                if (selCols == 1 && selRows > 1000 && activeHeaders.Count > 0)
                {
                    // headers 从 A 列（Cells[1,1]）开始读，所以按绝对列号减 1 对齐
                    var index = selection.Column - 1;

                    if (index >= 0 && index < activeHeaders.Count && activeHeaders[index].Length > 0)
                    {
                        note = "（整列「" + activeHeaders[index] + "」）";
                    }
                }

                lines.Add("当前选区：" + picked + note);
            }

            // 这一句是治"反复读表数行数"的：直接给用途，比让模型自己推断便宜得多
            lines.Add("（\"多少行 / 多少条记录\"这类问题直接用上面的区域大小回答，不要逐块 read_range 去数）");

            return ToolEnvelope.Success(
                "get_workbook_context",
                lines,
                new JsonObject { ["sheets"] = sheets, ["active"] = activeName });
        }

        /// <summary>已用区域的描述。空表也要能分辨——`UsedRange` 在空表上返回 A1。</summary>
        private static (string Address, int Rows, int Cols, int FirstCol, bool Empty) DescribeUsed(dynamic sheet)
        {
            try
            {
                dynamic used = sheet.UsedRange;

                var rows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
                var cols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);
                var firstCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture);
                var address = Str(used.Address).Replace("$", string.Empty);

                var empty = rows <= 1 && cols <= 1 && IsBlank(used.Value2);
                return (address, rows, cols, firstCol, empty);
            }
            catch (Exception ex)
            {
                Diag.Error("context:used", ex);
                return ("?", 0, 0, 1, true);
            }
        }

        private static bool IsBlank(object value)
        {
            if (value is null || value is DBNull) return true;

            return value is string text && text.Length == 0;
        }

        /// <summary>活动表第一行的列名。遇到连续两个空格就停——右边是"看起来空但有格式"的列。</summary>
        private static List<string> ReadHeaderRow(dynamic sheet, int cols)
        {
            var headers = new List<string>();
            if (cols <= 0) return headers;

            var width = Math.Min(cols, GetWorkbookContextArgs.MaxHeaderColumns);

            try
            {
                // 一行一次读：逐格读 40 次 COM 会让这个"省步数"的工具自己变成慢工具
                dynamic range = sheet.Range[sheet.Cells[1, 1], sheet.Cells[1, width]];
                var values = range.Value2;
                var matrix = values as object[,];

                var blanks = 0;

                for (var c = 0; c < width; c++)
                {
                    var cell = matrix is null
                        ? values
                        : matrix[matrix.GetLowerBound(0), matrix.GetLowerBound(1) + c];

                    var text = ScalarOf(cell).Trim();

                    if (text.Length == 0)
                    {
                        blanks++;
                        if (blanks >= 2) break;

                        headers.Add("(空)");
                        continue;
                    }

                    blanks = 0;
                    headers.Add(text);
                }

                // 尾部那些占位空列没有意义，去掉
                while (headers.Count > 0 && headers[headers.Count - 1] == "(空)") headers.RemoveAt(headers.Count - 1);
            }
            catch (Exception ex)
            {
                Diag.Error("context:headers", ex);
            }

            return headers;
        }

        /// <summary>
        /// 当前选区（只在**是单元格区域**时返回）。选中图表/形状时 `Address` 会抛，
        /// 那属于"没有选区"而不是错误。
        /// </summary>
        private static SelectionInfo SafeSelection(dynamic app)
        {
            try
            {
                dynamic selection = app.Selection;
                if (selection is null) return null;

                var address = Str(selection.Address);
                if (address.Length == 0) return null;

                return new SelectionInfo
                {
                    Address = address.Replace("$", string.Empty),
                    Rows = Convert.ToInt32(selection.Rows.Count, CultureInfo.InvariantCulture),
                    Cols = Convert.ToInt32(selection.Columns.Count, CultureInfo.InvariantCulture),
                    Column = Convert.ToInt32(selection.Column, CultureInfo.InvariantCulture),
                };
            }
            catch (Exception)
            {
                return null;
            }
        }

        private sealed class SelectionInfo
        {
            internal string Address { get; set; }

            internal int Rows { get; set; }

            internal int Cols { get; set; }

            internal int Column { get; set; }
        }

        // ── select_range ───────────────────────────────────────

        private static ToolEnvelope SelectRange(SelectRangeArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic range = ExcelOps.RangeOf(args.Sheet, args.Address, out var sheetName);
            var address = Str(range.Address);

            // 先激活所在表再选中：别的工作表里 Select 会失败或静默不生效
            dynamic sheet = range.Worksheet;
            sheet.Activate();
            range.Select();

            // Goto 负责把视图滚过去；第二个参数 Scroll:=True
            app.Goto(range, true);

            return ToolEnvelope.Success(
                "select_range",
                new List<string> { "已选中 " + sheetName + "!" + address },
                new JsonObject
                {
                    ["sheet"] = sheetName,
                    ["address"] = address,
                });
        }

        // ── find_cells ─────────────────────────────────────────

        private static ToolEnvelope FindCells(FindCellsArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;
            var sheets = new List<dynamic>();

            if (!string.IsNullOrWhiteSpace(args.Sheet))
            {
                dynamic one = SheetOf(args.Sheet);
                if (one is null)
                {
                    return ToolEnvelope.Failure(
                        ErrorCodes.SheetNotFound,
                        "找不到工作表：" + args.Sheet,
                        "先调 list_sheets 看有哪些表");
                }

                sheets.Add(one);
            }
            else
            {
                foreach (dynamic sheet in app.Worksheets) sheets.Add(sheet);
            }

            // 类型精筛 / 规模探查（ADR-043）：读矩阵按值分类，不走 Excel 的 Find。
            // 这两种模式都不需要 query，规模探查更不许把单元格内容回给模型。
            if (args.EffectiveStats || args.EffectiveWhere is not null)
            {
                return ScanByType(sheets, args);
            }

            var hits = new List<JsonObject>();
            var scanned = 0;

            foreach (var sheet in sheets)
            {
                scanned++;
                if (hits.Count >= args.EffectiveMaxResults) break;

                var sheetName = Str(sheet.Name);

                if (args.EffectiveQueryType is "regex" or "errors")
                {
                    ScanByValue(sheet, sheetName, args, hits);
                }
                else
                {
                    ScanByFind(sheet, sheetName, args, hits);
                }
            }

            var lines = new List<string>();
            foreach (var hit in hits)
            {
                lines.Add(hit["sheet"] + "!" + hit["address"] + "  " + hit["value"]);
            }

            if (lines.Count == 0) lines.Add("没有找到「" + (args.Query ?? string.Empty) + "」（扫了 " + scanned + " 张表）");

            var detail = new JsonObject
            {
                ["matches"] = hits.Count,
                ["sheets_searched"] = scanned,
                ["truncated"] = hits.Count >= args.EffectiveMaxResults,
                ["items"] = ToJsonArray(hits),
            };

            return ToolEnvelope.Success("find_cells", lines, detail);
        }

        /// <summary>纯文本 / 整格相等：交给 Excel 的 Find，从 UsedRange 第一格开始转一圈。</summary>
        private static void ScanByFind(dynamic sheet, string sheetName, FindCellsArgs args, List<JsonObject> hits)
        {
            dynamic used;
            try
            {
                used = sheet.UsedRange;
            }
            catch (Exception)
            {
                return;
            }

            if (used is null) return;

            dynamic found;

            try
            {
                found = used.Find(
                    args.Query!,
                    used.Cells[1, 1],
                    XlValues,
                    args.EffectiveQueryType == "exact" ? XlWhole : XlPart,
                    XlByRows,
                    XlNext,
                    args.MatchCase ?? false,
                    false,
                    false);
            }
            catch (Exception)
            {
                return;
            }

            if (found is null) return;

            var seen = new HashSet<string>(StringComparer.Ordinal);

            while (found is not null && hits.Count < args.EffectiveMaxResults)
            {
                // Range.Address 默认给绝对引用（$C$1）。其他工具给的都是 C1 这种相对写法，
                // 这里统一去掉 $，否则模型会把两种写法当成两种东西。
                var address = Str(found.Address).Replace("$", string.Empty);
                if (!seen.Add(address)) break;

                hits.Add(Hit(sheetName, address, ScalarOf(found.Value2)));

                try
                {
                    found = used.FindNext(found);
                }
                catch (Exception)
                {
                    break;
                }
            }
        }

        /// <summary>正则 / 只看错误值：读成矩阵自己比。Find 不支持这两种。</summary>
        private static void ScanByValue(dynamic sheet, string sheetName, FindCellsArgs args, List<JsonObject> hits)
        {
            dynamic used;
            try
            {
                used = sheet.UsedRange;
            }
            catch (Exception)
            {
                return;
            }

            if (used is null) return;

            var rows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
            var cols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);

            // 正则扫全表代价高：超过这个规模就只扫前若干行，并在结果里说明
            var truncatedScan = rows * cols > MaxScanCells;
            if (truncatedScan) rows = Math.Max(1, MaxScanCells / Math.Max(1, cols));

            object values;
            try
            {
                values = used.Value2;
            }
            catch (Exception)
            {
                return;
            }

            var matrix = values as object[,];
            var firstRow = Convert.ToInt32(used.Row, CultureInfo.InvariantCulture);
            var firstCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture);

            Regex regex = null;
            if (args.EffectiveQueryType == "regex")
            {
                regex = new Regex(
                    args.Query!,
                    args.MatchCase ?? false ? RegexOptions.None : RegexOptions.IgnoreCase);
            }

            for (var r = 0; r < rows; r++)
            {
                if (hits.Count >= args.EffectiveMaxResults) break;

                for (var c = 0; c < cols; c++)
                {
                    if (hits.Count >= args.EffectiveMaxResults) break;

                    object cell = matrix is null ? null : matrix[matrix.GetLowerBound(0) + r, matrix.GetLowerBound(1) + c];
                    var text = ScalarOf(cell);

                    var match = args.EffectiveQueryType == "errors"
                        ? !string.IsNullOrEmpty(ErrorTextOf(cell))
                        : regex!.IsMatch(text);

                    if (!match) continue;

                    var address = ColumnName(firstCol - 1 + c) + (firstRow + r).ToString(CultureInfo.InvariantCulture);
                    hits.Add(Hit(sheetName, address, text));
                }
            }
        }

        /// <summary>
        /// <c>where</c> 类型精筛 / <c>stats</c> 规模探查（P2 / ADR-043）。
        ///
        /// 五类是**互斥**的，一格只归一类，所以 <c>counts</c> 五项之和 == <c>scanned_cells</c>；
        /// 优先级 error &gt; formula &gt; empty &gt; number &gt; text：
        /// 错误值在 Value2 里是负 int，公式格的值又常常是数字，不排序必然归错类。
        /// stats 模式**只回数量**，items 空、lines 里也不带任何单元格内容——
        /// 「这块有多大」不该把整片数据读进上下文。
        /// </summary>
        private static ToolEnvelope ScanByType(List<dynamic> sheets, FindCellsArgs args)
        {
            var where = args.EffectiveWhere;
            var stats = args.EffectiveStats;

            var counts = new JsonObject();
            foreach (var kind in FindCellsWhere.All) counts[kind] = 0;

            var hits = new List<JsonObject>();
            var scannedSheets = 0;
            var scannedCells = 0;
            var truncated = false;

            foreach (var sheet in sheets)
            {
                scannedSheets++;
                var sheetName = Str(sheet.Name);

                dynamic used;
                try
                {
                    used = sheet.UsedRange;
                }
                catch (Exception)
                {
                    continue;
                }

                if (used is null) continue;

                int usedRows, cols, firstRow, firstCol;
                try
                {
                    usedRows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
                    cols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);
                    firstRow = Convert.ToInt32(used.Row, CultureInfo.InvariantCulture);
                    firstCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture);
                }
                catch (Exception)
                {
                    continue;
                }

                var scanRows = usedRows;
                if ((long)usedRows * cols > MaxScanCells)
                {
                    truncated = true;
                    scanRows = Math.Max(1, MaxScanCells / Math.Max(1, cols));
                }

                object rawValues, rawFormulas;
                try
                {
                    rawValues = used.Value2;
                }
                catch (Exception)
                {
                    continue;
                }

                try
                {
                    rawFormulas = used.Formula;
                }
                catch (Exception)
                {
                    rawFormulas = null;
                }

                var values = AsMatrix(rawValues, usedRows, cols);
                var formulas = AsMatrix(rawFormulas, usedRows, cols);

                for (var r = 0; r < scanRows; r++)
                {
                    for (var c = 0; c < cols; c++)
                    {
                        scannedCells++;
                        object cell = CellAt(values, r + 1, c + 1);
                        var formulaText = Str(CellAt(formulas, r + 1, c + 1));
                        var kind = ClassifyCell(cell, formulaText);
                        counts[kind] = counts[kind]!.GetValue<int>() + 1;

                        if (stats || hits.Count >= args.EffectiveMaxResults) continue;
                        if (!string.Equals(kind, where, StringComparison.Ordinal)) continue;

                        var address = ColumnName(firstCol - 1 + c)
                            + (firstRow + r).ToString(CultureInfo.InvariantCulture);
                        hits.Add(Hit(sheetName, address, ScalarOf(cell)));
                    }
                }
            }

            var lines = new List<string>();
            if (stats)
            {
                lines.Add("扫了 " + scannedSheets + " 张表 / " + scannedCells
                    + " 个格子，各类数量见 detail.counts"
                    + (truncated ? "（区域过大，只扫了前若干行，truncated=true）" : string.Empty)
                    + "；stats 模式不返回单元格内容");
            }
            else
            {
                lines.Add("where=" + where + " 命中 " + hits.Count + " 个（扫了 " + scannedCells + " 个格子）"
                    + (truncated ? "，区域过大只扫了前若干行" : string.Empty));
                foreach (var hit in hits.Take(10))
                {
                    lines.Add(hit["sheet"] + "!" + hit["address"] + "  " + hit["value"]);
                }

                if (hits.Count > 10) lines.Add("· 还有 " + (hits.Count - 10) + " 个，见 detail.items");
            }

            var detail = new JsonObject
            {
                ["mode"] = stats ? "stats" : "where",
                ["where"] = where,
                ["matches"] = hits.Count,
                ["sheets_searched"] = scannedSheets,
                ["scanned_cells"] = scannedCells,
                ["truncated"] = truncated || (!stats && hits.Count >= args.EffectiveMaxResults),
                ["counts"] = counts,
                // 规模探查的核心判据：items 必须为空，一个格子内容都不回
                ["items"] = stats ? new JsonArray() : ToJsonArray(hits),
            };

            return ToolEnvelope.Success("find_cells", lines, detail);
        }

        private static string ClassifyCell(object value, string formulaText)
        {
            if (!string.IsNullOrEmpty(ErrorTextOf(value))) return "error";
            if (formulaText.StartsWith("=", StringComparison.Ordinal)) return "formula";
            if (value is null || value is DBNull) return "empty";
            if (value is bool) return "text";
            if (value is double or float or decimal or int or long or short or byte) return "number";

            return Str(value).Trim().Length == 0 ? "empty" : "text";
        }

        private static JsonObject Hit(string sheet, string address, string value) => new()
        {
            ["sheet"] = sheet,
            ["address"] = address,
            ["value"] = value,
        };

        /// <summary>
        /// 拼一块 0-based 矩阵用的小工具：空值一律给空串，公式错误值给 "#DIV/0!" 这种原文。
        /// </summary>
        private static string ScalarOf(object value)
        {
            if (value is null || value is DBNull) return string.Empty;

            // ErrorTextOf 对非错误值返回 null（不是空串），别直接取 Length
            var error = ErrorTextOf(value);
            if (!string.IsNullOrEmpty(error)) return error!;

            if (value is double d) return d.ToString("G15", CultureInfo.InvariantCulture);
            if (value is bool b) return b ? "TRUE" : "FALSE";

            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        // ── read_sheet_features ────────────────────────────────

        private static ToolEnvelope ReadSheetFeatures(ReadSheetFeaturesArgs args)
        {
            dynamic sheet = SheetOf(args.Sheet);
            if (sheet is null)
            {
                return ToolEnvelope.Failure(ErrorCodes.SheetNotFound, "找不到工作表：" + args.Sheet, "先调 list_sheets");
            }

            var sheetName = Str(sheet.Name);
            var lines = new List<string>();
            var detail = new JsonObject { ["sheet"] = sheetName };

            detail["freeze"] = FreezeLocation(sheet);
            detail["filter"] = FilterRange(sheet);

            // 条件格式：规则挂在 Range 上，`Cells.FormatConditions` 能一次列全
            var conditions = new JsonArray();
            try
            {
                var count = Convert.ToInt32(sheet.Cells.FormatConditions.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count && i <= 100; i++)
                {
                    dynamic rule = sheet.Cells.FormatConditions.Item(i);
                    conditions.Add(new JsonObject
                    {
                        ["applies_to"] = SafeStr(() => Str(rule.AppliesTo.Address)),
                        ["type"] = SafeInt(() => Convert.ToInt32(rule.Type, CultureInfo.InvariantCulture)),
                        ["formula1"] = SafeStr(() => Str(rule.Formula1)),
                    });
                }
            }
            catch (Exception ex)
            {
                Diag.Error("features:conditions", ex);
            }

            detail["conditional_formats"] = conditions;
            if (conditions.Count > 0) lines.Add("条件格式 " + conditions.Count + " 条");

            // 数据验证：SpecialCells 找带验证的格，没有就抛异常
            var validations = new JsonArray();
            try
            {
                dynamic cells = sheet.UsedRange.SpecialCells(XlCellTypeAllValidation);
                if (cells is not null)
                {
                    dynamic validation = cells.Validation;
                    validations.Add(new JsonObject
                    {
                        ["range"] = Str(cells.Address),
                        ["type"] = SafeInt(() => Convert.ToInt32(validation.Type, CultureInfo.InvariantCulture)),
                        ["operator"] = SafeInt(() => Convert.ToInt32(validation.Operator, CultureInfo.InvariantCulture)),
                        ["formula1"] = SafeStr(() => Str(validation.Formula1)),
                        ["formula2"] = SafeStr(() => Str(validation.Formula2)),
                        ["allow_blank"] = SafeBool(() => Convert.ToBoolean(validation.IgnoreBlank, CultureInfo.InvariantCulture)),
                        ["in_cell_dropdown"] = SafeBool(() => Convert.ToBoolean(validation.InCellDropdown, CultureInfo.InvariantCulture)),
                    });
                }
            }
            catch (Exception)
            {
                // 没有带验证的格时 SpecialCells 会抛，这不是错误
            }

            detail["validations"] = validations;
            if (validations.Count > 0) lines.Add("数据验证 " + validations.Count + " 处");

            // 定义的名称：全工作簿的
            var names = new JsonArray();
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic workbook = app.ActiveWorkbook;
                var nameCount = Convert.ToInt32(workbook.Names.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= nameCount && i <= 100; i++)
                {
                    dynamic name = workbook.Names.Item(i);
                    names.Add(new JsonObject
                    {
                        ["name"] = SafeStr(() => Str(name.Name)),
                        ["refers_to"] = SafeStr(() => Str(name.RefersTo)),
                    });
                }
            }
            catch (Exception ex)
            {
                Diag.Error("features:names", ex);
            }

            detail["defined_names"] = names;
            if (names.Count > 0) lines.Add("定义的名称 " + names.Count + " 个");

            // 隐藏的行列：只扫已用区域，整表扫没意义
            var hiddenRows = HiddenSpans(sheet, true);
            var hiddenCols = HiddenSpans(sheet, false);
            detail["hidden_rows"] = hiddenRows;
            detail["hidden_cols"] = hiddenCols;
            if (hiddenRows.Count > 0) lines.Add("隐藏行 " + hiddenRows.Count + " 段");
            if (hiddenCols.Count > 0) lines.Add("隐藏列 " + hiddenCols.Count + " 段");

            if (args.IncludeObjects ?? true)
            {
                var objects = new JsonArray();
                try
                {
                    var shapeCount = Convert.ToInt32(sheet.Shapes.Count, CultureInfo.InvariantCulture);
                    for (var i = 1; i <= shapeCount && i <= 50; i++)
                    {
                        dynamic shape = sheet.Shapes.Item(i);
                        objects.Add(new JsonObject
                        {
                            ["name"] = SafeStr(() => Str(shape.Name)),
                            ["type"] = SafeInt(() => Convert.ToInt32(shape.Type, CultureInfo.InvariantCulture)),
                        });
                    }

                    detail["shape_count"] = shapeCount;
                }
                catch (Exception ex)
                {
                    Diag.Error("features:shapes", ex);
                }

                detail["objects"] = objects;
                if (objects.Count > 0) lines.Add("图形/图片 " + objects.Count + " 个");
            }

            var pageSetup = new JsonObject
            {
                ["orientation"] = SafeInt(() => Convert.ToInt32(sheet.PageSetup.Orientation, CultureInfo.InvariantCulture)),
                ["paper_size"] = SafeInt(() => Convert.ToInt32(sheet.PageSetup.PaperSize, CultureInfo.InvariantCulture)),
                ["print_area"] = SafeStr(() => Str(sheet.PageSetup.PrintArea)),
            };
            detail["page_setup"] = pageSetup;

            if (lines.Count == 0) lines.Add(sheetName + " 上没有任何条件格式 / 验证 / 名称 / 隐藏行列 / 图形");

            return ToolEnvelope.Success("read_sheet_features", lines, detail);
        }

        /// <summary>
        /// 隐藏行/列的连续段。逐行读 <c>Rows[i].Hidden</c> 很慢，只扫已用区域的行列范围。
        /// </summary>
        private static JsonArray HiddenSpans(dynamic sheet, bool rows)
        {
            var spans = new JsonArray();

            try
            {
                dynamic used = sheet.UsedRange;
                var first = Convert.ToInt32(rows ? used.Row : used.Column, CultureInfo.InvariantCulture);
                var count = Convert.ToInt32(rows ? used.Rows.Count : used.Columns.Count, CultureInfo.InvariantCulture);

                var start = -1;
                var last = -1;

                for (var i = 0; i < count && i < 20000; i++)
                {
                    dynamic line = rows ? sheet.Rows[first + i] : sheet.Columns[first + i];
                    var hidden = Convert.ToBoolean(line.Hidden, CultureInfo.InvariantCulture);

                    if (hidden)
                    {
                        if (start < 0) start = first + i;
                        last = first + i;
                    }
                    else if (start >= 0)
                    {
                        spans.Add(new JsonObject { ["from"] = start, ["to"] = last });
                        start = -1;
                    }
                }

                if (start >= 0) spans.Add(new JsonObject { ["from"] = start, ["to"] = last });
            }
            catch (Exception ex)
            {
                Diag.Error("features:hidden", ex);
            }

            return spans;
        }

        // ── aggregate_range ────────────────────────────────────

        private static ToolEnvelope AggregateRange(AggregateRangeArgs args)
        {
            dynamic range = ExcelOps.RangeOf(null, args.Address, out var sheetName);
            var rows = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
            var cols = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

            object raw;
            try
            {
                raw = range.Value2;
            }
            catch (Exception ex)
            {
                return ToolEnvelope.Failure(ErrorCodes.Internal, "读不到区域的值：" + ex.Message, "确认区域存在且有内容");
            }

            var matrix = raw as object[,];
            var values = new object[rows, cols];

            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    values[r, c] = matrix is null
                        ? raw
                        : matrix[matrix.GetLowerBound(0) + r, matrix.GetLowerBound(1) + c];
                }
            }

            var detail = new JsonObject { ["sheet"] = sheetName, ["address"] = Str(range.Address) };
            var lines = new List<string>();

            if (args.GroupByColumn is null)
            {
                if (cols > 1)
                {
                    lines.Add("这块区域有 " + cols + " 列，下面按列分别统计（要给整列统计请把 address 收成一列）");
                }

                var perColumn = new JsonArray();

                for (var c = 0; c < cols; c++)
                {
                    var column = new List<object>(rows);
                    for (var r = 0; r < rows; r++) column.Add(values[r, c]);

                    var stats = Stats(column, args);
                    var label = ColumnName(Convert.ToInt32(range.Column, CultureInfo.InvariantCulture) - 1 + c);

                    var labelParts = new List<string>();
                    foreach (var pair in stats) labelParts.Add(pair.Key + "=" + pair.Value);
                    lines.Add(label + "： " + string.Join("  ", labelParts));

                    var item = new JsonObject { ["column"] = label };
                    foreach (var pair in stats) item[pair.Key] = pair.Value;

                    var top = TopOf(column, args.EffectiveTopValues);
                    if (top.Count > 0)
                    {
                        item["top"] = top;

                        var topShown = new List<string>();
                        foreach (var node in top) topShown.Add(node!["value"] + "(" + node["count"] + ")");
                        lines.Add("  " + label + " 最常见：" + string.Join("、", topShown));
                    }

                    perColumn.Add(item);
                }

                detail["columns"] = perColumn;
                return ToolEnvelope.Success("aggregate_range", lines, detail);
            }

            var group = args.GroupByColumn.Value;
            if (group > cols)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "group_by_column=" + group + " 超出区域列数 " + cols,
                    "它是相对区域第 1 列的 1-based 列号");
            }

            var groups = new Dictionary<string, List<object>>(StringComparer.Ordinal);
            var order = new List<string>();

            for (var r = 0; r < rows; r++)
            {
                var key = ScalarOf(values[r, group - 1]);
                if (!groups.TryGetValue(key, out var bucket))
                {
                    bucket = new List<object>();
                    groups[key] = bucket;
                    order.Add(key);
                }

                // 分组列自己不参与汇总
                for (var c = 0; c < cols; c++)
                {
                    if (c == group - 1) continue;
                    bucket.Add(values[r, c]);
                }
            }

            var head = new List<string> { "分组" };
            head.AddRange(args.EffectiveOps);
            lines.Add(string.Join("\t", head));

            var groupItems = new JsonArray();
            var shown = 0;

            foreach (var key in order)
            {
                if (shown >= args.EffectiveMaxGroups) break;

                var stats = Stats(groups[key], args);
                var row = new List<string> { key.Length == 0 ? "(空白)" : key };
                foreach (var op in args.EffectiveOps) row.Add(stats.TryGetValue(op, out var v) ? v : "-");
                lines.Add(string.Join("\t", row));

                var item = new JsonObject { ["group"] = key.Length == 0 ? "(空白)" : key };
                foreach (var op in args.EffectiveOps)
                {
                    item[op] = stats.TryGetValue(op, out var v) ? v : "-";
                }

                groupItems.Add(item);
                shown++;
            }

            detail["groups"] = groupItems;
            detail["group_count"] = order.Count;

            if (order.Count > shown) lines.Add("（共 " + order.Count + " 组，只列了前 " + shown + " 组）");

            return ToolEnvelope.Success("aggregate_range", lines, detail);
        }

        /// <summary>一组值的统计。返回顺序固定，免得每次输出顺序变来变去。</summary>
        private static Dictionary<string, string> Stats(List<object> values, AggregateRangeArgs args)
        {
            var numbers = new List<double>();
            var all = new List<string>();
            var distinct = new HashSet<string>(StringComparer.Ordinal);
            var nonEmpty = 0;

            foreach (var value in values)
            {
                if (value is null || value is DBNull) continue;

                var text = ScalarOf(value);
                if (text.Length == 0) continue;

                nonEmpty++;
                all.Add(text);
                distinct.Add(text);

                if (value is double d) numbers.Add(d);
                else if (value is int i) numbers.Add(i);
                else if (value is long l) numbers.Add(l);
                else if (value is decimal m) numbers.Add((double)m);
                else if (value is float f) numbers.Add(f);
            }

            var result = new Dictionary<string, string>(StringComparer.Ordinal);

            foreach (var op in args.EffectiveOps)
            {
                result[op] = op switch
                {
                    "sum" => numbers.Count == 0 ? "-" : Round(numbers.Sum()),
                    "avg" => numbers.Count == 0 ? "-" : Round(numbers.Average()),
                    "count" => numbers.Count.ToString(CultureInfo.InvariantCulture),
                    "counta" => nonEmpty.ToString(CultureInfo.InvariantCulture),
                    "min" => numbers.Count == 0 ? "-" : Round(numbers.Min()),
                    "max" => numbers.Count == 0 ? "-" : Round(numbers.Max()),
                    "median" => numbers.Count == 0 ? "-" : Round(Median(numbers)),
                    "distinct" => distinct.Count.ToString(CultureInfo.InvariantCulture),
                    "stdev" => numbers.Count < 2 ? "-" : Round(Stdev(numbers)),
                    _ => "-",
                };
            }

            return result;
        }

        /// <summary>
        /// 出现次数最多的值（降序）。回答"有哪些供应商 / 哪类最多"靠它——
        /// 让模型用 distinct 猜再逐类查，那是十几次读表换来的一个答案。
        /// </summary>
        private static JsonArray TopOf(List<object> values, int take)
        {
            var result = new JsonArray();
            if (take <= 0) return result;

            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            var order = new List<string>();

            foreach (var value in values)
            {
                var text = ScalarOf(value);
                if (text.Length == 0) continue;

                if (counts.TryGetValue(text, out var seen))
                {
                    counts[text] = seen + 1;
                }
                else
                {
                    counts[text] = 1;
                    order.Add(text);
                }
            }

            // 稳定排序：次数相同按首次出现顺序，结果不会每次跑都不一样
            var ranked = new List<KeyValuePair<string, int>>();
            foreach (var key in order) ranked.Add(new KeyValuePair<string, int>(key, counts[key]));
            ranked.Sort((a, b) => a.Value != b.Value ? b.Value.CompareTo(a.Value) : 0);

            for (var i = 0; i < ranked.Count && i < take; i++)
            {
                result.Add(new JsonObject { ["value"] = ranked[i].Key, ["count"] = ranked[i].Value });
            }

            return result;
        }

        /// <summary>四舍五入到 6 位有效数字：财务数字够看，又不会拖一长串浮点尾巴。</summary>
        private static string Round(double value) =>
            value.ToString("0.######", CultureInfo.InvariantCulture);

        private static double Median(List<double> numbers)
        {
            var sorted = new List<double>(numbers);
            sorted.Sort();

            var mid = sorted.Count / 2;
            return sorted.Count % 2 == 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
        }

        private static double Stdev(List<double> numbers)
        {
            var avg = numbers.Average();
            var sum = 0.0;

            foreach (var number in numbers) sum += (number - avg) * (number - avg);

            // 样本标准差（与 Excel 的 STDEV 同口径）
            return Math.Sqrt(sum / (numbers.Count - 1));
        }

        // ── read_formats ───────────────────────────────────────

        private static ToolEnvelope ReadFormats(ReadFormatsArgs args)
        {
            dynamic range = ExcelOps.RangeOf(null, args.Address, out var sheetName);
            var rows = Convert.ToInt32(range.Rows.Count, CultureInfo.InvariantCulture);
            var cols = Convert.ToInt32(range.Columns.Count, CultureInfo.InvariantCulture);

            if (rows * cols > args.EffectiveMaxCells)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "这块有 " + rows * cols + " 格，超过上限 " + args.EffectiveMaxCells,
                    "缩小 address，或者把 max_cells 调大（上限 1000）");
            }

            var firstRow = Convert.ToInt32(range.Row, CultureInfo.InvariantCulture);
            var firstCol = Convert.ToInt32(range.Column, CultureInfo.InvariantCulture);

            var items = new JsonArray();
            var lines = new List<string>();

            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    dynamic cell = range.Cells[r + 1, c + 1];
                    var format = CompactFormat(cell);

                    if (format.Count == 0) continue;

                    var address = ColumnName(firstCol - 1 + c) + (firstRow + r).ToString(CultureInfo.InvariantCulture);
                    var item = new JsonObject { ["address"] = address, ["format"] = format };
                    items.Add(item);

                    lines.Add(address + "  " + format.ToJsonString());
                }
            }

            if (lines.Count == 0) lines.Add("这块区域没有设过格式（全是默认样式）");

            return ToolEnvelope.Success(
                "read_formats",
                lines,
                new JsonObject { ["sheet"] = sheetName, ["formatted_cells"] = items.Count, ["items"] = items });
        }

        // ── 公式追踪 ───────────────────────────────────────────

        /// <summary>
        /// 上游（引用了谁）与下游（谁引用我）。
        ///
        /// 上游靠解析公式文本，下游只能扫全簿公式——Excel 的 <c>Dependents</c> 要求
        /// 目标必须先在界面上算过，脚本里靠不住，所以自己扫更稳。
        /// </summary>
        private static ToolEnvelope TraceFormula(object args, bool precedents)
        {
            var address = args is TracePrecedentsArgs p ? p.Address : ((TraceDependentsArgs)args).Address;
            var depth = args is TracePrecedentsArgs p2 ? p2.EffectiveDepth : 1;

            dynamic app = ExcelDnaUtil.Application;
            dynamic anchor = ExcelOps.RangeOf(null, address, out var anchorSheet);
            var anchorAddress = Str(anchor.Address);

            if (precedents)
            {
                return TracePrecedents(anchor, anchorSheet, anchorAddress, depth);
            }

            var scope = args is TraceDependentsArgs dependents && !string.IsNullOrWhiteSpace(dependents.Sheet)
                ? dependents.Sheet
                : null;
            var max = args is TraceDependentsArgs d2 ? d2.EffectiveMaxResults : 50;

            return TraceDependents(app, anchorSheet, anchorAddress, scope, max);
        }

        private static ToolEnvelope TracePrecedents(dynamic anchor, string sheetName, string address, int depth)
        {
            dynamic formula = anchor.Formula;

            if (formula is not string text || !text.StartsWith("=", StringComparison.Ordinal))
            {
                return ToolEnvelope.Success(
                    "trace_precedents",
                    new[] { sheetName + "!" + address + " 不是公式，没有上游引用" },
                    new JsonObject { ["sheet"] = sheetName, ["address"] = address, ["refs"] = new JsonArray() });
            }

            var refs = new JsonArray();
            var lines = new List<string>();

            foreach (var reference in ParseReferences(text, sheetName))
            {
                var item = new JsonObject { ["ref"] = reference.Address, ["sheet"] = reference.Sheet };

                try
                {
                    // 只在同一张表内取值：跨表引用要额外判断表是否存在
                    if (string.Equals(reference.Sheet, sheetName, StringComparison.Ordinal))
                    {
                        dynamic target = anchor.Worksheet.Range[reference.Address];
                        item["value"] = ScalarOf(target.Value2);
                    }
                }
                catch (Exception ex)
                {
                    item["error"] = ex.Message;
                }

                refs.Add(item);
                lines.Add(reference.Sheet + "!" + reference.Address
                    + (item["value"] is null ? string.Empty : "  = " + item["value"]));
            }

            if (lines.Count == 0) lines.Add("公式里没解析出引用（可能是常量运算）");

            return ToolEnvelope.Success(
                "trace_precedents",
                lines,
                new JsonObject
                {
                    ["sheet"] = sheetName,
                    ["address"] = address,
                    ["formula"] = text,
                    ["depth"] = depth,
                    ["refs"] = refs,
                });
        }

        private static ToolEnvelope TraceDependents(
            dynamic app, string targetSheet, string targetAddress, string sheetScope, int max)
        {
            dynamic anchor = SheetOf(targetSheet).Range[targetAddress];
            var row = Convert.ToInt32(anchor.Row, CultureInfo.InvariantCulture);
            var col = Convert.ToInt32(anchor.Column, CultureInfo.InvariantCulture);

            var hits = new JsonArray();
            var lines = new List<string>();

            var sheets = new List<dynamic>();
            if (sheetScope is null)
            {
                foreach (dynamic sheet in app.Worksheets) sheets.Add(sheet);
            }
            else
            {
                sheets.Add(SheetOf(sheetScope));
            }

            foreach (var sheet in sheets)
            {
                if (hits.Count >= max) break;

                var sheetName = Str(sheet.Name);
                dynamic used;

                try
                {
                    used = sheet.UsedRange;
                }
                catch (Exception)
                {
                    continue;
                }

                if (used is null) continue;

                var rows = Convert.ToInt32(used.Rows.Count, CultureInfo.InvariantCulture);
                var cols = Convert.ToInt32(used.Columns.Count, CultureInfo.InvariantCulture);

                // 只扫有公式的表：整表读值再判速度太差
                object formulas;
                try
                {
                    formulas = used.Formula;
                }
                catch (Exception)
                {
                    continue;
                }

                var matrix = formulas as object[,];
                if (matrix is null) continue;

                var firstRow = Convert.ToInt32(used.Row, CultureInfo.InvariantCulture);
                var firstCol = Convert.ToInt32(used.Column, CultureInfo.InvariantCulture);

                for (var r = 0; r < rows && hits.Count < max; r++)
                {
                    for (var c = 0; c < cols && hits.Count < max; c++)
                    {
                        var text = matrix[matrix.GetLowerBound(0) + r, matrix.GetLowerBound(1) + c] as string;
                        if (text is null || !text.StartsWith("=", StringComparison.Ordinal)) continue;

                        foreach (var reference in ParseReferences(text, sheetName))
                        {
                            if (!Covers(reference, targetSheet, row, col)) continue;

                            var cell = ColumnName(firstCol - 1 + c) + (firstRow + r).ToString(CultureInfo.InvariantCulture);
                            var item = new JsonObject
                            {
                                ["sheet"] = sheetName,
                                ["address"] = cell,
                                ["formula"] = text,
                                ["via"] = reference.Sheet + "!" + reference.Address,
                            };

                            hits.Add(item);
                            lines.Add(sheetName + "!" + cell + "  ← " + reference.Sheet + "!" + reference.Address);
                            break;
                        }
                    }
                }
            }

            if (lines.Count == 0)
            {
                lines.Add("没有任何公式引用 " + targetSheet + "!" + targetAddress);
            }

            return ToolEnvelope.Success(
                "trace_dependents",
                lines,
                new JsonObject
                {
                    ["sheet"] = targetSheet,
                    ["address"] = targetAddress,
                    ["count"] = hits.Count,
                    ["truncated"] = hits.Count >= max,
                    ["items"] = hits,
                });
        }

        private readonly struct RefRange
        {
            internal RefRange(string sheet, string address, int top, int left, int bottom, int right)
            {
                Sheet = sheet;
                Address = address;
                Top = top;
                Left = left;
                Bottom = bottom;
                Right = right;
            }

            internal string Sheet { get; }

            internal string Address { get; }

            internal int Top { get; }

            internal int Left { get; }

            internal int Bottom { get; }

            internal int Right { get; }
        }

        /// <summary>
        /// 从公式里抠出 A1 引用（支持 <c>Sheet1!A1:B2</c>、<c>$A$1</c>）。
        /// 只做"找出引用"这一件事，不求完整解析——够辨识影响面就行。
        /// </summary>
        private static List<RefRange> ParseReferences(string formula, string defaultSheet)
        {
            var result = new List<RefRange>();

            foreach (Match match in ReferencePattern.Matches(formula))
            {
                var sheet = match.Groups["sheet"].Success
                    ? match.Groups["sheet"].Value.Trim('\'')
                    : defaultSheet;

                var first = match.Groups["a"].Value;
                var second = match.Groups["b"].Success ? match.Groups["b"].Value : first;

                var top = 0;
                var left = 0;
                var bottom = 0;
                var right = 0;

                if (!TryParseCell(first, out var r1, out var c1)) continue;
                if (!TryParseCell(second, out var r2, out var c2)) continue;

                top = Math.Min(r1, r2);
                bottom = Math.Max(r1, r2);
                left = Math.Min(c1, c2);
                right = Math.Max(c1, c2);

                var shown = first.Equals(second, StringComparison.OrdinalIgnoreCase)
                    ? first
                    : first + ":" + second;

                result.Add(new RefRange(sheet, shown, top, left, bottom, right));
            }

            return result;
        }

        private static readonly Regex ReferencePattern = new(
            @"(?<sheet>(?:'[^']+'|[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]*)!)?"
            + @"(?<![A-Za-z0-9_$])(?<a>\$?[A-Za-z]{1,3}\$?\d+)(?::(?<b>\$?[A-Za-z]{1,3}\$?\d+))?(?![A-Za-z0-9_(])",
            RegexOptions.Compiled);

        private static bool TryParseCell(string text, out int row, out int col)
        {
            row = 0;
            col = 0;

            var match = Regex.Match(text, @"^\$?([A-Za-z]{1,3})\$?(\d+)$");
            if (!match.Success) return false;

            col = 0;
            foreach (var ch in match.Groups[1].Value.ToUpperInvariant())
            {
                col = col * 26 + (ch - 'A' + 1);
            }

            return int.TryParse(match.Groups[2].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out row);
        }

        private static bool Covers(RefRange reference, string targetSheet, int row, int col) =>
            string.Equals(reference.Sheet, targetSheet, StringComparison.OrdinalIgnoreCase)
            && row >= reference.Top && row <= reference.Bottom
            && col >= reference.Left && col <= reference.Right;

        // ── 小工具 ─────────────────────────────────────────────

        private static string SafeStr(Func<string> read)
        {
            try
            {
                return read();
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }

        private static int? SafeInt(Func<int> read)
        {
            try
            {
                return read();
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static bool? SafeBool(Func<bool> read)
        {
            try
            {
                return read();
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static JsonArray ToJsonArray(List<JsonObject> items)
        {
            var array = new JsonArray();
            foreach (var item in items) array.Add(item);
            return array;
        }

        // ── 便捷写工具：等价于一条 apply_ops ──────────────────
        //
        // 这三个工具在契约里一直宣称存在（模型看得到），但 Excel 宿主原来没有分支，
        // 调下去会得到"这个宿主还没实现"——模型看到能调却调不动，比没有更糟。
        // 这里统一折成一条 op 走 apply_ops 的同一条路径，默认值/预演/覆盖确认全都一致。

        private static ToolEnvelope WriteRange(WriteRangeArgs args) => ExcelOps.Apply(new ApplyOpsArgs
        {
            Ops =
            [
                new OpItem
                {
                    Op = "set_values",
                    Sheet = args.Sheet,
                    Address = args.Address,
                    Values = args.Values,
                },
            ],
            DryRun = args.DryRun,
        });

        private static ToolEnvelope SetFormula(SetFormulaArgs args) => ExcelOps.Apply(new ApplyOpsArgs
        {
            Ops =
            [
                new OpItem
                {
                    Op = "set_formulas",
                    Sheet = args.Sheet,
                    Address = args.Address,
                    Formulas = args.Formulas,
                },
            ],
            DryRun = args.DryRun,
        });

        private static ToolEnvelope ClearRange(ClearRangeArgs args) => ExcelOps.Apply(new ApplyOpsArgs
        {
            Ops =
            [
                new OpItem
                {
                    Op = "clear",
                    Sheet = args.Sheet,
                    Address = args.Address,
                    What = args.What,
                },
            ],
            DryRun = args.DryRun,
        });

        /// <summary>
        /// 导出 PDF。COM 的 <c>ExportAsFixedFormat</c> 一行就够——比 Office.js 那套
        /// 分片回传简单一个数量级（ADR-024 换 COM 的直接收益之一）。
        /// </summary>
        private static ToolEnvelope ExportPdf(ExportPdfArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic book = app.ActiveWorkbook;

            if (book is null)
            {
                return ToolEnvelope.Failure(ErrorCodes.Internal, "没有打开的工作簿", "先打开一个工作簿");
            }

            var directory = Path.Combine(AppPaths.DataDir, "exports");
            Directory.CreateDirectory(directory);

            var fileName = args.FileName;
            if (string.IsNullOrWhiteSpace(fileName))
            {
                var stem = Path.GetFileNameWithoutExtension(Str(book.Name));
                fileName = stem + "-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + ".pdf";
            }

            var path = Path.Combine(directory, fileName);

            // xlTypePDF = 0
            book.ExportAsFixedFormat(0, path);

            return ToolEnvelope.Success(
                "export_pdf",
                new List<string> { "已导出 " + path },
                new JsonObject { ["path"] = path, ["bytes"] = new FileInfo(path).Length });
        }

        /// <summary>
        /// 把一张表单独导出。用 `Copy()` 造一个只含这张表的新工作簿再另存——
        /// **不能直接 SaveAs 当前工作簿**，那会把用户正在编辑的文件改名存走。
        /// </summary>
        private static ToolEnvelope ExportSheet(ExportSheetArgs args)
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic source = SheetOf(args.Sheet);

            if (source is null)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.SheetNotFound, "找不到工作表：" + args.Sheet, "先调 list_sheets");
            }

            var isCsv = args.EffectiveFormat == "csv";
            var ext = isCsv ? ".csv" : ".xlsx";

            var directory = Path.Combine(AppPaths.DataDir, "exports");
            Directory.CreateDirectory(directory);

            var fileName = args.FileName;
            if (string.IsNullOrWhiteSpace(fileName)) fileName = Str(source.Name) + ext;
            else if (!fileName.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) fileName += ext;

            var path = Path.Combine(directory, fileName);

            var previous = true;

            try
            {
                previous = Convert.ToBoolean(app.DisplayAlerts, CultureInfo.InvariantCulture);
                app.DisplayAlerts = false;

                source.Copy();                     // 新工作簿里只有这一张表
                dynamic book = app.ActiveWorkbook;

                // xlOpenXMLWorkbook = 51，xlCSV = 6
                book.SaveAs(path, isCsv ? 6 : 51);
                book.Close(false);
            }
            finally
            {
                app.DisplayAlerts = previous;
            }

            return ToolEnvelope.Success(
                "export_sheet",
                new List<string> { "已导出 " + path },
                new JsonObject { ["path"] = path, ["format"] = args.EffectiveFormat, ["bytes"] = new FileInfo(path).Length });
        }

        // ── 跳到指定位置（sheetnav 链接 / OA_PANE("goto:…")） ──

        /// <summary>
        /// 跳到某个地址并选中它。**这是"用户点了才跳"的那条路**，和 <c>select_range</c> 的区别是
        /// 谁在什么时候触发：这个由用户点击（或 UDF）驱动，模型不会自己抢走选区。
        ///
        /// 地址解析复用 <see cref="ExcelOps.RangeOf"/>，所以 <c>Sheet1!B2:D9</c>、
        /// <c>'My Sheet'!B2</c> 这些写法都能认。
        /// </summary>
        internal static string NavigateTo(string address)
        {
            if (string.IsNullOrWhiteSpace(address)) return "empty";

            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic range = ExcelOps.RangeOf(null, address, out var sheetName);

                range.Worksheet.Activate();
                range.Select();
                app.Goto(range, true);      // 第二个参数 Scroll:=True

                return "ok:" + sheetName + "!" + Str(range.Address).Replace("$", string.Empty);
            }
            catch (Exception ex)
            {
                Diag.Error("navigate", ex);
                return "ERR:" + ex.Message;
            }
        }

        // ── load_guide ─────────────────────────────────────────
        /// <summary>
        /// 指南正文直接放进 plan（模型读 plan），detail 里只留"加载了哪几份"。
        /// 正文再往 detail 里抄一份纯属浪费上下文。
        /// </summary>
        private static ToolEnvelope LoadGuide(LoadGuideArgs args) =>
            GuideCatalog.LoadForTool(args.Guides, ToolHosts.Excel);
    }
}
