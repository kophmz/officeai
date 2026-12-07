using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// <c>check_workbook</c> 的两条**工作簿级**规则（P2 / ADR-043）。
    ///
    /// 它们不属于任何一张表：<c>Names</c> 挂在工作簿上，图表则挂在
    /// <c>sheet.ChartObjects()</c> 或独立的 <c>wb.Charts</c> 里。塞进
    /// <c>CheckOneSheet</c> 的逐表循环会把一个名称重复报 N 遍。
    ///
    /// COM 行为由 <c>probe/excel-com/out/probe_links_com*.py</c> 验过：
    /// - 删掉被引用的表后 <c>Name.RefersTo</c> 变成 <c>=#REF!$A$1</c>；
    ///   而直接写 <c>='不存在的表'!$B$2</c> Excel **会接受**（RefersTo 原样保留），
    ///   所以「含 #REF!」和「表名不在 Worksheets 里」两种脏都得查。
    /// - <c>SeriesCollection(i).Formula</c> 形如 <c>=SERIES(,,数据!$A$1:$A$5,1)</c>；
    ///   数据扩到 A10 而源停在 A5 就是「图表少画了后面几行」。
    /// - <c>ChartObjects()</c> 是工作表上的嵌入图表，<c>wb.Charts</c> 是独立图表工作表，两处都要扫。
    /// </summary>
    internal static partial class ExcelTools
    {
        private const int MaxNamesChecked = 300;
        private const int MaxChartsChecked = 100;
        private const int XlUp = -4162;

        /// <summary>定义名称里 <c>数据!</c> / <c>'带 空格'!</c> 的表名前缀。</summary>
        private static readonly Regex DefinedNameSheetRef = new(
            @"(?:'([^']+)'|([^!,=\s]+))!", RegexOptions.Compiled);

        /// <summary>SERIES 公式里的 <c>数据!$A$1:$A$5</c>。含路径/方括号的是外部簿引用，跳过。</summary>
        private static readonly Regex SeriesRange = new(
            @"(?:'([^']+)'|([\w\u4e00-\u9fff]+))!\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)",
            RegexOptions.Compiled);

        private static readonly char[] PathMarkers = ['[', ']', '\\', '/', ':'];

        private static void AddWorkbookIssues(JsonArray errors, List<dynamic> targets)
        {
            var raw = ActiveWorkbook();
            if (raw is null) return;
            dynamic wb = raw;

            AddBrokenNames(errors, wb);
            AddChartRangeIssues(errors, wb, targets);
        }

        private static HashSet<string> SheetNamesOf(dynamic wb)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                dynamic sheets = wb.Worksheets;
                var count = Convert.ToInt32(sheets.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count; i++) names.Add(Str(sheets.Item(i).Name));
            }
            catch (Exception)
            {
                // 读不到表名就整条规则不报：宁可漏，也不能把每个名称都判成"指向不存在的表"
            }

            return names;
        }

        private static void AddBrokenNames(JsonArray errors, dynamic wb)
        {
            dynamic names;
            int count;
            try
            {
                names = wb.Names;
                count = Convert.ToInt32(names.Count, CultureInfo.InvariantCulture);
            }
            catch (Exception)
            {
                return;
            }

            var sheetNames = SheetNamesOf(wb);
            if (sheetNames.Count == 0) return;

            for (var i = 1; i <= count && i <= MaxNamesChecked; i++)
            {
                string nameText;
                string refers;
                try
                {
                    dynamic name = names.Item(i);
                    nameText = Str(name.Name);
                    refers = Str(name.RefersTo);
                }
                catch (Exception)
                {
                    continue;
                }

                if (string.IsNullOrWhiteSpace(refers)) continue;

                var reason = BrokenNameReason(refers, sheetNames);
                if (reason is null) continue;

                errors.Add(new JsonObject
                {
                    ["rule"] = "broken_defined_name",
                    ["sheet"] = null,
                    ["scope"] = "workbook",
                    ["address"] = nameText,
                    ["text"] = refers,
                    ["message"] = "定义名称「" + nameText + "」" + reason + "：" + refers,
                });
            }
        }

        private static string BrokenNameReason(string refers, HashSet<string> sheetNames)
        {
            if (refers.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "引用的工作表已经不存在（#REF!）";
            }

            foreach (Match match in DefinedNameSheetRef.Matches(refers))
            {
                var target = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;
                if (target.IndexOfAny(PathMarkers) >= 0) continue;   // '[外簿.xlsx]Sheet1' 不是本簿的缺表
                if (!sheetNames.Contains(target)) return "指向了不存在的工作表「" + target + "」";
            }

            return null;
        }

        private static void AddChartRangeIssues(JsonArray errors, dynamic wb, List<dynamic> targets)
        {
            foreach (var sheet in targets)
            {
                dynamic objects;
                int count;
                try
                {
                    objects = sheet.ChartObjects();
                    count = Convert.ToInt32(objects.Count, CultureInfo.InvariantCulture);
                }
                catch (Exception)
                {
                    continue;
                }

                for (var i = 1; i <= count && i <= MaxChartsChecked; i++)
                {
                    try
                    {
                        CheckChartRanges(errors, objects.Item(i).Chart, Str(sheet.Name), wb);
                    }
                    catch (Exception)
                    {
                        // 单个图表读不出来不该让整次 check 失败
                    }
                }
            }

            // 独立图表工作表：wb.Charts，和嵌入图表是两个集合
            try
            {
                dynamic charts = wb.Charts;
                var count = Convert.ToInt32(charts.Count, CultureInfo.InvariantCulture);
                for (var i = 1; i <= count && i <= MaxChartsChecked; i++)
                {
                    CheckChartRanges(errors, charts.Item(i), Str(charts.Item(i).Name), wb);
                }
            }
            catch (Exception)
            {
                // 没有图表工作表或读不出来，都不是错误
            }
        }

        private static void CheckChartRanges(JsonArray errors, dynamic chart, string chartName, dynamic wb)
        {
            dynamic series;
            int count;
            try
            {
                series = chart.SeriesCollection();
                count = Convert.ToInt32(series.Count, CultureInfo.InvariantCulture);
            }
            catch (Exception)
            {
                return;
            }

            var seen = new HashSet<string>(StringComparer.Ordinal);

            for (var i = 1; i <= count; i++)
            {
                string formula;
                try
                {
                    formula = Str(series.Item(i).Formula);
                }
                catch (Exception)
                {
                    continue;
                }

                foreach (Match match in SeriesRange.Matches(formula))
                {
                    var target = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;
                    if (target.IndexOfAny(PathMarkers) >= 0) continue;

                    var column = match.Groups[3].Value;
                    var columnIndex = ColumnIndexOf(column);
                    if (columnIndex <= 0) continue;
                    if (!int.TryParse(match.Groups[6].Value, out var sourceLastRow)) continue;

                    object sheet;
                    try
                    {
                        sheet = wb.Worksheets.Item(target);
                    }
                    catch (Exception)
                    {
                        continue;   // 源表都没了，属于缺表引用，不在这里重复报
                    }

                    int dataLastRow;
                    try
                    {
                        dynamic refSheet = sheet;
                        dynamic last = refSheet.Cells[refSheet.Rows.Count, columnIndex].End(XlUp);
                        dataLastRow = Convert.ToInt32(last.Row, CultureInfo.InvariantCulture);
                    }
                    catch (Exception)
                    {
                        continue;
                    }

                    if (sourceLastRow >= dataLastRow) continue;

                    var address = column + match.Groups[4].Value + ":" + column + sourceLastRow;
                    if (!seen.Add(chartName + "|" + target + "|" + address)) continue;

                    errors.Add(new JsonObject
                    {
                        ["rule"] = "chart_range_off_data",
                        ["sheet"] = chartName,
                        ["address"] = address,
                        ["text"] = formula,
                        ["message"] = "图表「" + chartName + "」第 " + i + " 个系列只画到 "
                            + target + "!" + address + "，而这一列的数据已经到第 " + dataLastRow
                            + " 行，后面 " + (dataLastRow - sourceLastRow) + " 行没进图里",
                        ["data_last_row"] = dataLastRow,
                        ["series_index"] = i,
                    });
                }
            }
        }

        private static int ColumnIndexOf(string letters)
        {
            var n = 0;
            foreach (var ch in letters.ToUpperInvariant())
            {
                if (ch < 'A' || ch > 'Z') return 0;
                n = n * 26 + (ch - 'A' + 1);
            }

            return n;
        }
    }
}
