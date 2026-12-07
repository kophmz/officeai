using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json.Nodes;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// 其余 op：行列可见性与行高、工作表增删移隐保护、筛选条件、表格行、数据验证、批注、
    /// 超链接、定义名称、页面设置、图表编辑/删除、迷你图、形状、透视刷新。
    ///
    /// 这些能力宿主原生都有（用户点两下就能做），做进 op 的理由只有两个：
    /// ① 它们经常和"改数据"同批发生（建完汇总表顺手设个打印区域）；
    /// ② 让模型能**清理自己造成的东西**——没有 clear_filter，它就会把用户的筛选留着。
    ///
    /// 定位对象的规则统一：`address` 优先当"对象名"，不是名字就当地址找锚点（图表的 TopLeftCell）。
    /// </summary>
    internal static partial class ExcelOps
    {
        // 只用到这些 COM 常量，名字写清楚
        private const int XlValidateWholeNumber = 1;
        private const int XlValidateDecimal = 2;
        private const int XlValidateList = 3;
        private const int XlValidateDate = 4;
        private const int XlValidateTextLength = 6;
        private const int XlValidAlertStop = 1;
        private const int XlBetween = 1;
        private const int XlNotBetween = 2;
        private const int XlEqual = 3;
        private const int XlNotEqual = 4;
        private const int XlGreater = 5;
        private const int XlLess = 6;
        private const int XlGreaterEqual = 7;
        private const int XlLessEqual = 8;
        private const int XlAnd = 1;
        private const int XlOr = 2;
        private const int XlSparkLine = 1;
        private const int MsoShapeRectangle = 1;

        // ── 规划 ───────────────────────────────────────────────

        private static void PlanMisc(OpPlan plan, OpItem op, string at)
        {
            switch (op.Op)
            {
                case "set_row_height":
                    if (op.Height is null or <= 0)
                    {
                        Fail(plan, ErrorCodes.InvalidArgs, at + "：height 必填且要大于 0", "行高单位是磅，如 18");
                        return;
                    }

                    plan.Text = "第 " + (op.At ?? 1) + " 行起 " + (op.Count ?? 1) + " 行 ← 行高 " + op.Height;
                    return;

                case "set_rows_hidden":
                case "set_cols_hidden":
                    {
                        if (op.At is null or < 1)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs, at + "：at 必填（1-based 起始行/列）", null);
                            return;
                        }

                        var hidden = op.Hidden ?? true;
                        plan.Text = (op.Op == "set_rows_hidden" ? "第 " + op.At + " 行起 " : "第 " + op.At + " 列起 ")
                            + (op.Count ?? 1) + " 个 ← " + (hidden ? "隐藏" : "显示");
                        return;
                    }

                case "delete_sheet":
                    {
                        dynamic sheet = SheetOf(op.Sheet);
                        if (sheet is null)
                        {
                            Fail(plan, ErrorCodes.SheetNotFound, at + "：找不到工作表 " + op.Sheet, "先调 list_sheets");
                            return;
                        }

                        var count = Convert.ToInt32(App.Worksheets.Count, CultureInfo.InvariantCulture);
                        if (count <= 1)
                        {
                            Fail(plan, ErrorCodes.Unsupported, at + "：只剩一张表了，删掉工作簿就没有表了", null);
                            return;
                        }

                        // 销毁类：整张表连同数据一起没了，且 journal 只记"被改到的格子"，
                        // 表没了之后没有可回写的地址。这类必须问人（覆盖内容才不问）。
                        plan.NeedsConfirm = true;
                        plan.Text = "删除工作表 " + Str(sheet.Name) + "（表里的数据一起没了）";
                        return;
                    }

                case "move_sheet":
                    plan.Text = "移动工作表 " + (op.Sheet ?? op.Name) + " → " + (op.Position ?? "最后");
                    return;

                case "set_sheet_hidden":
                    plan.Text = (op.Hidden ?? true ? "隐藏" : "显示") + "工作表 " + op.Sheet;
                    return;

                case "protect_sheet":
                    plan.Text = "保护工作表 " + op.Sheet + (string.IsNullOrEmpty(op.Password) ? "（无密码）" : "（有密码）");
                    return;

                case "clear_filter":
                    plan.Text = "清除 " + (op.Sheet is null ? "活动表" : op.Sheet) + " 上的筛选";
                    return;

                case "set_filter_criteria":
                    {
                        if (op.Filter is not JsonObject filter)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs, at + "：filter 必须是对象",
                                "如 {\"column\":3,\"criterion1\":\">100\"}");
                            return;
                        }

                        plan.Text = "改筛选条件 → 第 " + filter["column"] + " 列 " + filter["criterion1"];
                        return;
                    }

                case "clear_conditional_formats":
                    plan.Text = ExcelTools.Str(ResolveRange(op, out _).Address) + " ← 清除条件格式";
                    return;

                case "add_table_row":
                case "delete_table_row":
                case "delete_table":
                    {
                        var name = TableNameOf(op);
                        if (name is null)
                        {
                            Fail(plan, ErrorCodes.InvalidArgs, at + "：找不到表格对象",
                                "用 table 指定表格名，或把 address 指到表格里的格子");
                            return;
                        }

                        plan.Text = op.Op switch
                        {
                            "add_table_row" => "表格 " + name + " ← 加一行",
                            "delete_table_row" => "表格 " + name + " ← 删最后一行",
                            _ => "删除表格对象 " + name + "（数据保留，只去掉表格样式与筛选）",
                        };

                        // 销毁类：删行会把整行内容挤掉，journal 没有这一行的快照，撤不回来。
                        // delete_table 只去样式与筛选、数据保留，所以不算。
                        if (op.Op == "delete_table_row") plan.NeedsConfirm = true;
                        return;
                    }

                case "set_data_validation":
                    if (op.Validation is not JsonObject)
                    {
                        Fail(plan, ErrorCodes.InvalidArgs, at + "：validation 必须是对象",
                            "如 {\"kind\":\"list\",\"formula1\":\"甲,乙,丙\"}");
                        return;
                    }

                    plan.Text = ExcelTools.Str(ResolveRange(op, out _).Address) + " ← 加数据验证";
                    return;

                case "set_note":
                    plan.Text = ExcelTools.Str(ResolveRange(op, out _).Address)
                        + (string.IsNullOrEmpty(op.Text) ? " ← 删除批注" : " ← 批注「" + op.Text + "」");
                    return;

                case "set_hyperlink":
                    if (string.IsNullOrWhiteSpace(op.Url))
                    {
                        Fail(plan, ErrorCodes.InvalidArgs, at + "：url 必填", null);
                        return;
                    }

                    plan.Text = ExcelTools.Str(ResolveRange(op, out _).Address) + " ← 链接到 " + op.Url;
                    return;

                case "add_defined_name":
                    if (string.IsNullOrWhiteSpace(op.Name) || string.IsNullOrWhiteSpace(op.RefersTo))
                    {
                        Fail(plan, ErrorCodes.InvalidArgs, at + "：name 和 refers_to 都必填",
                            "如 {\"op\":\"add_defined_name\",\"name\":\"单价\",\"refers_to\":\"=参数!$B$2\"}");
                        return;
                    }

                    plan.Text = "定义名称 " + op.Name + " = " + op.RefersTo;
                    return;

                case "delete_defined_name":
                    plan.Text = "删除定义名称 " + op.Name;
                    return;

                case "set_page_setup":
                    plan.Text = (op.Sheet is null ? "活动表" : op.Sheet) + " ← 改打印设置";
                    return;

                case "edit_chart":
                case "delete_visual":
                    plan.Text = (op.Op == "edit_chart" ? "改图表 " : "删除图表/图形 ") + (op.Address ?? op.Name);
                    return;

                case "add_sparkline":
                    if (string.IsNullOrWhiteSpace(op.Source) || string.IsNullOrWhiteSpace(op.Target))
                    {
                        Fail(plan, ErrorCodes.InvalidArgs, at + "：source（数据区）和 target（放哪一格）都必填", null);
                        return;
                    }

                    plan.Text = "迷你图 " + op.Source + " → " + op.Target;
                    return;

                case "add_shape":
                    plan.Text = "加形状" + (string.IsNullOrEmpty(op.Text) ? string.Empty : "「" + op.Text + "」");
                    return;

                case "refresh_pivot":
                    plan.Text = "刷新透视表" + (string.IsNullOrEmpty(op.Name) ? "（该表全部）" : " " + op.Name);
                    return;

                default:
                    Fail(plan, ErrorCodes.Unsupported, at + "：未实现", null);
                    return;
            }
        }

        // ── 执行 ───────────────────────────────────────────────

        private static void ExecuteMisc(OpItem op)
        {
            switch (op.Op)
            {
                case "set_row_height":
                    {
                        dynamic rows = SheetOf(op.Sheet).Rows;
                        var at = op.At ?? 1;
                        rows = rows.Range[rows.Item(at), rows.Item(at + (op.Count ?? 1) - 1)];
                        rows.RowHeight = op.Height;
                        return;
                    }

                case "set_rows_hidden":
                case "set_cols_hidden":
                    {
                        dynamic sheet = SheetOf(op.Sheet);
                        var at = op.At ?? 1;
                        var end = at + (op.Count ?? 1) - 1;
                        var hide = op.Hidden ?? true;

                        if (op.Op == "set_rows_hidden")
                        {
                            dynamic rows = sheet.Rows;
                            rows.Range[rows.Item(at), rows.Item(end)].Hidden = hide;
                        }
                        else
                        {
                            dynamic cols = sheet.Columns;
                            cols.Range[cols.Item(at), cols.Item(end)].Hidden = hide;
                        }

                        return;
                    }

                case "delete_sheet":
                    {
                        dynamic app = ExcelDnaUtil.Application;
                        var previous = true;

                        try
                        {
                            previous = Convert.ToBoolean(app.DisplayAlerts, CultureInfo.InvariantCulture);
                            app.DisplayAlerts = false;
                            SheetOf(op.Sheet).Delete();
                        }
                        finally
                        {
                            app.DisplayAlerts = previous;
                        }

                        return;
                    }

                case "move_sheet":
                    MoveSheet(op);
                    return;

                case "set_sheet_hidden":
                    {
                        // xlSheetVisible = -1, xlSheetHidden = 0
                        SheetOf(op.Sheet).Visible = (op.Hidden ?? true) ? 0 : -1;
                        return;
                    }

                case "protect_sheet":
                    {
                        dynamic sheet = SheetOf(op.Sheet);
                        if (string.IsNullOrEmpty(op.Password)) sheet.Protect();
                        else sheet.Protect(op.Password);
                        return;
                    }

                case "clear_filter":
                    {
                        dynamic sheet = SheetOf(op.Sheet);
                        if (Convert.ToBoolean(sheet.AutoFilterMode, CultureInfo.InvariantCulture))
                        {
                            sheet.AutoFilterMode = false;
                        }

                        return;
                    }

                case "set_filter_criteria":
                    ApplyFilterCriteria(op);
                    return;

                case "clear_conditional_formats":
                    ResolveRange(op, out _).FormatConditions.Delete();
                    return;

                case "add_table_row":
                    TableOf(op).ListRows.Add();
                    return;

                case "delete_table_row":
                    {
                        dynamic table = TableOf(op);
                        var count = Convert.ToInt32(table.ListRows.Count, CultureInfo.InvariantCulture);
                        if (count > 0) table.ListRows.Item(count).Delete();
                        return;
                    }

                case "delete_table":
                    TableOf(op).Unlist();
                    return;

                case "set_data_validation":
                    ApplyValidation(op);
                    return;

                case "set_note":
                    {
                        dynamic range = ResolveRange(op, out _);
                        range.ClearNotes();

                        if (!string.IsNullOrEmpty(op.Text)) range.AddComment(op.Text);
                        return;
                    }

                case "set_hyperlink":
                    {
                        dynamic range = ResolveRange(op, out _);
                        range.Hyperlinks.Delete();

                        // 位置参数：Anchor, Address, SubAddress, ScreenTip, TextToDisplay
                        range.Hyperlinks.Add(range, op.Url, Type.Missing, Type.Missing, op.Text ?? op.Url);
                        return;
                    }

                case "add_defined_name":
                    {
                        dynamic app = ExcelDnaUtil.Application;
                        dynamic workbook = app.ActiveWorkbook;

                        // 同名已存在就先删，否则 Add 会抛
                        try
                        {
                            workbook.Names.Item(op.Name).Delete();
                        }
                        catch (Exception)
                        {
                            // 不存在，继续
                        }

                        workbook.Names.Add(op.Name, op.RefersTo);
                        return;
                    }

                case "delete_defined_name":
                    {
                        dynamic app = ExcelDnaUtil.Application;
                        dynamic workbook = app.ActiveWorkbook;
                        workbook.Names.Item(op.Name).Delete();
                        return;
                    }

                case "set_page_setup":
                    ApplyPageSetup(op);
                    return;

                case "edit_chart":
                    EditChart(op);
                    return;

                case "delete_visual":
                    FindChartObject(op).Delete();
                    return;

                case "add_sparkline":
                    {
                        dynamic target = RangeOf(op.Sheet, op.Target, out _);
                        dynamic source = RangeOf(op.SourceSheet ?? op.Sheet, op.Source, out _);

                        // 位置参数：Type, SourceData
                        target.SparklineGroups.Add(XlSparkLine, source);
                        return;
                    }

                case "add_shape":
                    {
                        dynamic sheet = SheetOf(op.Sheet);
                        dynamic anchor = string.IsNullOrWhiteSpace(op.Target)
                            ? App.Selection
                            : RangeOf(op.Sheet, op.Target, out _);

                        dynamic left = anchor.Left;
                        dynamic top = anchor.Top;

                        dynamic shape = sheet.Shapes.AddShape(
                            MsoShapeRectangle, left, top, 160, 40);

                        if (!string.IsNullOrEmpty(op.Text)) shape.TextFrame.Characters().Text = op.Text;
                        return;
                    }

                case "refresh_pivot":
                    RefreshPivot(op);
                    return;
            }
        }

        // ── 各 op 的实现细节 ───────────────────────────────────

        private static void MoveSheet(OpItem op)
        {
            dynamic sheet = SheetOf(op.Sheet ?? op.Name);
            var position = (op.Position ?? "end").Trim();

            if (position.StartsWith("before:", StringComparison.OrdinalIgnoreCase))
            {
                sheet.Move(SheetOf(position.Substring(7).Trim()));
            }
            else if (position.StartsWith("after:", StringComparison.OrdinalIgnoreCase))
            {
                sheet.Move(Type.Missing, SheetOf(position.Substring(6).Trim()));
            }
            else if (position == "start" || position == "first")
            {
                dynamic app = ExcelDnaUtil.Application;
                sheet.Move(app.Worksheets.Item(1));
            }
            else
            {
                // 不传参数就是移到最后
                sheet.Move();
            }
        }

        /// <summary>改已有筛选的条件。<c>AutoFilter</c> 的 Field 是**区域内**的 1-based 列号。</summary>
        private static void ApplyFilterCriteria(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            dynamic filter = op.Filter;

            var column = Convert.ToInt32(filter["column"], CultureInfo.InvariantCulture);
            var criterion1 = filter["criterion1"]?.ToString() ?? string.Empty;
            var criterion2 = filter["criterion2"]?.ToString();
            var combine = filter["operator"]?.ToString();

            if (criterion2 is null)
            {
                range.AutoFilter(column, criterion1, Type.Missing, Type.Missing);
                return;
            }

            range.AutoFilter(column, criterion1, combine == "or" ? XlOr : XlAnd, criterion2);
        }

        private static void ApplyValidation(OpItem op)
        {
            dynamic range = ResolveRange(op, out _);
            var spec = op.Validation as JsonObject ?? new JsonObject();

            var kind = spec["kind"]?.ToString() ?? "list";
            var formula1 = spec["formula1"]?.ToString() ?? string.Empty;
            var formula2 = spec["formula2"]?.ToString();
            var allowBlank = spec["allow_blank"] is null || spec["allow_blank"].GetValue<bool>();

            var type = kind switch
            {
                "whole" => XlValidateWholeNumber,
                "decimal" => XlValidateDecimal,
                "date" => XlValidateDate,
                "text_length" => XlValidateTextLength,
                _ => XlValidateList,
            };

            var compareOp = spec["operator"]?.ToString();
            var compare = compareOp switch
            {
                "not_between" => XlNotBetween,
                "equal" => XlEqual,
                "not_equal" => XlNotEqual,
                "greater" => XlGreater,
                "less" => XlLess,
                "greater_equal" => XlGreaterEqual,
                "less_equal" => XlLessEqual,
                _ => XlBetween,
            };

            dynamic validation = range.Validation;
            validation.Delete();

            // 下拉框的来源可以是 "甲,乙,丙" 也可以是 "=参数!$A$1:$A$9"
            ValidationAdd(validation, type, compare, formula1, formula2);
            validation.IgnoreBlank = allowBlank;
            validation.InCellDropdown = type == XlValidateList;

            if (spec["prompt"] is not null) validation.InputMessage = spec["prompt"]!.ToString();
        }

        private static void ApplyPageSetup(OpItem op)
        {
            dynamic sheet = SheetOf(op.Sheet);
            dynamic setup = sheet.PageSetup;

            if (op.PageSetup is not JsonObject spec)
            {
                return;
            }

            // xlPortrait = 1, xlLandscape = 2
            if (spec["orientation"]?.ToString() is { } orientation)
            {
                setup.Orientation = orientation is "landscape" ? 2 : 1;
            }

            if (spec["paper_size"] is not null)
            {
                setup.PaperSize = spec["paper_size"]!.GetValue<int>();
            }

            if (spec["fit_to_width"] is not null)
            {
                setup.Zoom = false;
                setup.FitToPagesWide = spec["fit_to_width"]!.GetValue<int>();
                if (spec["fit_to_height"] is not null) setup.FitToPagesTall = spec["fit_to_height"]!.GetValue<int>();
            }

            if (spec["print_area"] is not null)
            {
                setup.PrintArea = spec["print_area"]!.ToString();
            }

            if (spec["print_titles"] is not null)
            {
                setup.PrintTitleRows = spec["print_titles"]!.ToString();
            }
        }

        private static void EditChart(OpItem op)
        {
            dynamic chartObject = FindChartObject(op);
            dynamic chart = chartObject.Chart;
            var spec = op.Chart as JsonObject;

            if (spec is null) return;

            if (spec["title"] is not null)
            {
                chart.HasTitle = true;
                chart.ChartTitle.Text = spec["title"]!.ToString();
            }

            if (spec["chart_type"]?.ToString() is { } type && TryChartType(type, out var code))
            {
                chart.ChartType = code;
            }

            if (spec["show_legend"] is not null)
            {
                chart.HasLegend = spec["show_legend"]!.GetValue<bool>();
            }

        }

        private static bool TryChartType(string name, out int code)
        {
            code = name switch
            {
                "ColumnClustered" => 51,
                "ColumnStacked" => 52,
                "BarClustered" => 57,
                "BarStacked" => 58,
                "Line" => 4,
                "LineMarkers" => 65,
                "Pie" => 5,
                "Doughnut" => -4120,
                "Area" => 1,
                "Scatter" => -4169,
                _ => 0,
            };

            return code != 0;
        }

        private static void RefreshPivot(OpItem op)
        {
            dynamic sheet = SheetOf(op.Sheet);
            dynamic pivots = sheet.PivotTables;
            var count = Convert.ToInt32(pivots.Count, CultureInfo.InvariantCulture);

            for (var i = 1; i <= count; i++)
            {
                dynamic pivot = pivots.Item(i);
                if (!string.IsNullOrEmpty(op.Name) && Str(pivot.Name) != op.Name) continue;
                pivot.RefreshTable();
            }
        }

        // ── 对象定位 ───────────────────────────────────────────

        /// <summary>本文件里的短名帮手：ExcelDnaUtil.Application 的静态类型是 object，链式访问必须分步。</summary>
        private static dynamic App
        {
            get { return ExcelDnaUtil.Application; }
        }

        private static string Str(object value) => ExcelTools.Str(value);

        private static dynamic SheetOf(string name) => ExcelTools.SheetOf(name);

        /// <summary>
        /// Validation.Add 的第五个参数没内容时必须传 Missing。
        /// 直接写 <c>formula2 ?? Type.Missing</c> 编译不过（string 和 object 不是同一类型）。
        /// </summary>
        private static void ValidationAdd(dynamic validation, int type, int compare, string formula1, string formula2)
        {
            if (formula2 is null)
            {
                validation.Add(type, XlValidAlertStop, compare, formula1, Type.Missing);
                return;
            }

            validation.Add(type, XlValidAlertStop, compare, formula1, formula2);
        }

        /// <summary>表格对象名：优先 table 字段，其次找 address 落在哪个 ListObject 里。</summary>
        private static string TableNameOf(OpItem op)
        {
            if (!string.IsNullOrWhiteSpace(op.Table)) return op.Table;

            try
            {
                dynamic sheet = SheetOf(op.Sheet);
                if (string.IsNullOrWhiteSpace(op.Address)) return null;

                dynamic cell = sheet.Range[op.Address];
                var count = Convert.ToInt32(sheet.ListObjects.Count, CultureInfo.InvariantCulture);

                for (var i = 1; i <= count; i++)
                {
                    dynamic table = sheet.ListObjects.Item(i);
                    if (App.Intersect(cell, table.Range) is not null)
                    {
                        return Str(table.Name);
                    }
                }
            }
            catch (Exception ex)
            {
                Diag.Error("table_name_of", ex);
            }

            return null;
        }

        private static dynamic TableOf(OpItem op)
        {
            dynamic sheet = SheetOf(op.Sheet);
            var name = TableNameOf(op);

            if (name is null) throw new InvalidOperationException("找不到表格对象：先用 table 指定名字");

            return sheet.ListObjects.Item(name);
        }

        /// <summary>
        /// 找图表对象：address 先当对象名，找不到就按"锚点单元格"匹配 TopLeftCell。
        /// 只支持 ChartObjects（嵌入式图表）；独立图表页不在本工具的覆盖范围。
        /// </summary>
        private static dynamic FindChartObject(OpItem op)
        {
            dynamic sheet = SheetOf(op.Sheet);
            dynamic charts = sheet.ChartObjects;
            var count = Convert.ToInt32(charts.Count, CultureInfo.InvariantCulture);

            var wanted = op.Address ?? op.Name;

            if (count == 0) throw new InvalidOperationException("这张表上没有图表对象");

            if (!string.IsNullOrWhiteSpace(wanted))
            {
                for (var i = 1; i <= count; i++)
                {
                    dynamic chart = charts.Item(i);
                    if (Str(chart.Name) == wanted) return chart;
                }

                dynamic anchor;
                try
                {
                    anchor = sheet.Range[wanted];
                }
                catch (Exception)
                {
                    anchor = null;
                }

                if (anchor is not null)
                {
                    var row = Convert.ToInt32(anchor.Row, CultureInfo.InvariantCulture);
                    var col = Convert.ToInt32(anchor.Column, CultureInfo.InvariantCulture);

                    for (var i = 1; i <= count; i++)
                    {
                        dynamic chart = charts.Item(i);
                        dynamic corner = chart.TopLeftCell;

                        if (Convert.ToInt32(corner.Row, CultureInfo.InvariantCulture) == row
                            && Convert.ToInt32(corner.Column, CultureInfo.InvariantCulture) == col)
                        {
                            return chart;
                        }
                    }
                }
            }

            // 只有一张图时不用指，省一轮
            if (count == 1) return charts.Item(1);

            throw new InvalidOperationException(
                "这张表上有 " + count + " 个图表，用 address 指定是哪一个（图表名或左上角单元格）");
        }
    }
}
