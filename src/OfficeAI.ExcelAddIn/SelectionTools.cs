using System;
using System.Globalization;
using System.Text;
using ExcelDna.Integration;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// P1 里第一个 COM 工具：读当前选区，转成 TSV 给模型当上下文。
    /// 用 ExcelDnaUtil.Application 的动态调用，不分发 Office PIA。
    /// 只在 UI/Excel 主线程调用（WebMessage 就是这个线程），不另起后台线程摸 COM（D7）。
    /// </summary>
    internal static class SelectionTools
    {
        public static string ReadSelectionTsv(out string address)
        {
            address = string.Empty;
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic selection = app.Selection;
                if (selection == null) return string.Empty;

                address = selection.Address?.ToString() ?? string.Empty;
                return ToTsv(selection.Value2);
            }
            catch (Exception ex)
            {
                // 选中的不是单元格区域（图表/形状）时如实返回空，不让加载项炸。
                Diag.Write("selection_unavailable", row => row["message"] = ex.Message);
                return string.Empty;
            }
        }

        private static string ToTsv(object value)
        {
            if (value == null) return string.Empty;

            if (value is object[,] grid)
            {
                var sb = new StringBuilder();
                var rows = grid.GetLength(0);
                var cols = grid.GetLength(1);
                for (var r = 1; r <= rows; r++)
                {
                    for (var c = 1; c <= cols; c++)
                    {
                        if (c > 1) sb.Append('\t');
                        sb.Append(Cell(grid[r, c]));
                    }

                    if (r < rows) sb.Append('\n');
                }

                return sb.ToString();
            }

            return Cell(value);
        }

        private static string Cell(object value)
        {
            if (value == null) return string.Empty;
            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }
    }
}
