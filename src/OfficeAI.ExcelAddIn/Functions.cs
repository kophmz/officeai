using System;
using ExcelDna.Integration;
using OfficeAI.Core.Model;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>两个诊断 UDF：验收脚本用 COM 往单元格写公式，读回值判断加载的是不是这个 xll、Core 在不在。</summary>
    public static class Functions
    {
        [ExcelFunction(Name = "OA_INFO", Description = "P1 骨架：返回加载项与运行时标识")]
        public static string Info()
        {
            return "OfficeAI.ExcelAddIn|net472|" + typeof(Functions).Assembly.GetName().Version;
        }

        [ExcelFunction(Name = "OA_CORE", Description = "P1 骨架：调用 Core 的提示词，返回长度与校验")]
        public static string CoreLength()
        {
            try
            {
                var prompt = Prompts.SystemPromptWith("A1:C5");
                return "core:" + prompt.Length + ":" + (prompt.Contains("八条铁律") ? "ok" : "bad");
            }
            catch (Exception ex)
            {
                // UDF 里的异常必须自己吃掉，绝不冒到 Excel 的消息循环。
                Diag.Error("oa_core", ex);
                return "ERR:" + ex.Message;
            }
        }

        /// <summary>
        /// 窗格开合的诊断口子。让验收脚本能用 COM 自动复现「关掉面板 → 再打开」这条路，
        /// 不必靠人反复点 Ribbon 按钮（点了看不见，也没法确认到底哪里不对）。
        /// <list type="bullet">
        /// <item><c>=OA_PANE("status")</c> 当前状态：visible / 宽高 / 宿主窗口 HWND</item>
        /// <item><c>=OA_PANE("hide")</c> 等价于关掉面板</item>
        /// <item><c>=OA_PANE("show")</c> 走 Ribbon 按钮的同一条路（AddIn.ShowPane）</item>
        /// </list>
        /// </summary>
        [ExcelFunction(Name = "OA_PANE", Description = "诊断：status / hide / show 任务窗格")]
        public static string Pane(string action)
        {
            try
            {
                var act = (action ?? "status").Trim().ToLowerInvariant();

                if (act == "hide")
                {
                    if (AddIn.Pane == null) return "no-pane";

                    AddIn.Pane.Visible = false;
                    return "hidden:" + AddIn.Pane.Visible;
                }

                if (act == "show")
                {
                    AddIn.ShowPane();

                    var shown = AddIn.Pane;
                    return "shown:" + (shown != null ? shown.Visible.ToString() : "null");
                }

                /* 没有 goto 分支：**UDF 运行期间 Excel 不允许改选区**。
                 * 试过 =OA_PANE("goto:C3")，函数返回 ok 但 Selection 一动没动——
                 * 这种"看着成功实际没做"比没有更糟，所以这条路整块不做。
                 * 跳转走窗格消息（点链接）或对外接口 POST /goto。 */

                var pane = AddIn.Pane;
                if (pane == null) return "no-pane";

                var hwnd = 0;
                try
                {
                    dynamic host = pane.Window;
                    if (host != null) hwnd = Convert.ToInt32(host.Hwnd);
                }
                catch (Exception)
                {
                    // 宿主窗口已经没了：返回 0，调用方一眼就能看出来。
                }

                return "visible:" + pane.Visible
                    + "|w:" + pane.Width
                    + "|h:" + pane.Height
                    + "|hwnd:" + hwnd;
            }
            catch (Exception ex)
            {
                Diag.Error("oa_pane", ex);
                return "ERR:" + ex.Message;
            }
        }
    }
}
