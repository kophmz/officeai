using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.Json.Nodes;
using ExcelDna.Integration;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// 外部链接三件套（P2 / ADR-043）。COM 行为全部由
    /// <c>probe/excel-com/out/probe_links_com*.py</c> 在独立 Excel 实例里验过：
    ///
    /// - <c>LinkSources(1)</c> 无链接回 null；有链接回 SAFEARRAY（C# 里是 Array）。
    /// - <c>UpdateLink(name, 1)</c> 的 Type **只能是 1**（xlLinkTypeExcelLinks），传 2/3 抛异常；
    ///   源工作簿若在同一个 Excel 实例里开着，Excel 直接报「UpdateLink 方法无效」——
    ///   探测里关掉源簿后 42 → 777 一次刷新成功。
    /// - <c>BreakLink(name, 1)</c> 把引用公式换成缓存固定值（HasFormula 变 false），
    ///   LinkSources 随即变 null；保存后 xlsx 里 xl/externalLinks/ 部件消失。
    ///   这一步**不可逆**，所以工具层先要 confirm=true。
    ///
    /// 三个工具都是工作簿级的，没有 A1 地址，故不进 apply_ops 的 op 词表。
    /// </summary>
    internal static partial class ExcelTools
    {
        /// <summary>xlLinkTypeExcelLinks。UpdateLink / BreakLink 的 Type 只认这一个值。</summary>
        private const int XlLinkTypeExcelLinks = 1;

        private static object ActiveWorkbook()
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                return app.ActiveWorkbook;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static ToolEnvelope NoWorkbook() =>
            ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "当前没有打开的工作簿", "先打开一个工作簿再试");

        /// <summary>COM 的返回值可能是 null / DBNull / Array / 单个字符串，统一成字符串表。</summary>
        private static List<string> LinkSourcesOf(dynamic wb)
        {
            var result = new List<string>();
            object sources;

            try
            {
                sources = wb.LinkSources(XlLinkTypeExcelLinks);
            }
            catch (Exception)
            {
                return result;
            }

            if (sources is null || sources is DBNull) return result;

            if (sources is Array array)
            {
                foreach (var item in array)
                {
                    AddSource(result, item);
                }
            }
            else
            {
                AddSource(result, sources);
            }

            return result;
        }

        private static void AddSource(List<string> result, object item)
        {
            var text = Convert.ToString(item, CultureInfo.InvariantCulture);
            if (!string.IsNullOrWhiteSpace(text) && !result.Contains(text!, StringComparer.OrdinalIgnoreCase))
            {
                result.Add(text!);
            }
        }

        /// <summary>source 指定时按 read_links 给的 path 精确挑一个；挑不到就如实报错，不静默当"没有链接"。</summary>
        // 返回 null = 通过；返回信封 = 源没找到。ExcelAddIn 没开 nullable 上下文，不用 ? 标注。
        private static ToolEnvelope SelectSources(List<string> sources, string wanted, out List<string> selected)
        {
            selected = sources;
            if (string.IsNullOrWhiteSpace(wanted)) return null;

            var hit = sources.FirstOrDefault(
                s => string.Equals(s, wanted.Trim(), StringComparison.OrdinalIgnoreCase));
            if (hit is null)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs,
                    "没有找到这个外部链接：" + wanted,
                    "先用 read_links 看当前有哪些链接，把 path 原样传回来",
                    new JsonObject { ["available"] = ToJsonArray(sources, 50) });
            }

            selected = [hit];
            return null;
        }

        private static ToolEnvelope ReadLinks(ReadLinksArgs args)
        {
            var raw = ActiveWorkbook();
            if (raw is null) return NoWorkbook();
            dynamic wb = raw;

            // wb 是 dynamic，不显式写类型的话这个调用也会被拖成 dynamic（03 章第 2 条）
            List<string> sources = LinkSourcesOf(wb);
            var links = new JsonArray();
            foreach (var source in sources)
            {
                links.Add(new JsonObject
                {
                    ["path"] = source,
                    ["name"] = Path.GetFileName(source),
                });
            }

            var lines = new List<string>
            {
                sources.Count == 0
                    ? "当前工作簿没有外部链接"
                    : "当前工作簿有 " + sources.Count + " 条外部链接",
            };
            foreach (var source in sources.Take(5)) lines.Add("· " + source);
            if (sources.Count > 5) lines.Add("· 还有 " + (sources.Count - 5) + " 条，见 detail.links");

            return ToolEnvelope.Success("read_links", lines, new JsonObject
            {
                ["count"] = sources.Count,
                ["links"] = links,
            });
        }

        private static ToolEnvelope UpdateLinks(UpdateLinksArgs args)
        {
            var raw = ActiveWorkbook();
            if (raw is null) return NoWorkbook();
            dynamic wb = raw;

            List<string> sources = LinkSourcesOf(wb);
            var rejected = SelectSources(sources, args.Source, out List<string> selected);
            if (rejected is not null) return rejected;

            var updated = new JsonArray();
            var failed = new JsonArray();

            foreach (var source in selected)
            {
                try
                {
                    wb.UpdateLink(source, XlLinkTypeExcelLinks);
                    updated.Add(new JsonObject { ["path"] = source });
                }
                catch (Exception ex)
                {
                    failed.Add(new JsonObject
                    {
                        ["path"] = source,
                        ["reason"] = Str(ex.Message),
                    });
                }
            }

            if (selected.Count > 0 && updated.Count == 0)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.NeedFix,
                    "外部链接刷新失败：" + failed[0]?["reason"]?.GetValue<string>(),
                    "源工作簿在同一个 Excel 实例里开着时 Excel 会拒绝刷新，先关掉它再试；或先用 read_links 确认路径",
                    new JsonObject { ["failed"] = failed });
            }

            var lines = new List<string>
            {
                selected.Count == 0
                    ? "当前工作簿没有外部链接，无需刷新"
                    : "已刷新 " + updated.Count + " 条外部链接" + (failed.Count > 0 ? "，" + failed.Count + " 条失败" : string.Empty),
            };
            foreach (var node in failed) lines.Add("· [失败] " + node?["path"]?.GetValue<string>() + "：" + node?["reason"]?.GetValue<string>());

            return ToolEnvelope.Success("update_links", lines, new JsonObject
            {
                ["updated"] = updated,
                ["failed"] = failed,
            });
        }

        private static ToolEnvelope BreakLinks(BreakLinksArgs args)
        {
            var raw = ActiveWorkbook();
            if (raw is null) return NoWorkbook();
            dynamic wb = raw;

            List<string> sources = LinkSourcesOf(wb);
            var rejected = SelectSources(sources, args.Source, out List<string> selected);
            if (rejected is not null) return rejected;

            // 不可逆：不带 confirm 一律只回预览，一个公式都不许动。
            if (args.Confirm != true)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.NeedConfirm,
                    selected.Count == 0
                        ? "当前工作簿没有外部链接，无需断开"
                        : "断开 " + selected.Count + " 条外部链接会把所有引用公式换成当前缓存的固定值，且不可逆。",
                    "把 message 原样转述给用户；他明确同意后才带 confirm=true 再提交，不要自己替他确认",
                    new JsonObject
                    {
                        ["links"] = ToJsonArray(selected, 50),
                        ["confirmed"] = false,
                    });
            }

            var broken = new JsonArray();
            var failed = new JsonArray();

            foreach (var source in selected)
            {
                try
                {
                    wb.BreakLink(source, XlLinkTypeExcelLinks);
                    broken.Add(new JsonObject { ["path"] = source });
                }
                catch (Exception ex)
                {
                    failed.Add(new JsonObject
                    {
                        ["path"] = source,
                        ["reason"] = Str(ex.Message),
                    });
                }
            }

            // 工具自称成功不算数：每条都断完要自己再读一次 COM 的链接表对账。
            List<string> remaining = LinkSourcesOf(wb);

            if (selected.Count > 0 && broken.Count == 0)
            {
                return ToolEnvelope.Failure(
                    ErrorCodes.NeedFix,
                    "断开外部链接失败：" + failed[0]?["reason"]?.GetValue<string>(),
                    "先用 read_links 确认路径，再逐条试；别换个写法硬凑",
                    new JsonObject { ["failed"] = failed, ["remaining"] = ToJsonArray(remaining, 50) });
            }

            var lines = new List<string>
            {
                selected.Count == 0
                    ? "当前工作簿没有外部链接，无需断开"
                    : "已断开 " + broken.Count + " 条外部链接：引用公式已换成固定值",
            };
            if (remaining.Count > 0) lines.Add("· 还剩 " + remaining.Count + " 条链接，见 detail.remaining");

            return ToolEnvelope.Success("break_links", lines, new JsonObject
            {
                ["broken"] = broken,
                ["failed"] = failed,
                ["remaining"] = ToJsonArray(remaining, 50),
            });
        }
    }
}
