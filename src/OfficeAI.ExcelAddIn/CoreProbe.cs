using System;
using System.IO;
using System.Text.Json.Nodes;
using OfficeAI.Core;
using OfficeAI.Core.Model;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// P1 骨架的关键验收点：**在 Excel 进程内真调用 Core 的四类资产**，
    /// 而不只是让工程编译通过。Prompts / CoreJson / Journal / CoreLog 各走一遍。
    /// </summary>
    internal static class CoreProbe
    {
        public static JsonObject Run()
        {
            // 1) 提示词：Excel 八条铁律 + 现场上下文拼接
            var prompt = Prompts.SystemPromptWith("活动工作表 Sheet1，选区 A1:C5");

            // 2) 契约层 JSON：snake_case 唯一来源
            var json = CoreJson.Serialize(new
            {
                event_name = "core_probe",
                host = "excel",
                prompt_length = prompt.Length,
            });

            // 3) Journal：写两条 before、读回、逆序生成撤销计划
            var dir = Path.Combine(Path.GetTempPath(), "officeai-addin-" + Guid.NewGuid().ToString("N"));
            int written = 0;
            int ops = 0;
            string firstAddress = string.Empty;
            try
            {
                var journal = new Journal(dir);
                var detail = new JsonObject
                {
                    ["undo_records"] = new JsonArray
                    {
                        new JsonObject
                        {
                            ["op"] = "set_values", ["address"] = "A1",
                            ["before"] = new JsonObject
                            {
                                ["values"] = new JsonArray(new JsonArray(JsonValue.Create("first"))),
                            },
                        },
                        new JsonObject
                        {
                            ["op"] = "set_values", ["address"] = "A2",
                            ["before"] = new JsonObject
                            {
                                ["values"] = new JsonArray(new JsonArray(JsonValue.Create("second"))),
                            },
                        },
                    },
                };

                written = journal.Append("task-core-probe", "apply_ops", detail);
                var plan = journal.PlanUndo("task-core-probe");
                ops = plan.Ops.Count;
                if (ops > 0) firstAddress = plan.Ops[0]["address"]?.GetValue<string>() ?? string.Empty;
            }
            finally
            {
                try { Directory.Delete(dir, true); }
                catch (Exception) { }
            }

            // 4) 日志：CoreLog 真的落一行（不是只在内存里转一圈）
            var log = new CoreLog(AppPaths.LogDir);
            log.Info("CoreProbe：prompt={Length}，journal={Written}，undo_ops={Ops}",
                prompt.Length, written, ops);

            return new JsonObject
            {
                ["prompt_length"] = prompt.Length,
                ["has_eight_rules"] = prompt.Contains("八条铁律"),
                ["has_context"] = prompt.Contains("## 当前上下文"),
                ["snake_case"] = json.Contains("\"event_name\":\"core_probe\""),
                ["journal_records"] = written,
                ["undo_ops"] = ops,
                ["undo_reverse_address"] = firstAddress,
                ["core_log_written"] = true,
            };
        }
    }
}
