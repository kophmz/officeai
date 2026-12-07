using System;
using System.Collections.Generic;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Text.Json.Nodes;
using System.Threading;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Cli
{
    /// <summary>
    /// 命令行入口。
    ///
    /// 设计口径：**这个 exe 不碰 COM**，所有操作原样转发给 Excel 里的加载项。
    /// 所以它能在任何进程里跑（CI、脚本、别的 agent），也不会因为 Excel 忙而把 exe 搞崩——
    /// 连不上就明确说连不上，退出码 2。
    ///
    /// 退出码：0 成功 / 1 参数错 / 2 连不上加载项 / 3 工具执行失败。
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;

            if (args.Length == 0)
            {
                Usage();
                return 1;
            }

            try
            {
                switch (args[0].ToLowerInvariant())
                {
                    case "ping":
                        return Ping();
                    case "tools":
                        return Tools(args);
                    case "call":
                        return Call(args);
                    case "read":
                        return Read(args);
                    case "ops":
                        return Ops(args);
                    case "goto":
                        return GoTo(args);

                    case "eval":
                        return Eval(args);
                    case "mcp":
                        return Mcp.Run();
                    case "help":
                    case "--help":
                    case "-h":
                        Usage();
                        return 0;
                    default:
                        Console.Error.WriteLine("不认识的命令：" + args[0]);
                        Usage();
                        return 1;
                }
            }
            catch (EndpointUnavailable ex)
            {
                Console.Error.WriteLine(ex.Message);
                return 2;
            }
        }

        private static void Usage()
        {
            Console.Error.WriteLine(@"officeai —— 从命令行操作 Excel 里的 OfficeAI 加载项

用法：
  officeai ping                看加载项在不在、当前工作簿叫什么
  officeai tools [--json] [--host excel|word]   列出该宿主的工具（默认 excel）
  officeai call <工具> <json>  调用任意工具，如：
                                 officeai call read_range ""{""address"":""A1:D10""}""
  officeai read <区域> [--sheet 表名]   读一块区域（read_range 的便捷写法）
  officeai ops <json>          提交一批写操作（apply_ops 的便捷写法，默认仍是预演）
  officeai goto <地址>          跳到某个位置并选中它，如 officeai goto ""汇总!B2:D9""
  officeai eval [-v] [集]      跑评测集（意图→ops 对不对）。不需要 Excel，但会花钱
  officeai mcp                 以 MCP server 方式跑在 stdin/stdout 上

MCP 配置（Claude Code / Cursor / Claude Desktop）：
  { ""mcpServers"": { ""officeai"": { ""command"": ""<这个 exe 的完整路径>"" } } }

退出码：0 成功 / 1 参数错 / 2 连不上加载项 / 3 工具执行失败
");
        }

        private static int Ping()
        {
            var endpoint = Endpoint.Load();
            var payload = endpoint.Get("/ping");

            Console.WriteLine("加载项在：" + payload?["app"] + "（端口 " + endpoint.Port + "）");
            if (payload?["workbook"] is not null) Console.WriteLine("当前工作簿：" + payload["workbook"]);
            if (payload?["tools"] is not null) Console.WriteLine("可用工具：" + payload["tools"] + " 个");
            return 0;
        }

        private static int Tools(string[] args)
        {
            // 直接本地生成 schema：不用连 Excel 也能看清单，写脚本时方便。
            // --host 必须真的生效：之前写死 "excel"，`officeai tools --host word` 回的是
            // 24 个 Excel 工具，诊断命令在说谎。清单只能走 BuildFunctionSchemas(host)。
            string host = ToolHosts.Excel;
            for (var i = 0; i < args.Length - 1; i++)
            {
                if (string.Equals(args[i], "--host", StringComparison.OrdinalIgnoreCase))
                {
                    host = args[i + 1].ToLowerInvariant();
                }
            }

            if (host is not (ToolHosts.Excel or ToolHosts.Word))
            {
                Console.Error.WriteLine("--host 只能是 excel / word，收到：" + host);
                return 1;
            }

            var registry = ToolRegistry.CreateDefault();
            var schemas = registry.BuildFunctionSchemas(host: host);

            if (HasFlag(args, "--json"))
            {
                Console.WriteLine(schemas.ToJsonString(JsonConfig.Options));
                return 0;
            }

            foreach (var node in schemas)
            {
                var function = node?["function"];
                Console.WriteLine(function?["name"]);
                Console.WriteLine("    " + function?["description"]);
            }

            Console.WriteLine();
            Console.WriteLine("共 " + schemas.Count + " 个（host=" + host + "）。要完整 schema 加 --json");
            return 0;
        }

        private static int Call(string[] args)
        {
            if (args.Length < 2)
            {
                Console.Error.WriteLine("用法：officeai call <工具名> <json 参数>");
                return 1;
            }

            var name = args[1];
            var json = args.Length > 2 ? args[2] : "{}";

            JsonNode parsed;
            try
            {
                parsed = JsonNode.Parse(json);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("参数不是合法 JSON：" + ex.Message);
                return 1;
            }

            var endpoint = Endpoint.Load();
            var envelope = endpoint.CallTool(name, parsed);

            return Report(envelope);
        }

        private static int Read(string[] args)
        {
            if (args.Length < 2)
            {
                Console.Error.WriteLine("用法：officeai read <区域> [--sheet 表名] [--json]");
                return 1;
            }

            var payload = new JsonObject { ["address"] = args[1] };

            var sheet = ValueOf(args, "--sheet");
            if (sheet is not null) payload["sheet"] = sheet;

            var endpoint = Endpoint.Load();
            var envelope = endpoint.CallTool("read_range", payload);

            return Report(envelope);
        }

        /// <summary>跳转。和窗格里点位置链接走同一条路（POST /goto）。</summary>
        private static int GoTo(string[] args)
        {
            if (args.Length < 2)
            {
                Console.Error.WriteLine("用法：officeai goto <地址>   如 officeai goto \"汇总!B2:D9\"");
                return 1;
            }

            var endpoint = Endpoint.Load();
            var result = endpoint.Post("/goto", new JsonObject { ["address"] = args[1] });

            if (result?["ok"]?.GetValue<bool>() == true)
            {
                Console.WriteLine("已跳到 " + result["result"]);
                return 0;
            }

            Console.Error.WriteLine(result?["result"]?.ToString() ?? result?["message"]?.ToString() ?? "跳转失败");
            return 3;
        }

        /// <summary>
        /// 跑评测集：**一句话意图 → 模型给出的 ops 对不对**。
        ///
        /// 不需要 Excel、不需要窗格、也不需要任何端点：工具派发换成"读夹具"，
        /// 所以在任何机器上都能跑。但**会真实调用模型**——花钱、要网络，所以不在 check.bat 里。
        /// 改完提示词想快速回归时手动跑一次：`officeai eval -v`。
        /// </summary>
        private static int Eval(string[] args)
        {
            var casesPath = args.Length > 1 && !args[1].StartsWith("-", StringComparison.Ordinal)
                ? args[1]
                : Path.Combine(AppPaths.Root, "samples", "cases", "cases.json");

            if (!File.Exists(casesPath))
            {
                Console.Error.WriteLine("找不到评测集：" + casesPath);
                return 1;
            }

            var log = new CoreLog(AppPaths.LogDir);
            var settings = new ModelSettings(log);
            var problem = settings.Current.Validate();
            if (problem != null)
            {
                Console.Error.WriteLine("模型还没配好：" + problem);
                Console.Error.WriteLine("配 key：" + AppPaths.EnvFile);
                return 2;
            }

            CoreNet.EnsureTls();

            using (var handler = new HttpClientHandler())
            using (var http = new HttpClient(handler))
            {
                var runner = new ChatRunner(
                    new ChatClient(settings, http, log), ToolRegistry.CreateDefault(), log);

                var verbose = HasFlag(args, "-v") || HasFlag(args, "--verbose");

                Console.WriteLine("模型 " + settings.Current.Model + " @ " + settings.Current.BaseUrl);
                Console.WriteLine("评测集 " + casesPath + "（真实调用模型，花钱）…");
                Console.WriteLine();

                var report = new ChatEval(runner, log)
                    .RunAsync(casesPath, CancellationToken.None)
                    .GetAwaiter()
                    .GetResult();

                foreach (var one in report.Cases)
                {
                    Console.WriteLine(
                        "  [" + (one.Passed ? "PASS" : "FAIL") + "] " + one.Id.PadRight(6)
                        + (one.ElapsedMs.ToString() + "ms").PadLeft(8) + "  工具: "
                        + (one.ToolsCalled.Count > 0 ? string.Join(",", one.ToolsCalled) : "-"));

                    if (one.Passed || !verbose) continue;

                    foreach (var failure in one.Failures) Console.WriteLine("         ↳ " + failure);
                }

                Console.WriteLine();
                Console.WriteLine(
                    "通过 " + report.Passed + "/" + report.Total
                    + "（" + (report.PassRate * 100).ToString("0.0") + "%）"
                    + "  耗时 " + report.ElapsedMs + "ms");

                return report.Passed == report.Total ? 0 : 3;
            }
        }

        private static int Ops(string[] args)
        {
            if (args.Length < 2)
            {
                Console.Error.WriteLine("用法：officeai ops <ops 数组的 json>");
                return 1;
            }

            JsonNode ops;
            try
            {
                ops = JsonNode.Parse(args[1]);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("ops 不是合法 JSON：" + ex.Message);
                return 1;
            }

            var payload = new JsonObject { ["ops"] = ops };

            var endpoint = Endpoint.Load();
            var envelope = endpoint.CallTool("apply_ops", payload);

            return Report(envelope);
        }

        /// <summary>
        /// 把工具信封打到屏幕上。<c>plan</c> 是给人看的结果摘要，<c>detail</c> 是结构化的。
        /// 失败时三件事都要给：code（模型/脚本按它判断）、message（人看的）、suggestion（下一步）。
        /// </summary>
        internal static int Report(JsonNode envelope)
        {
            if (envelope is null)
            {
                Console.Error.WriteLine("加载项返回了空响应");
                return 3;
            }

            var ok = envelope["ok"]?.GetValue<bool>() ?? false;

            if (envelope["plan"] is JsonArray plan)
            {
                foreach (var line in plan) Console.WriteLine(line?.ToString());
            }

            if (!ok)
            {
                Console.Error.WriteLine("[" + (envelope["code"]?.ToString() ?? "error") + "] "
                    + (envelope["message"]?.ToString() ?? "执行失败"));

                if (envelope["suggestion"] is not null)
                {
                    Console.Error.WriteLine("→ " + envelope["suggestion"]);
                }
            }

            if (envelope["warnings"] is JsonArray warnings && warnings.Count > 0)
            {
                Console.Error.WriteLine("提醒：" + warnings.ToJsonString(JsonConfig.Options));
            }

            if (envelope["detail"] is not null)
            {
                Console.WriteLine(envelope["detail"].ToJsonString(JsonConfig.Options));
            }

            return ok ? 0 : 3;
        }

        private static bool HasFlag(IEnumerable<string> args, string flag)
        {
            foreach (var arg in args)
            {
                if (string.Equals(arg, flag, StringComparison.OrdinalIgnoreCase)) return true;
            }

            return false;
        }

        private static string ValueOf(string[] args, string flag)
        {
            for (var i = 0; i < args.Length - 1; i++)
            {
                if (string.Equals(args[i], flag, StringComparison.OrdinalIgnoreCase)) return args[i + 1];
            }

            return null;
        }
    }
}
