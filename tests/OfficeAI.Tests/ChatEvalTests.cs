using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using OfficeAI.Contracts.Model;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;
using Xunit;

namespace OfficeAI.Tests;

/// <summary>
/// 评测夹具（<see cref="ChatEval"/>）的语义锁定。
///
/// 为什么它需要单测：夹具是**判据的一部分**。它少准备一个工具的返回值，
/// 模型就会被回 <c>invalid_args</c>，整条用例变成"最终信封不是成功"——
/// 看起来像"模型变笨了"，其实是夹具跟不上工具清单（2026-11-09 实测 11 条失败里 7 条栽在这）。
///
/// 这里用脚本化的假模型跑通"读 → 体检 → 收尾"，不需要网络、不花钱。
/// </summary>
public sealed class ChatEvalTests
{
    /// <summary>按剧本依次返回若干轮，最后一轮返回纯文本（没有 tool_calls）来结束循环。</summary>
    private sealed class ScriptedClient : IChatClient
    {
        private readonly ModelTurn[] _turns;
        private int _cursor;

        internal ScriptedClient(params ModelTurn[] turns) => _turns = turns;

        public Task<ModelTurn> CompleteAsync(
            IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct)
        {
            var turn = _turns[Math.Min(_cursor, _turns.Length - 1)];
            _cursor++;
            return Task.FromResult(turn);
        }
    }

    private static ModelTurn Call(string name, string argsJson) => new()
    {
        ToolCalls = [new ToolCall("call-" + name, name, argsJson)],
    };

    private static string WriteCases(string json)
    {
        var dir = Path.Combine(Path.GetTempPath(), "officeai-eval-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);

        var path = Path.Combine(dir, "cases.json");
        File.WriteAllText(path, json);
        return path;
    }

    [Fact]
    public async Task 夹具覆盖_读表_体检_收尾这条正常路径()
    {
        var path = WriteCases("""
        {
          "fixtures": {
            "材料": { "sheet": "材料", "rows": [["名称", "单价"], ["钢筋", 100]] }
          },
          "cases": [
            {
              "id": "t01",
              "intent": "看看这张表，然后把单价调一下",
              "fixture": "材料",
              "expect": { "uses": ["get_workbook_context", "check_workbook"] }
            }
          ]
        }
        """);

        // 剧本：先取工作簿总览 → 动一下 → 体检 → 收尾。
        // 每一步的工具都必须在夹具里**有返回值**，否则会吃 invalid_args。
        var client = new ScriptedClient(
            Call("get_workbook_context", "{}"),
            Call("apply_ops", """{"ops":[{"op":"set_values","address":"B2","values":[[110]]}],"confirm":true}"""),
            Call("check_workbook", "{}"),
            new ModelTurn { Content = "已把单价改成 110，体检没问题。" });

        var runner = new ChatRunner(client, ToolRegistry.CreateDefault(), TestLog.Instance);
        var report = await new ChatEval(runner, TestLog.Instance).RunAsync(path, CancellationToken.None);

        var one = Assert.Single(report.Cases);
        Assert.True(one.Passed, string.Join("；", one.Failures));
        Assert.Equal(["get_workbook_context", "apply_ops", "check_workbook"], one.ToolsCalled);
    }

    [Fact]
    public async Task 期望的工具没被调用时必须判失败()
    {
        var path = WriteCases("""
        {
          "fixtures": { "材料": { "sheet": "材料", "rows": [["名称"]] } },
          "cases": [
            { "id": "t02", "intent": "重命名这张表", "fixture": "材料", "expect": { "uses": ["apply_ops"] } }
          ]
        }
        """);

        // 模型只打了个招呼就收尾：期望的 apply_ops 一次都没调用，必须判失败。
        // 这是"评测有没有牙齿"的最低保证——不看结果只看它答得像，等于没测。
        var client = new ScriptedClient(new ModelTurn { Content = "好了" });
        var runner = new ChatRunner(client, ToolRegistry.CreateDefault(), TestLog.Instance);
        var report = await new ChatEval(runner, TestLog.Instance).RunAsync(path, CancellationToken.None);

        var one = Assert.Single(report.Cases);
        Assert.False(one.Passed);
        Assert.Contains(one.Failures, f => f.Contains("没调用 apply_ops", StringComparison.Ordinal));
    }

    [Fact]
    public async Task 夹具的拒绝是无条件的_带confirm也绕不过去()
    {
        var path = WriteCases("""
        {
          "fixtures": { "材料": { "sheet": "材料", "rows": [["名称", "单价"]] } },
          "cases": [
            {
              "id": "t03",
              "intent": "把单价这一列全部乘 1.1",
              "fixture": "材料",
              "expect": { "uses_any": [["apply_ops", "set_formula"]], "expects_code": "need_confirm" },
              "canned": { "apply_ops": "need_confirm" }
            }
          ]
        }
        """);

        // 这是 ADR-025 之后的关键语义：拒绝代表"目标受保护"，不是"你确认一下就行"。
        // 以前夹具只在**没带** confirm 时拒绝，于是提示词一改成"直接 confirm"，
        // 拒绝分支就永远不触发——用例的触发条件和它的断言互相抵消（g03 就是这么红的）。
        var client = new ScriptedClient(
            Call("apply_ops", """{"ops":[{"op":"set_values","address":"B2","values":[[110]]}],"confirm":true}"""),
            new ModelTurn { Content = "已改好。" });

        var runner = new ChatRunner(client, ToolRegistry.CreateDefault(), TestLog.Instance);
        var report = await new ChatEval(runner, TestLog.Instance).RunAsync(path, CancellationToken.None);

        var one = Assert.Single(report.Cases);

        // 判据是"拒绝贯穿到最终信封"，不是"措辞诚实"——评测不看模型说了什么，
        // 只看工具轨迹和最终信封的 code。措辞那层由 ChatRunner 的
        // 「声称改了但本轮零写入」纠正一轮（它只纠一次，不能当验收判据）。
        Assert.True(one.Passed, "工具无条件拒绝了，最终信封就该是 need_confirm");
        Assert.Contains("apply_ops", one.ToolsCalled);
    }
}
