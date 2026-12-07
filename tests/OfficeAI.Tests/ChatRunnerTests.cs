using System.Text.Json.Nodes;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Tests;

/// <summary>
/// agent 循环。用脚本化的假模型 + 假派发，完全不碰网络和 Excel——
/// 这里最容易错的不是 IO，是"什么时候停、失败怎么退、预算怎么算"。
/// </summary>
public sealed class ChatRunnerTests
{
    /// <summary>按剧本依次返回；剧本用完后一直重复最后一条。</summary>
    private sealed class ScriptedClient(params ModelTurn[] turns) : IChatClient
    {
        private int _index;
        public List<IReadOnlyList<ChatMessage>> SeenMessages { get; } = [];
        public int Calls { get; private set; }

        public Task<ModelTurn> CompleteAsync(IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct)
        {
            Calls++;
            SeenMessages.Add([.. messages]);
            var turn = turns[Math.Min(_index, turns.Length - 1)];
            _index++;
            return Task.FromResult(turn);
        }
    }

    /// <summary>第一次抛可重试错误，之后正常。</summary>
    private sealed class FlakyClient : IChatClient
    {
        private int _calls;

        public Task<ModelTurn> CompleteAsync(IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct)
        {
            _calls++;
            if (_calls <= 2) throw new ModelException("rate limited", retryable: true, code: "rate_limit");
            return Task.FromResult(new ModelTurn { Content = "好了" });
        }
    }

    /// <summary>
    /// 每次都读一个**新区域**的假模型。专门用来测"步数预算"——用同一个参数连读 12 次
    /// 会先撞上冗余读刹车（第 5 次就停），那测的就不是步数上限了。
    /// </summary>
    private sealed class RestlessClient : IChatClient
    {
        private int _calls;

        public Task<ModelTurn> CompleteAsync(IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct)
        {
            _calls++;
            return Task.FromResult(new ModelTurn
            {
                ToolCalls = [new ToolCall($"c{_calls}", "read_range", $"{{\"address\":\"A{_calls}:B{_calls}\"}}")],
                FinishReason = "tool_calls",
            });
        }
    }

    private static ChatRunner Runner(IChatClient client) =>
        new(client, ToolRegistry.CreateDefault(), TestLog.Instance);

    private static ModelTurn Says(string text) => new() { Content = text };

    private static ModelTurn Calls(params ToolCall[] calls) =>
        new() { ToolCalls = calls, FinishReason = "tool_calls" };

    private static ToolCall Call(string id, string name, string args = "{}") => new(id, name, args);

    private static Func<ToolCall, int, CancellationToken, Task<ToolEnvelope>> Ok(params string[] names) =>
        (call, _, _) => Task.FromResult(
            names.Contains(call.Name) || names.Length == 0
                ? ToolEnvelope.Success(call.Name, ["已执行"])
                : ToolEnvelope.Failure(ErrorCodes.OpRejected, "不该调用这个"));

    private static Task<ChatOutcome> Run(
        ChatRunner runner, Func<ToolCall, int, CancellationToken, Task<ToolEnvelope>> dispatch)
        => runner.RunAsync("做点事", null, dispatch, null, CancellationToken.None);

    [Fact]
    public async Task 模型直接给答复时不派发任何工具()
    {
        // 文案刻意用中性陈述："已经好了"会被 ClaimDetector 判成声称改动（那是另一条测试的事）
        var client = new ScriptedClient(Says("这个表 174 行、10 列"));
        var dispatched = 0;

        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            dispatched++;
            return Task.FromResult(ToolEnvelope.Success(call.Name));
        });

        Assert.Equal(0, dispatched);
        Assert.True(outcome.Reply.Ok);
        Assert.Equal("这个表 174 行、10 列", Assert.Single(outcome.Reply.Plan!));
        Assert.Equal(0, outcome.ToolCalls);
        Assert.Equal(1, client.Calls);
    }

    /* ── 声称改了但没改：纠正一次，留痕一次 ─────────────── */

    [Fact]
    public async Task 声称已改但零写入时纠正一轮并要求重做()
    {
        var client = new ScriptedClient(
            Says("已经把 A1 改好了"),
            Calls(Call("c1", "apply_ops", """{"ops":[],"dry_run":false}""")),
            Says("已改好 A1，值为 10"));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(3, client.Calls);
        Assert.True(outcome.Reply.Ok);
        Assert.Equal(1, outcome.ToolCalls);

        // 第二次调用时必须看到纠正话术，否则模型不知道自己被质疑了
        var second = client.SeenMessages[1];
        Assert.Contains(second, m => m.Role == "user" && m.Content == Prompts.ClaimCorrection);

        // 真写过之后不再挂 unverified_claim
        Assert.DoesNotContain("unverified_claim", outcome.Reply.Warnings ?? []);
        Assert.False(outcome.Reply.Detail!["unverified_claim"]!.GetValue<bool>());
    }

    [Fact]
    public async Task 只跑默认预演不算改动仍然纠正()
    {
        var client = new ScriptedClient(
            Says("已完成"),
            Calls(Call("c1", "apply_ops", """{"ops":[],"dry_run":true}""")),
            Says("已完成"));

        var outcome = await Run(Runner(client), Ok());

        // 预演成功但没落盘 → 第一次判"零写入"并纠正，第二次仍零写入 → 留痕收尾
        Assert.Equal(3, client.Calls);
        Assert.True(outcome.Reply.Ok);
        Assert.Contains("unverified_claim", outcome.Reply.Warnings ?? []);
    }

    [Fact]
    public async Task 纠正只做一次_第二次嘴硬就留痕而不是无限转()
    {
        // 模型从头到尾只有一句话：我改完了
        var client = new ScriptedClient(Says("已经改好了"));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(2, client.Calls);
        Assert.Contains("unverified_claim", outcome.Reply.Warnings ?? []);
        Assert.True(outcome.Reply.Detail!["unverified_claim"]!.GetValue<bool>());
    }

    [Fact]
    public async Task 真的写了就不纠正()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[],"dry_run":false}""")),
            Says("已经改好了"));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(2, client.Calls);
        Assert.DoesNotContain("unverified_claim", outcome.Reply.Warnings ?? []);
    }

    [Fact]
    public async Task 导出PDF不算空口承诺()
    {
        // export_pdf 不改工作簿，但它真的产出了文件——说"已导出"不是空话，
        // 判据里必须单独认它，否则每次导出都会被多纠一轮
        var client = new ScriptedClient(
            Calls(Call("c1", "export_pdf")),
            Says("已导出 PDF，共 3 页"));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(2, client.Calls);
        Assert.DoesNotContain("unverified_claim", outcome.Reply.Warnings ?? []);
    }

    [Fact]
    public async Task 只是回答没声称改动时不纠正()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range")),
            Says("这一列有 3 种格式，需要统一吗？"));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(2, client.Calls);
        Assert.DoesNotContain("unverified_claim", outcome.Reply.Warnings ?? []);
    }

    /* ── 多轮：历史只铺文字，且要铺在对的位置 ─────────────── */

    [Fact]
    public async Task 历史铺在系统提示之后当前意图之前()
    {
        var client = new ScriptedClient(Says("好的"));
        List<ChatTurn> history =
        [
            new() { Role = "user", Content = "把 B2:B3 加粗" },
            new() { Role = "assistant", Content = "已加粗 B2:B3" },
        ];

        await Runner(client).RunAsync(
            "再加个边框", null,
            (c, _, _) => Task.FromResult(ToolEnvelope.Success(c.Name)),
            null, CancellationToken.None,
            model: null, seedImages: null, history: history);

        var msgs = client.SeenMessages[0];
        Assert.Equal("system", msgs[0].Role);
        Assert.Equal("把 B2:B3 加粗", msgs[1].Content);
        Assert.Equal("assistant", msgs[2].Role);
        Assert.Equal("已加粗 B2:B3", msgs[2].Content);
        Assert.Equal("再加个边框", msgs[3].Content);
        Assert.Equal(4, msgs.Count);
    }

    [Fact]
    public async Task 历史里空内容的轮次会被跳过()
    {
        // 模型只调工具不说话时 assistant 的 content 是空的；原样铺进去下一次请求可能 400
        var client = new ScriptedClient(Says("好的"));
        List<ChatTurn> history =
        [
            new() { Role = "user", Content = "看看 A1" },
            new() { Role = "assistant", Content = "   " },
        ];

        await Runner(client).RunAsync(
            "那 B1 呢", null,
            (c, _, _) => Task.FromResult(ToolEnvelope.Success(c.Name)),
            null, CancellationToken.None,
            model: null, seedImages: null, history: history);

        var msgs = client.SeenMessages[0];
        Assert.DoesNotContain(msgs, m => m.Role == "assistant");
        Assert.Equal("看看 A1", msgs[1].Content);
        Assert.Equal("那 B1 呢", msgs[2].Content);
    }

    [Fact]
    public async Task 没有历史时消息里只有系统提示和当前意图()
    {
        var client = new ScriptedClient(Says("好的"));

        await Runner(client).RunAsync(
            "看看 A1", null,
            (c, _, _) => Task.FromResult(ToolEnvelope.Success(c.Name)),
            null, CancellationToken.None);

        Assert.Equal(2, client.SeenMessages[0].Count);
    }

    /* ── 冗余读：同参数只读调太多次，桥自己踩刹车 ─────────── */

    [Fact]
    public async Task 同参数只读第3次会提醒换做法()
    {
        const string args = """{"address":"A1:B20"}""";
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range", args)),
            Calls(Call("c2", "read_range", args)),
            Calls(Call("c3", "read_range", args)),
            Says("读到了 20 行"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok, "提醒不是失败，任务照常结束");
        Assert.Equal(4, client.Calls);

        // 第 4 次调用时必须看到提醒，否则模型不知道自己已经读过三遍
        var fourth = client.SeenMessages[3];
        Assert.Contains(fourth, m => m.Role == "user" && (m.Content ?? "").Contains("完全相同的参数调过 read_range 3 次"));
    }

    [Fact]
    public async Task 同参数只读第5次直接停下并报repeated_calls()
    {
        var client = new ScriptedClient(Calls(Call("c1", "read_range", """{"address":"A1:B20"}""")));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(5, client.Calls);
        Assert.False(outcome.Reply.Ok);
        Assert.Equal(ErrorCodes.RepeatedCalls, outcome.Reply.Code);
        Assert.Contains(ErrorCodes.RepeatedCalls, outcome.Reply.Warnings ?? []);
    }

    [Fact]
    public async Task 参数不同就不算重复()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range", """{"address":"A1:B5"}""")),
            Calls(Call("c2", "read_range", """{"address":"A6:B10"}""")),
            Calls(Call("c3", "read_range", """{"address":"A11:B15"}""")),
            Calls(Call("c4", "read_range", """{"address":"A16:B20"}""")),
            Calls(Call("c5", "read_range", """{"address":"A21:B25"}""")),
            Says("五个区域都读完了"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok, "读不同区域是正常工作量，不能当重复");
        Assert.Equal(6, client.Calls);
    }

    [Fact]
    public async Task 写工具同参数不算重复()
    {
        // "再插一行"连写三遍是合理的：参数一样，但每次效果不同（原来的行往下移）
        const string args = """{"ops":[],"dry_run":false}""";
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", args)),
            Calls(Call("c2", "apply_ops", args)),
            Calls(Call("c3", "apply_ops", args)),
            Calls(Call("c4", "apply_ops", args)),
            Says("改了四处"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok);
        Assert.Equal(5, client.Calls);
    }

    [Fact]
    public async Task 导出PDF重复调也不拦()
    {
        // 导出两次是要两个版本，不是原地打转
        var client = new ScriptedClient(
            Calls(Call("c1", "export_pdf", "{}")),
            Calls(Call("c2", "export_pdf", "{}")),
            Calls(Call("c3", "export_pdf", "{}")),
            Says("导出了三份 PDF"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok);
        Assert.Equal(4, client.Calls);
    }

    [Fact]
    public void dry_run_参数判定()
    {
        Assert.True(ChatRunner.WroteForReal(Call("c", "apply_ops", """{"dry_run":false}""")));
        Assert.False(ChatRunner.WroteForReal(Call("c", "apply_ops", """{"dry_run":true}""")));

        // ADR-025：缺省就是执行（规划阶段本来就不动手），所以没有 dry_run 字段 = 真写过
        Assert.True(ChatRunner.WroteForReal(Call("c", "apply_ops", """{"ops":[]}""")));

        // 写坏了 / 空参数不能把"解析失败"当成"改过"
        Assert.False(ChatRunner.WroteForReal(Call("c", "apply_ops", "not json")));
        Assert.False(ChatRunner.WroteForReal(Call("c", "apply_ops", "")));

        // 类型不对也不行：字符串 "false" 绑定不到 bool?，这次调用会失败，不能算改过
        Assert.False(ChatRunner.WroteForReal(Call("c", "apply_ops", """{"dry_run":"false"}""")));
    }

    [Fact]
    public async Task 一次工具调用后模型给答复()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range")),
            Says("读到了 5 行"));

        var outcome = await Run(Runner(client), Ok("read_range"));

        Assert.True(outcome.Reply.Ok);
        Assert.Equal(1, outcome.ToolCalls);
        Assert.Contains("读到了 5 行", outcome.Reply.Plan!);
    }

    [Fact]
    public async Task 工具结果会回灌给模型()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range")),
            Says("好"));

        await Run(Runner(client), Ok());

        // 第二次调用时，消息里必须有一条 tool 结果，且 tool_call_id 对得上
        var second = client.SeenMessages[1];
        var toolMessage = second.Single(m => m.Role == ChatMessage.Tool);
        Assert.Equal("c1", toolMessage.ToolCallId);
        Assert.Contains("\"ok\":true", toolMessage.Content);

        // assistant 那条要带上原始的 tool_calls，否则部分端点会 400
        var assistant = second.Single(m => m.Role == ChatMessage.Assistant);
        Assert.Single(assistant.ToolCalls!);
        Assert.Equal("read_range", assistant.ToolCalls![0].Name);
    }

    [Fact]
    public async Task 工具失败不会终止循环而是让模型重试()
    {
        var attempt = 0;
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range")),
            Calls(Call("c2", "read_list")),
            Says("换了方法成功"));

        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            attempt++;
            return Task.FromResult(attempt == 1
                ? ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "地址不合法", "用 A1:B2 这种")
                : ToolEnvelope.Success(call.Name, ["ok"]));
        });

        Assert.True(outcome.Reply.Ok);
        Assert.Equal(2, outcome.ToolCalls);
        Assert.Contains("换了方法成功", outcome.Reply.Plan!);
    }

    [Fact]
    public async Task need_confirm会立刻停下()
    {
        // 参数必须合法：参数体检在派发前就把坏参数拦下，这里要测的是"工具回了 need_confirm 之后停不停"
        var client = new ScriptedClient(
            Calls(Call("c1", "write_range", "{\"address\":\"A1\",\"values\":[[\"x\"]]}")));
        var dispatched = 0;

        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            dispatched++;
            return Task.FromResult(ToolEnvelope.Failure(
                ErrorCodes.NeedConfirm, "A1 已有内容", "先问用户"));
        });

        Assert.Equal(1, dispatched);
        Assert.Equal(ErrorCodes.NeedConfirm, outcome.Reply.Code);
        Assert.Contains("先问用户", outcome.Reply.Suggestion);
    }

    [Fact]
    public async Task 同一层重试超限就停()
    {
        // 一直给语义错，第 4 次必须停（语义层额度 3）
        var client = new ScriptedClient(Calls(Call("c1", "read_range")));
        var dispatched = 0;

        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            dispatched++;
            return Task.FromResult(ToolEnvelope.Failure(ErrorCodes.InvalidRange, "越界"));
        });

        Assert.Equal(4, dispatched);   // 第 1 次 + 3 次重试
        Assert.Equal(ErrorCodes.InvalidRange, outcome.Reply.Code);
    }

    [Fact]
    public async Task 一次返回多个工具调用会按顺序全部派发()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range"), Call("c2", "list_sheets")),
            Says("都读完了"));

        var seen = new List<string>();
        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            seen.Add(call.Name);
            return Task.FromResult(ToolEnvelope.Success(call.Name, ["ok"]));
        });

        Assert.Equal(["read_range", "list_sheets"], seen);
        Assert.Equal(2, outcome.ToolCalls);
    }

    [Fact]
    public async Task 步数用完时不给工具并要求收尾()
    {
        // 每一步都要求读一个新区域，永远不停 —— 必须被步数上限挡住。
        // 每次回**不同**的内容：回同一份会被无进展检测（StallAbortAt=12）先拦住，
        // 那测的就不是"预算用完"这件事了。
        var client = new RestlessClient();
        var dispatched = 0;

        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            dispatched++;
            return Task.FromResult(ToolEnvelope.Success(call.Name, ["ok " + dispatched]));
        });

        // 12 步跑满后，模型还想调工具也不能再派 —— 必须断开，否则循环永远出不去
        Assert.Equal(AgentPolicy.DefaultMaxSteps, dispatched);
        Assert.True(outcome.OutOfSteps);
        Assert.False(outcome.Reply.Ok);
        Assert.Contains("step_budget_exhausted", outcome.Reply.Warnings!);
        Assert.Equal(ErrorCodes.Timeout, outcome.Reply.Code);
    }

    [Fact]
    public async Task 模型可重试错误会自动重试()
    {
        var outcome = await Run(Runner(new FlakyClient()), Ok());

        Assert.True(outcome.Reply.Ok);
        Assert.Contains("好了", outcome.Reply.Plan!);
    }

    [Fact]
    public async Task 模型彻底失败时返回失败信封而不是抛异常()
    {
        var failing = new FailingClient();

        var outcome = await Runner(failing).RunAsync("x", null, Ok(), null, CancellationToken.None);

        Assert.False(outcome.Reply.Ok);
        Assert.Equal(ErrorCodes.Internal, outcome.Reply.Code);
        Assert.Contains("key", outcome.Reply.Suggestion);
    }

    private sealed class FailingClient : IChatClient
    {
        public Task<ModelTurn> CompleteAsync(IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct) =>
            throw new ModelException("invalid api key", retryable: false, code: "auth");
    }

    [Fact]
    public async Task 改完没跑check会挂警告但不阻断()
    {
        // 显式 dry_run=false：默认预演不算改动，这条测的是"真落了盘但没 check"
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[],"dry_run":false}""")),
            Says("改好了"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok, "不阻断：模型说完成就让它完成");
        Assert.Contains("unchecked_changes", outcome.Reply.Warnings!);
        Assert.True(outcome.Reply.Detail!["unchecked_changes"]!.GetValue<bool>());
    }

    [Fact]
    public async Task 改完跑过check就不再挂警告()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[],"dry_run":false}""")),
            Calls(Call("c2", "check_workbook")),
            Says("改好了，检查通过"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok);
        Assert.True(outcome.Reply.Warnings is null || !outcome.Reply.Warnings.Contains("unchecked_changes"));
        Assert.False(outcome.Reply.Detail!["unchecked_changes"]!.GetValue<bool>());
    }

    [Fact]
    public async Task 只读不写不会挂警告()
    {
        var client = new ScriptedClient(Calls(Call("c1", "read_range")), Says("读完了"));

        var outcome = await Run(Runner(client), Ok());

        Assert.True(outcome.Reply.Ok);
        Assert.False(outcome.Reply.Detail!["unchecked_changes"]!.GetValue<bool>());
    }

    [Fact]
    public async Task 回灌结果保留tsv但压缩字段名()
    {
        var envelope = ToolEnvelope.Success("read_range", ["5 行 × 3 列"], new JsonObject
        {
            ["rows"] = 5,
            ["cols"] = 3,
            ["tsv"] = "a\tb\tc\n",
        });

        var compact = ChatRunner.Compact(envelope);

        Assert.Contains("\"tsv\"", compact);
        Assert.Contains("a\\tb", compact);
        Assert.Contains("\"ok\":true", compact);
        // 压缩后不应出现完整信封里才有的冗余字段
        Assert.DoesNotContain("\"warnings\"", compact);
    }

    [Fact]
    public async Task 失败信封的fix字段承载suggestion()
    {
        var compact = ChatRunner.Compact(ToolEnvelope.Failure(
            ErrorCodes.InvalidRange, "越界了", "用 read_used_range 取范围"));

        Assert.Contains("\"fix\"", compact);
        Assert.Contains("read_used_range", compact);
        Assert.Contains("\"ok\":false", compact);
    }

    /* ── 历史压缩：必须发生在第一次正文调用之前，且摘要只调一次 ────────── */

    [Fact]
    public async Task 长历史在第一次正文请求前被折叠()
    {
        // 60 轮 × 3000 字 ≈ 540KB（中文 3 字节/字），远超 128KB 阈值
        var history = new List<ChatTurn>();
        for (var i = 0; i < 60; i++)
        {
            history.Add(new ChatTurn { Role = "user", Content = $"第 {i} 问：{new string('长', 1500)}", Seq = i * 2 });
            history.Add(new ChatTurn { Role = "assistant", Content = $"第 {i} 答：{new string('长', 1500)}", Seq = i * 2 + 1 });
        }

        // 第 1 次调用是摘要，第 2 次才是正文——顺序反了说明接线位置错了
        var client = new ScriptedClient(Says("用户要把表头加粗"), Says("2 行 2 列"));

        var outcome = await Runner(client).RunAsync(
            "把表头加粗", null, Ok(), null, CancellationToken.None, history: history);

        Assert.Equal(2, client.Calls);

        // 第 0 次是摘要请求：system 是摘要指令，内容是被拍平的旧段
        Assert.Contains(client.SeenMessages[0], m => m.Content == ContextCompactor.Instruction);

        // 第 1 次才是正文请求：里面有摘要消息，且不再带摘要指令
        var body = client.SeenMessages[1];
        Assert.Contains(body, m => m.Content?.Contains(ContextCompactor.SummaryPrefix) == true);
        Assert.DoesNotContain(body, m => m.Content == ContextCompactor.Instruction);
        Assert.True(outcome.Reply.Ok);
    }

    [Fact]
    public async Task 短历史不触发摘要调用()
    {
        var history = new List<ChatTurn>
        {
            new() { Role = "user", Content = "上一轮问的", Seq = 0 },
            new() { Role = "assistant", Content = "上一轮答的", Seq = 1 },
        };

        var client = new ScriptedClient(Says("2 行 2 列"));

        var outcome = await Runner(client).RunAsync(
            "继续", null, Ok(), null, CancellationToken.None, history: history);

        Assert.Equal(1, client.Calls);
        Assert.True(outcome.Reply.Ok);
    }

    /* ── 参数体检：坏参数不派发，把可执行的纠正回灌给模型 ──────────── */

    [Fact]
    public async Task 参数被截断时不派发工具且把纠正回灌()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range", "{\"range\":\"A1:B2\",\"ro")),
            Says("这个表 2 行 2 列"));
        var dispatched = 0;

        var outcome = await Runner(client).RunAsync(
            "读一下 B2", null,
            (call, _, _) =>
            {
                dispatched++;
                return Task.FromResult(ToolEnvelope.Success(call.Name));
            },
            null, CancellationToken.None);

        Assert.Equal(0, dispatched);
        Assert.Equal(2, client.Calls);
        Assert.True(outcome.Reply.Ok);
        // 模型第二轮看到的必须是"不是合法 JSON"，而不是工具内部的反序列化异常——后者它看不懂
        Assert.Contains(client.SeenMessages[1], m =>
            m.Role == ChatMessage.Tool && m.Content is not null && m.Content.Contains("不是合法 JSON"));
    }

    [Fact]
    public async Task 缺必填字段时不派发工具()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", "{}")),
            Says("这个表 2 行 2 列"));
        var dispatched = 0;

        var outcome = await Runner(client).RunAsync(
            "读一下 B2", null,
            (call, _, _) =>
            {
                dispatched++;
                return Task.FromResult(ToolEnvelope.Success(call.Name));
            },
            null, CancellationToken.None);

        Assert.Equal(0, dispatched);
        Assert.True(outcome.Reply.Ok);
        Assert.Contains(client.SeenMessages[1], m =>
            m.Role == ChatMessage.Tool && m.Content is not null && m.Content.Contains("缺必填"));
    }

    /* ── 步骤轨迹：界面上「已完成 · N 个步骤」的那几行 ───────── */

    private static Task<ChatOutcome> RunWithSteps(
        ChatRunner runner,
        Func<ToolCall, int, CancellationToken, Task<ToolEnvelope>> dispatch,
        List<AgentStep> steps)
        => runner.RunAsync("做点事", null, dispatch, null, CancellationToken.None,
            onStep: step =>
            {
                steps.Add(step);
                return Task.CompletedTask;
            });

    [Fact]
    public async Task 每次工具调用先推running再推done()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range", """{"sheet":"Sheet1","address":"A1:B2"}""")),
            Says("这个表 2 行 2 列"));
        var steps = new List<AgentStep>();

        var outcome = await RunWithSteps(Runner(client), Ok(), steps);

        // 一次调用两条事件：沙漏先出现，执行完原地换成勾
        Assert.Equal(2, steps.Count);
        Assert.Equal(AgentStepStatus.Running, steps[0].Status);
        Assert.Equal(string.Empty, steps[0].Output);
        Assert.Equal(AgentStepStatus.Done, steps[1].Status);

        // 两次事件的 Index 必须相同——界面靠它找到"同一行"去替换，而不是追加一行
        Assert.Equal(steps[0].Index, steps[1].Index);

        // 标题与摘要是中文，界面不自己拼词
        Assert.Equal("读取范围", steps[1].Title);
        Assert.Equal("Sheet1!A1:B2", steps[1].Args);
        Assert.False(string.IsNullOrWhiteSpace(steps[1].Output));
    }

    [Fact]
    public async Task 工具失败时这一行的终态是error()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "read_range", """{"address":"A1:B2"}""")),
            Says("没读到，换个区域"));
        var steps = new List<AgentStep>();

        await RunWithSteps(Runner(client), (call, _, _) => Task.FromResult(
            ToolEnvelope.Failure(ErrorCodes.InvalidArgs, "区域越界", "改用 A1:B2")), steps);

        var done = steps[steps.Count - 1];
        Assert.Equal(AgentStepStatus.Error, done.Status);
        Assert.StartsWith("失败：区域越界", done.Output, StringComparison.Ordinal);
        Assert.Contains("建议：改用 A1:B2", done.Output, StringComparison.Ordinal);
    }

    [Fact]
    public async Task trace与工具调用数一致且序号连续()
    {
        var client = new ScriptedClient(
            Calls(
                Call("c1", "list_sheets"),
                Call("c2", "read_used_range", """{"sheet":"Sheet1"}"""),
                Call("c3", "check_workbook")),
            Says("三张表都看过了"));

        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(3, outcome.ToolCalls);
        Assert.Equal(3, outcome.Trace.Count);
        Assert.Equal(new[] { 0, 1, 2 }, outcome.Trace.Select(s => s.Index).ToArray());
        Assert.All(outcome.Trace, s => Assert.Equal(AgentStepStatus.Done, s.Status));
        Assert.Equal("列出工作表", outcome.Trace[0].Title);
    }

    [Fact]
    public async Task 没有工具调用时trace为空()
    {
        var outcome = await Run(Runner(new ScriptedClient(Says("这个表 2 行 2 列"))), Ok());

        Assert.Empty(outcome.Trace);
    }

    [Fact]
    public async Task 界面回调抛异常不中断对话()
    {
        // 面板关掉/WebView 崩了都可能让推送失败。回调挂掉不能把用户这一轮也弄丢。
        var client = new ScriptedClient(
            Calls(Call("c1", "list_sheets")),
            Says("只有一张表"));

        var outcome = await Runner(client).RunAsync("做点事", null, Ok(), null, CancellationToken.None,
            onStep: _ => throw new InvalidOperationException("面板没了"));

        Assert.True(outcome.Reply.Ok);
        Assert.Single(outcome.Trace);
    }

    /* ── token 用量：多步任务是全部轮次之和 ─────────────── */

    [Fact]
    public async Task token按全部轮次累加而不是只算最后一轮()
    {
        var client = new ScriptedClient(
            new ModelTurn
            {
                ToolCalls = [Call("c1", "read_range", """{"address":"A1:B2"}""")],
                FinishReason = "tool_calls",
                PromptTokens = 1200,
                CompletionTokens = 40,
            },
            new ModelTurn
            {
                ToolCalls = [Call("c2", "read_range", """{"address":"C1:D2"}""")],
                FinishReason = "tool_calls",
                PromptTokens = 1800,
                CompletionTokens = 60,
            },
            new ModelTurn { Content = "两块都读完了", PromptTokens = 2000, CompletionTokens = 120 });

        var outcome = await Run(Runner(client), Ok());

        // 只报最后一轮就是 2000/120，最贵的前两轮全漏了
        Assert.Equal(5000, outcome.PromptTokens);
        Assert.Equal(220, outcome.CompletionTokens);
    }

    [Fact]
    public async Task 供应商不给用量时是null不是零()
    {
        var outcome = await Run(Runner(new ScriptedClient(Says("这个表 2 行 2 列"))), Ok());

        // null = 不知道，0 = 真的没用。界面据此决定显不显示 chip
        Assert.Null(outcome.PromptTokens);
        Assert.Null(outcome.CompletionTokens);
    }

    /* ── 被输出上限截断：答复自己得说出来 ─────────────── */

    [Fact]
    public async Task 答复被长度限制截断时末尾加说明并留痕()
    {
        var client = new ScriptedClient(new ModelTurn
        {
            Content = "这个表一共 174 行，其中前 40 行是明细，后面",
            FinishReason = "length",
        });

        var outcome = await Run(Runner(client), Ok());
        var text = Assert.Single(outcome.Reply.Plan!);

        // 半句话 + 一句"这是被截断的"，不能把半句话当完整答复交出去
        Assert.StartsWith("这个表一共 174 行", text, StringComparison.Ordinal);
        Assert.Contains(Prompts.TruncatedNote, text, StringComparison.Ordinal);

        Assert.Contains("truncated", outcome.Reply.Warnings!);
        Assert.True(outcome.Reply.Detail!["truncated"]!.GetValue<bool>());

        // 截断不是"没干完活"，不该顺手挂上 out_of_steps
        Assert.DoesNotContain("out_of_steps", outcome.Reply.Warnings!);
    }

    [Fact]
    public async Task 预算全烧在思考上一个字都没有时也说清是截断()
    {
        // 推理模型烧光输出预算、finish_reason=length 且 content 为空：
        // 只回「没有返回内容」会让人以为插件坏了
        var client = new ScriptedClient(new ModelTurn { Content = null, FinishReason = "length" });

        var outcome = await Run(Runner(client), Ok());
        var text = Assert.Single(outcome.Reply.Plan!);

        Assert.Contains(Prompts.NoReply, text, StringComparison.Ordinal);
        Assert.Contains(Prompts.TruncatedNote, text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task 正常结束时不加截断说明()
    {
        var outcome = await Run(Runner(new ScriptedClient(
            new ModelTurn { Content = "这个表 2 行 2 列", FinishReason = "stop" })), Ok());

        Assert.DoesNotContain(Prompts.TruncatedNote, outcome.Reply.Plan![0], StringComparison.Ordinal);
        Assert.False(outcome.Reply.Detail!["truncated"]!.GetValue<bool>());
    }

    /* ── 写批汇总：界面「已应用 N 项修改 [撤销]」的数据源 ── */

    /// <summary>造一个"真落了盘"的写工具回包（形状与 ExcelOps / WordOps 一致）。</summary>
    private static ToolEnvelope Wrote(int applied, string batch, int overwrote = 0, bool truncated = false)
    {
        var detail = new JsonObject
        {
            ["applied_ops"] = applied,
            ["undo_records"] = applied,
            ["journal"] = batch,
        };

        if (overwrote > 0)
        {
            var list = new JsonArray();
            for (var i = 1; i <= overwrote; i++) list.Add(i);
            detail["overwrote"] = list;
        }

        if (truncated) detail["undo_truncated"] = true;

        return ToolEnvelope.Success("apply_ops", ["已执行 " + applied + " 条 op"], detail);
    }

    [Fact]
    public async Task 写批进回包给撤销按钮用()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[{"op":"set_cell","address":"A1","value":1}]}""")),
            Says("A1 已经改好了"));

        var outcome = await Run(Runner(client), (call, _, _) =>
            Task.FromResult(Wrote(3, "pane-20261111-100000:3", overwrote: 2)));

        Assert.True(outcome.Reply.Ok);
        Assert.Equal(new[] { "pane-20261111-100000:3" }, outcome.WriteBatches);
        Assert.Equal(3, outcome.AppliedOps);
        Assert.Equal(2, outcome.OverwroteOps);
        Assert.False(outcome.UndoTruncated);
    }

    [Fact]
    public async Task 有宿主撤销批号时优先用它()
    {
        /* Word 的宿主撤销批号能退结构性改动（删段 / 删表行列 / 接受修订），journal 的 task_id
         * 退不了；所以两个都在时优先宿主批号。**只给一个**——两个都发，面板会把同一批退两遍。 */
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[{"op":"delete_paragraphs","paragraphs":[3]}]}""")),
            Says("第 3 段删掉了"));

        var outcome = await Run(Runner(client), (call, _, _) => Task.FromResult(
            ToolEnvelope.Success(call.Name, ["已执行 1 条 op"], new JsonObject
            {
                ["applied_ops"] = 1,
                ["undo_records"] = 1,
                ["journal"] = "word-20261111-120000:1",
                ["host_undo_id"] = "word-host-20261111-120000-001",
            })));

        Assert.Equal(new[] { "word-host-20261111-120000-001" }, outcome.WriteBatches);
    }

    [Fact]
    public async Task 一轮落了多批时按顺序全记下来()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[{"op":"set_cell","address":"A1","value":1}]}""")),
            Calls(Call("c2", "apply_ops", """{"ops":[{"op":"set_cell","address":"A2","value":2}]}""")),
            Says("两处都改好了"));

        var n = 0;
        var outcome = await Run(Runner(client), (call, _, _) =>
        {
            n++;
            return Task.FromResult(Wrote(n, "pane-b" + n + ":1", overwrote: 1));
        });

        // 退一批不等于全退，所以两条都要留着——界面按这个顺序从后往前撤
        Assert.Equal(new[] { "pane-b1:1", "pane-b2:1" }, outcome.WriteBatches);
        Assert.Equal(3, outcome.AppliedOps);
        Assert.Equal(2, outcome.OverwroteOps);
    }

    [Fact]
    public async Task 预演不进撤销列表()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[],"dry_run":true}""")),
            Says("这是预演，一个格子都没动"));

        var outcome = await Run(Runner(client), (call, _, _) => Task.FromResult(
            ToolEnvelope.Success(call.Name, ["预演"], new JsonObject
            {
                ["dry_run"] = true,
                ["estimated_undo_records"] = 3,
            })));

        // 没落盘就没有可撤的东西，界面不该挂撤销按钮
        Assert.Empty(outcome.WriteBatches);
        Assert.Equal(0, outcome.AppliedOps);
    }

    [Fact]
    public async Task 快照被截断时标记撤不回来()
    {
        var client = new ScriptedClient(
            Calls(Call("c1", "apply_ops", """{"ops":[{"op":"fill_range","source":"A1","target":"A1:Z20000"}]}""")),
            Says("填好了"));

        var outcome = await Run(Runner(client), (call, _, _) =>
            Task.FromResult(Wrote(1, "pane-big:1", truncated: true)));

        // 超 2000 格时 before 是空的：这批退不回来，界面要如实说而不是挂个假按钮
        Assert.True(outcome.UndoTruncated);
        Assert.Single(outcome.WriteBatches);
    }

    /* ── 空结果自动重试 1 次（空 assistant 文本会毒化后续轮次） ── */

    [Fact]
    public async Task 空回复自动重试一次_正常答复照常收尾()
    {
        var client = new ScriptedClient(new ModelTurn { Content = "" }, Says("这个表 174 行、10 列"));
        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(2, client.Calls);
        Assert.Equal("这个表 174 行、10 列", Assert.Single(outcome.Reply.Plan!));
        Assert.Contains(client.SeenMessages[1], m => (m.Content ?? "").Contains("重新作答"));
    }

    [Fact]
    public async Task 空回复只重试一次_再空就兜底不会死循环()
    {
        var client = new ScriptedClient(new ModelTurn { Content = "" });
        var outcome = await Run(Runner(client), Ok());

        Assert.Equal(2, client.Calls);
        Assert.Contains(Prompts.NoReply, string.Join(" ", outcome.Reply.Plan!));
    }
}
