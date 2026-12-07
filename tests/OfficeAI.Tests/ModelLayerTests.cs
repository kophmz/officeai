using OfficeAI.Core.Model;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// 模型层的纯逻辑：配置自检、重试分层、响应解析、请求形状。
/// 全部不碰网络——用假的 HttpMessageHandler 断言"发出去的报文是什么样"，
/// 这样才能在没 key、没网的情况下保证协议不出错。
/// </summary>
public sealed class ModelLayerTests
{
    private static ModelConfig Config(
        string baseUrl = "https://api.deepseek.com/v1",
        string key = "sk-test",
        bool offline = false) => new()
        {
            BaseUrl = baseUrl,
            Model = "deepseek-chat",
            ApiKey = key,
            OfflineMode = offline,
        };

    // ── 配置自检 ──────────────────────────────────────────

    [Fact]
    public void 离线模式配远程端点必须拒绝()
    {
        var problem = Config(offline: true).Validate();

        Assert.NotNull(problem);
        Assert.Contains("OFFLINE", problem);
    }

    [Fact]
    public void 离线模式配本地端点可以()
    {
        Assert.Null(Config("http://127.0.0.1:8000/v1", key: "", offline: true).Validate());
    }

    [Fact]
    public void 远程端点缺key要明确报出来()
    {
        var problem = Config(key: "").Validate();

        Assert.NotNull(problem);
        Assert.Contains("key", problem);
    }

    [Fact]
    public void 本地端点不需要key()
    {
        Assert.Null(Config("http://localhost:8000/v1", key: "").Validate());
    }

    [Fact]
    public void 摘要里绝不能出现key()
    {
        var secret = "sk-绝密-1234567890";
        var json = System.Text.Json.JsonSerializer.Serialize(
            Config(key: secret).Describe(), OfficeAI.Contracts.JsonConfig.Options);

        Assert.DoesNotContain(secret, json);
        Assert.Contains("\"has_key\":true", json);
    }

    // ── 重试分层 ──────────────────────────────────────────

    [Fact]
    public void 各层的重试额度不同()
    {
        Assert.Equal(2, AgentPolicy.LimitFor(FailureLayer.Syntax));
        Assert.Equal(3, AgentPolicy.LimitFor(FailureLayer.Semantic));
        Assert.Equal(2, AgentPolicy.LimitFor(FailureLayer.Result));
    }

    [Fact]
    public void 语法错重试两次后就不再试()
    {
        var policy = new AgentPolicy();

        Assert.True(policy.RecordFailure(ErrorCodes.InvalidArgs, out _));
        Assert.True(policy.RecordFailure(ErrorCodes.InvalidArgs, out _));
        Assert.False(policy.RecordFailure(ErrorCodes.InvalidArgs, out var reason));
        Assert.Contains("Syntax", reason);
    }

    [Fact]
    public void 语义错给三次机会而语法错只有两次()
    {
        var syntax = new AgentPolicy();
        syntax.RecordFailure(ErrorCodes.InvalidArgs, out _);
        syntax.RecordFailure(ErrorCodes.InvalidArgs, out _);
        Assert.False(syntax.RecordFailure(ErrorCodes.InvalidArgs, out _));

        var semantic = new AgentPolicy();
        Assert.True(semantic.RecordFailure(ErrorCodes.InvalidRange, out _));
        Assert.True(semantic.RecordFailure(ErrorCodes.InvalidRange, out _));
        Assert.True(semantic.RecordFailure(ErrorCodes.InvalidRange, out _));
        Assert.False(semantic.RecordFailure(ErrorCodes.InvalidRange, out _));
    }

    [Theory]
    [InlineData(ErrorCodes.NeedConfirm)]
    [InlineData(ErrorCodes.CellLocked)]
    [InlineData(ErrorCodes.Unsupported)]
    public void 要人处理的错误不许自动重试(string code)
    {
        var policy = new AgentPolicy();

        Assert.False(policy.RecordFailure(code, out var reason));
        Assert.False(string.IsNullOrWhiteSpace(reason));
        Assert.Equal(0, policy.AttemptsFor(AgentPolicy.Classify(code)));
    }

    [Fact]
    public void 步数上限是40且用完就停()
    {
        // 40 不是拍的：见 AgentPolicy.DefaultMaxSteps 的注释（12 在多表任务上实测不够，
        // "继续"之后预算重置、又从第一张表读起）。改这个数字要同时改这里。
        Assert.Equal(40, AgentPolicy.DefaultMaxSteps);

        var policy = new AgentPolicy();

        for (var i = 0; i < AgentPolicy.DefaultMaxSteps; i++) Assert.True(policy.TryConsume());

        Assert.True(policy.Exhausted);
        Assert.False(policy.TryConsume());
        Assert.Equal(0, policy.Remaining);
    }

    [Fact]
    public void 分层计数彼此独立()
    {
        var policy = new AgentPolicy();

        policy.RecordFailure(ErrorCodes.InvalidArgs, out _);
        policy.RecordFailure(ErrorCodes.InvalidRange, out _);

        Assert.Equal(1, policy.AttemptsFor(FailureLayer.Syntax));
        Assert.Equal(1, policy.AttemptsFor(FailureLayer.Semantic));
        Assert.Equal(0, policy.AttemptsFor(FailureLayer.Result));
    }

    // ── 响应解析 ──────────────────────────────────────────

    [Fact]
    public void 解析带工具调用的响应()
    {
        const string body = """
        {"choices":[{"message":{"role":"assistant","content":null,
          "tool_calls":[{"id":"call_1","type":"function",
            "function":{"name":"read_range","arguments":"{\"sheet\":\"Sheet1\"}"}}]},
          "finish_reason":"tool_calls"}],
         "usage":{"prompt_tokens":120,"completion_tokens":30}}
        """;

        var turn = ChatClient.ParseTurn(body);

        Assert.True(turn.WantsTools);
        Assert.Single(turn.ToolCalls);
        Assert.Equal("read_range", turn.ToolCalls[0].Name);
        Assert.Equal("{\"sheet\":\"Sheet1\"}", turn.ToolCalls[0].ArgumentsJson);
        Assert.Null(turn.Content);
        Assert.Equal(120, turn.PromptTokens);
    }

    [Fact]
    public void arguments是对象时也要接住()
    {
        // 不同兼容实现不一致：有的把 arguments 给成对象而不是字符串
        const string body = """
        {"choices":[{"message":{"role":"assistant","content":null,
          "tool_calls":[{"id":"c1","type":"function",
            "function":{"name":"read_range","arguments":{"sheet":"S"}}}]}}]}
        """;

        var turn = ChatClient.ParseTurn(body);

        Assert.Contains("\"sheet\"", turn.ToolCalls[0].ArgumentsJson);
    }

    [Fact]
    public void 纯文本响应()
    {
        const string body = """
        {"choices":[{"message":{"role":"assistant","content":"改好了"},"finish_reason":"stop"}]}
        """;

        var turn = ChatClient.ParseTurn(body);

        Assert.False(turn.WantsTools);
        Assert.Equal("改好了", turn.Content);
    }

    [Fact]
    public void 没有choices要报可重试的错()
    {
        var ex = Assert.Throws<ModelException>(() => ChatClient.ParseTurn("""{"error":{"message":"x"}}"""));

        Assert.True(ex.Retryable);
    }

    [Fact]
    public void 不是JSON也报可重试的错()
    {
        var ex = Assert.Throws<ModelException>(() => ChatClient.ParseTurn("<html>502</html>"));

        Assert.True(ex.Retryable);
        Assert.Equal("bad_response", ex.Code);
    }

    // ── 请求形状 ──────────────────────────────────────────

    private sealed class StubHandler(string responseBody, int status = 200) : HttpMessageHandler
    {
        public string? Body { get; private set; }
        public string? Authorization { get; private set; }
        public string? Path { get; private set; }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Body = request.Content is null ? null : await request.Content.ReadAsStringAsync(ct);
            Authorization = request.Headers.Authorization?.ToString();
            Path = request.RequestUri?.AbsolutePath;

            return new HttpResponseMessage((System.Net.HttpStatusCode)status)
            {
                Content = new StringContent(responseBody, System.Text.Encoding.UTF8, "application/json"),
            };
        }
    }

    private static ChatClient Client(StubHandler handler, ModelConfig? config = null) =>
        new(new ModelSettings(TestLog.Instance, config ?? Config()),
            new HttpClient(handler), TestLog.Instance);

    [Fact]
    public async Task 请求体含tools与tool_choice且温度为0()
    {
        var handler = new StubHandler("""{"choices":[{"message":{"content":"ok"}}]}""");
        var tools = new System.Text.Json.Nodes.JsonArray(new System.Text.Json.Nodes.JsonObject
        {
            ["type"] = "function",
            ["function"] = new System.Text.Json.Nodes.JsonObject { ["name"] = "read_range" },
        });

        await Client(handler).CompleteAsync(
            [ChatMessage.SystemPrompt("sys"), ChatMessage.UserSays("读 A1")], tools, null, CancellationToken.None);

        Assert.Equal("/v1/chat/completions", handler.Path);
        Assert.Equal("Bearer sk-test", handler.Authorization);

        using var doc = System.Text.Json.JsonDocument.Parse(handler.Body!);
        var root = doc.RootElement;
        Assert.Equal("deepseek-chat", root.GetProperty("model").GetString());
        Assert.Equal(0, root.GetProperty("temperature").GetDouble());
        Assert.Equal("auto", root.GetProperty("tool_choice").GetString());
        Assert.Equal(1, root.GetProperty("tools").GetArrayLength());
        Assert.False(root.GetProperty("stream").GetBoolean());
    }

    [Fact]
    public async Task 工具消息带tool_call_id且assistant的arguments是字符串()
    {
        var handler = new StubHandler("""{"choices":[{"message":{"content":"ok"}}]}""");

        await Client(handler).CompleteAsync(
        [
            ChatMessage.SystemPrompt("sys"),
            ChatMessage.UserSays("改价格"),
            ChatMessage.AssistantSaid(null, [new ToolCall("call_9", "read_range", "{\"address\":\"A1\"}")]),
            ChatMessage.ToolResult("call_9", """{"ok":true}"""),
        ], null, null, CancellationToken.None);

        using var doc = System.Text.Json.JsonDocument.Parse(handler.Body!);
        var messages = doc.RootElement.GetProperty("messages");

        var assistant = messages[2];
        Assert.Equal("assistant", assistant.GetProperty("role").GetString());
        var call = assistant.GetProperty("tool_calls")[0];
        // 协议要求 arguments 是 JSON **字符串**，写成对象是常见 400
        Assert.Equal(System.Text.Json.JsonValueKind.String, call.GetProperty("function").GetProperty("arguments").ValueKind);

        var tool = messages[3];
        Assert.Equal("tool", tool.GetProperty("role").GetString());
        Assert.Equal("call_9", tool.GetProperty("tool_call_id").GetString());

        // 没有 tools 时不许下发 tool_choice，否则部分端点会 400
        Assert.False(doc.RootElement.TryGetProperty("tool_choice", out _));
    }

    [Fact]
    public async Task 限流可重试而鉴权失败不可重试()
    {
        var limited = new StubHandler("""{"error":{"message":"rate limited","code":"rate_limit"}}""", 429);
        var ex429 = await Assert.ThrowsAsync<ModelException>(() =>
            Client(limited).CompleteAsync([ChatMessage.UserSays("x")], null, null, CancellationToken.None));
        Assert.True(ex429.Retryable);
        Assert.Contains("rate limited", ex429.Message);

        var denied = new StubHandler("""{"error":{"message":"invalid api key"}}""", 401);
        var ex401 = await Assert.ThrowsAsync<ModelException>(() =>
            Client(denied).CompleteAsync([ChatMessage.UserSays("x")], null, null, CancellationToken.None));
        Assert.False(ex401.Retryable);
    }

    [Fact]
    public void 系统提示含八条铁律的关键词()
    {
        var prompt = Prompts.SystemPrompt;

        Assert.Contains("先读后写", prompt);
        Assert.Contains("写操作直接提交，工具会先替你校验", prompt);
        Assert.Contains("不要为了\"看一眼\"额外跑一趟 dry_run", prompt);

        /* 铁律 3 在 ADR-049 掉头了：从"要覆盖必须先问人"改成"覆盖直接改、靠撤销兜底"。
         * 断言跟着改，否则测试会替旧行为站岗——而旧行为正是用户要拆掉的东西。 */
        Assert.Contains("覆盖已有内容不用问，直接改", prompt);
        Assert.Contains("删工作表 / 删表格行", prompt);

        Assert.Contains("失败不许绕过", prompt);
        Assert.Contains("一批只做一件事", prompt);
        Assert.Contains("说完成之前先跑 check_workbook", prompt);
        Assert.Contains("按原值算新值就写公式", prompt);

        // 上下文只是追加，不能改写铁律
        Assert.StartsWith(prompt, Prompts.SystemPromptWith("活动表 Sheet2"));
        Assert.Contains("活动表 Sheet2", Prompts.SystemPromptWith("活动表 Sheet2"));
    }

    [Fact]
    public void Word提示词讲段落索引且交代真实写能力()
    {
        var prompt = Prompts.SystemPromptWord;

        // 寻址方式必须是段落索引——这是和 Excel 唯一的、也是最容易串的地方
        Assert.Contains("段落索引", prompt);
        Assert.Contains("read_document", prompt);
        Assert.Contains("read_blocks", prompt);
        Assert.Contains("word_probe", prompt);

        // 写工具已经接上：提示词必须点名它，且把"先规划再落盘"和结构 op 的次序讲清，
        // 否则模型会自己发明一个 op 名，或者把插段混进改格式的批里
        Assert.Contains("word_apply_ops", prompt);
        Assert.Contains("直接提交，工具会先校验", prompt);
        // ADR-050：Word 写批的确认闸门已拆完——不许再冒出「先问人」的旧口径，
        // 结构类改动靠宿主撤销（回执的 host_undo_id）退回来
        Assert.Contains("一律不问人", prompt);
        Assert.Contains(WordUndoUnit.HostIdKey, prompt);
        Assert.DoesNotContain("回 need_confirm", prompt);
        Assert.Contains("结构性 op 必须是本批最后一条", prompt);

        // 收尾判据：改完要跑 check_document，否则"弄好了"没有可观测依据
        Assert.Contains("check_document", prompt);

        // 完成态判据必须在：预演不算改动
        Assert.Contains("传了 dry_run=true 的预演不算改动", prompt);

        // 不能是 Excel 那份（漏了这条，把两份接反了测试也照样绿）
        Assert.DoesNotContain("A1 记法", prompt);
        Assert.DoesNotContain("commit_mode", prompt);
        Assert.DoesNotContain("列宽", prompt.Split("## 别和 Excel 混")[0]);

        // Word 早已是纯 COM 加载项（ADR-028）。残留 Office.js 时代的口径会直接带偏模型：
        // 让它去探不存在的 API 版本矩阵、或以为目录能力取决于"网页版宿主"。
        Assert.DoesNotContain("WordApi", prompt);
        Assert.DoesNotContain("body.paragraphs", prompt);
        Assert.DoesNotContain("网页版宿主", prompt);
        Assert.Contains("Document.Paragraphs", prompt);
        // ADR-038：真机证实 Add 当场生成条目，旧口径「只插入不刷新」是假话，已改成
        // 「标题改动后用 update_fields 刷新」；这里同时钉住不许把旧口径写回来。
        Assert.DoesNotContain("只插入不刷新", prompt);
        Assert.Contains("插完当场就生成标题条目", prompt);
        Assert.Contains("update_fields", prompt);

        Assert.StartsWith(prompt, Prompts.SystemPromptWordWith("文档：可研报告；段落 42"));
        Assert.Contains("可研报告", Prompts.SystemPromptWordWith("文档：可研报告；段落 42"));
    }
}
