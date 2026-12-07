using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Core.Chat;
using OfficeAI.Core.Model;
using OfficeAI.Core.Pane;
using OfficeAI.Core.Tools;
using Xunit;

namespace OfficeAI.Tests;

/// <summary>
/// 按文档存的会话（ADR-048）。判据逐条钉住
/// `packages/project-store`：路径归一 → 稳定 chatId；一条会话一个 JSONL；
/// seq 单调；未保存→落盘重绑并可合并；清空摘映射；旧 json 迁移。
/// </summary>
public sealed class ConversationStoreTests : IDisposable
{
    private readonly string _dir;

    public ConversationStoreTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "officeai-chat-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_dir, true); } catch (Exception) { }
    }

    private ConversationStore Store() => new ConversationStore(_dir);

    [Fact]
    public void CanonicalKey_忽略大小写与斜杠差异()
    {
        var a = ConversationStore.CanonicalKey(@"C:\Work\Book.XLSX");
        var b = ConversationStore.CanonicalKey("c:/work/book.xlsx");

        Assert.Equal(a, b);
        Assert.Equal(a, ConversationStore.CanonicalKey(@"c:\WORK\Book.xlsx"));
    }

    [Fact]
    public void CanonicalKey_空路径落到unbound()
    {
        Assert.Equal("unbound", ConversationStore.CanonicalKey(null));
        Assert.Equal("unbound", ConversationStore.CanonicalKey("   "));
    }

    [Fact]
    public void HashKey_稳定且16位十六进制()
    {
        var a = ConversationStore.HashKey("c:\\a.xlsx");
        var b = ConversationStore.HashKey("c:\\a.xlsx");

        Assert.Equal(a, b);
        Assert.Equal(16, a.Length);
        Assert.NotEqual(a, ConversationStore.HashKey("c:\\b.xlsx"));
    }

    [Fact]
    public void ResolveChatId_幂等并写进索引()
    {
        var store = Store();

        var first = store.ResolveChatId(@"C:\Work\A.xlsx");
        var again = store.ResolveChatId(@"c:/work/a.XLSX");

        Assert.Equal(first, again);

        var index = JsonNode.Parse(File.ReadAllText(Path.Combine(_dir, "chat-index.json")))!;
        var map = index["chat_id_by_path"]!.AsObject();
        Assert.Equal(first, map["c:\\work\\a.xlsx"]!.GetValue<string>());
    }

    [Fact]
    public void 不同文档_不同会话()
    {
        var store = Store();

        Assert.NotEqual(store.ResolveChatId(@"C:\Work\A.xlsx"), store.ResolveChatId(@"C:\Work\B.xlsx"));
    }

    [Fact]
    public void Append写入seq与ts_一行一条()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");

        store.Append(chat, "第一句", "第一答");
        store.Append(chat, "第二句", "第二答");

        var lines = File.ReadAllLines(store.ChatPath(chat));
        Assert.Equal(4, lines.Length);

        var first = JsonNode.Parse(lines[0])!;
        var last = JsonNode.Parse(lines[3])!;

        Assert.Equal(0, first["seq"]!.GetValue<int>());
        Assert.Equal(3, last["seq"]!.GetValue<int>());
        Assert.Equal("user", first["role"]!.GetValue<string>());
        Assert.Equal("第一句", first["text"]!.GetValue<string>());

        var ts = first["ts"]!.GetValue<string>();
        Assert.EndsWith("Z", ts);
        Assert.True(DateTime.TryParse(ts, out var parsed));
        Assert.Equal(DateTimeKind.Utc, parsed.ToUniversalTime().Kind);
    }

    [Fact]
    public void Load按seq升序_并截最近若干条()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");

        for (var i = 0; i < 10; i++) store.AppendOne(chat, i % 2 == 0 ? "user" : "assistant", "第" + i + "条");

        var all = store.Load(chat);
        Assert.Equal(10, all.Count);
        Assert.Equal("第0条", all[0].Content);
        Assert.Equal("第9条", all[9].Content);

        var tail = store.Load(chat, 3);
        Assert.Equal(3, tail.Count);
        Assert.Equal("第7条", tail[0].Content);
        Assert.Equal("第9条", tail[2].Content);
    }

    [Fact]
    public void Load跳过坏行_不炸面板()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.AppendOne(chat, "user", "好行");

        var path = store.ChatPath(chat);
        File.AppendAllText(path, "{这不是 JSON\n");
        store.AppendOne(chat, "assistant", "又一条好行");

        var turns = store.Load(chat);

        Assert.Equal(2, turns.Count);
        Assert.Equal("好行", turns[0].Content);
        Assert.Equal("又一条好行", turns[1].Content);
    }

    [Fact]
    public void Rebind_未保存会话搬到真实路径()
    {
        var store = Store();
        var temp = ConversationStore.NewTempChatId();
        store.Append(temp, "未保存时问的", "答");

        store.Rebind(temp, @"C:\Work\A.xlsx");

        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        Assert.False(File.Exists(store.ChatPath(temp)));

        // Append(user, assistant) 写两条：一轮问答，不是一条
        var moved = store.Load(chat);
        Assert.Equal(2, moved.Count);
        Assert.Equal("未保存时问的", moved[0].Content);
        Assert.Equal("答", moved[1].Content);
    }

    [Fact]
    public void Rebind_目标已有会话时按seq续号合并不覆盖()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.Append(chat, "原有提问", "原有回答");

        var temp = ConversationStore.NewTempChatId();
        store.Append(temp, "临时提问", "临时回答");

        store.Rebind(temp, @"C:\Work\A.xlsx");

        var turns = store.Load(chat);
        Assert.Equal(4, turns.Count);
        Assert.Equal("原有提问", turns[0].Content);
        Assert.Equal("临时提问", turns[2].Content);
        Assert.Equal(new[] { 0, 1, 2, 3 }, turns.ConvertAll(t => t.Seq).ToArray());
    }

    [Fact]
    public void Clear删文件并摘掉路径映射()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.Append(chat, "问", "答");

        store.Clear(chat);

        Assert.False(File.Exists(store.ChatPath(chat)));

        var index = JsonNode.Parse(File.ReadAllText(Path.Combine(_dir, "chat-index.json")))!;
        Assert.Empty(index["chat_id_by_path"]!.AsObject());
    }

    /* ── 重新生成（ADR-054）：删最后一对，而不是再追加一遍 ────────────── */

    [Fact]
    public void DropLastTurn删掉最后一对问答()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.Append(chat, "第一问", "第一答");
        store.Append(chat, "第二问", "第二答");

        Assert.True(store.DropLastTurn(chat));

        var turns = store.Load(chat);
        Assert.Equal(2, turns.Count);
        Assert.Equal("第一问", turns[0].Content);
        Assert.Equal("第一答", turns[1].Content);
    }

    [Fact]
    public void DropLastTurn只删一对_更早的历史不动()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.Append(chat, "问1", "答1");
        store.Append(chat, "问2", "答2");
        store.Append(chat, "问3", "答3");

        store.DropLastTurn(chat);
        store.DropLastTurn(chat);

        var turns = store.Load(chat);
        // 三轮删两次，只剩第一轮的**一对**（user + assistant 各一条）
        Assert.Equal(2, turns.Count);
        Assert.Equal("问1", turns[0].Content);
        Assert.Equal("答1", turns[1].Content);
    }

    [Fact]
    public void DropLastTurn在没有assistant时返回false()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");

        // 空会话：没东西可删
        Assert.False(store.DropLastTurn(chat));

        // 只有一句用户提问（失败的轮）：也不删——那句话是用户说的，不是可以替换的回答
        store.AppendOne(chat, "user", "只有提问");
        Assert.False(store.DropLastTurn(chat));
        Assert.Single(store.Load(chat));
    }

    [Fact]
    public void DropLastTurn之后seq继续往下走()
    {
        var store = Store();
        var chat = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.Append(chat, "问1", "答1");
        store.Append(chat, "问2", "答2");

        store.DropLastTurn(chat);
        store.Append(chat, "问2 重来", "答2 新版");

        var turns = store.Load(chat);
        Assert.Equal(4, turns.Count);
        // seq 不复用：删掉的那两条的号不回收，界面排序不依赖"连续"
        Assert.Equal("问2 重来", turns[2].Content);
        Assert.True(turns[3].Seq > turns[1].Seq);
    }

    [Fact]
    public void MigrateLegacy_旧json搬进unbound并留备份()
    {
        var legacy = Path.Combine(_dir, "chat-history.json");
        File.WriteAllText(legacy,
            "[{\"role\":\"user\",\"content\":\"旧问题\"},{\"role\":\"assistant\",\"content\":\"旧答案\"}]");

        var store = Store();
        Assert.True(store.MigrateLegacy(legacy, "excel"));

        Assert.True(File.Exists(legacy + ".migrated"));

        var turns = store.Load("unbound-excel");
        Assert.Equal(2, turns.Count);
        Assert.Equal("旧问题", turns[0].Content);
        Assert.Equal("旧答案", turns[1].Content);
        Assert.Equal(new[] { 0, 1 }, turns.ConvertAll(t => t.Seq).ToArray());
        Assert.NotNull(turns[0].Ts);
    }

    [Fact]
    public void 给模型的上限仍是6条()
    {
        // 与旧 ChatHistoryStore.MaxTurns 一致：面板能看全，喂模型只给最近几轮
        Assert.Equal(6, ConversationStore.PromptTurns);
        Assert.True(ConversationStore.DisplayTurns >= 100);
    }

    [Fact]
    public void 未保存文档用temp会话且稳定()
    {
        var temp = ConversationStore.NewTempChatId();
        Assert.StartsWith("temp-", temp);
        Assert.NotEqual(temp, ConversationStore.NewTempChatId());

        var store = Store();
        var chat = store.ResolveChatId("Book1");
        store.Append(chat, "未保存文档里的提问", "答");

        // 同一个未保存名字（Book1）再次解析，必须是同一条会话
        Assert.Equal(chat, store.ResolveChatId("book1"));
        Assert.Equal(2, store.Load(chat).Count);
    }

    /* ── 新对话：换一条空会话，旧的不删 ─────────────────── */

    [Fact]
    public void Rotate换新会话_旧文件还在()
    {
        var store = Store();
        var old = store.ResolveChatId(@"C:\Work\A.xlsx");
        store.Append(old, "旧问题", "旧答案");

        var fresh = store.Rotate(@"C:\Work\A.xlsx");

        Assert.NotEqual(old, fresh);
        Assert.True(File.Exists(store.ChatPath(old)), "旧会话文件必须留着，用户可能想回去看");
        Assert.Empty(store.Load(fresh));

        // 映射改指新会话：再问一句，不能又写回旧文件
        Assert.Equal(fresh, store.ResolveChatId(@"C:\Work\A.xlsx"));
        store.Append(fresh, "新问题", "新答案");
        Assert.Equal(4, store.Load(old).Count + store.Load(fresh).Count);
        Assert.Equal(2, store.Load(fresh).Count);
    }

    [Fact]
    public void Rotate同一个文档两次_得到三条不同会话()
    {
        var store = Store();
        var first = store.ResolveChatId(@"C:\Work\A.xlsx");
        var second = store.Rotate(@"C:\Work\A.xlsx");
        var third = store.Rotate(@"c:/work/a.XLSX");

        Assert.Equal(3, new[] { first, second, third }.Distinct().Count());
    }

    [Fact]
    public void Rotate未保存文档也照做且不影响别的文档()
    {
        var store = Store();
        var other = store.ResolveChatId(@"C:\Work\B.xlsx");
        store.Append(other, "B 的问题", "B 的答案");

        var before = store.ResolveChatId("Book1");
        var after = store.Rotate("Book1");

        Assert.NotEqual(before, after);
        Assert.Equal(other, store.ResolveChatId(@"C:\Work\B.xlsx"));
        Assert.Equal(2, store.Load(other).Count);
    }

    /* ── 历史气泡的只读快照（ADR-054 收尾）──────────────────────────────
       三条纪律：jsonl 存得下、history 回包给得出、**模型消息里不许出现**。
       界面事实与模型上下文必须同源但不同路（ADR-051 的延伸）。 */

    private const string Meta =
        "{\"scope\":{\"a1\":\"B2:D9\"},\"attachments\":[{\"name\":\"a.txt\"}]," +
        "\"queue\":[{\"paragraph\":2,\"instruction\":\"改成过去时\"}]}";

    [Fact]
    public void 用户行的快照原样读回_助手行不带()
    {
        var store = Store();
        store.Append("c1", "改这一块", "改好了", Meta);

        var turns = store.Load("c1");
        Assert.Equal(2, turns.Count);
        Assert.Null(turns[1].Meta);

        var meta = JsonNode.Parse(turns[0].Meta ?? "") as JsonObject;
        Assert.Equal("B2:D9", meta?["scope"]?["a1"]?.GetValue<string>());
        Assert.Equal("a.txt", meta?["attachments"]?[0]?["name"]?.GetValue<string>());
        Assert.Equal(2, meta?["queue"]?[0]?["paragraph"]?.GetValue<int>());
    }

    [Fact]
    public void 坏快照或非对象一律不落盘_对话本身还在()
    {
        var store = Store();
        store.Append("c1", "问一", "答一", "not-json");
        store.Append("c2", "问二", "答二", "[1,2]");

        Assert.Equal(2, store.Load("c1").Count);
        Assert.Equal(2, store.Load("c2").Count);
        Assert.All(store.Load("c1"), t => Assert.Null(t.Meta));
        Assert.DoesNotContain("meta", File.ReadAllText(store.ChatPath("c1")));
        Assert.DoesNotContain("meta", File.ReadAllText(store.ChatPath("c2")));
    }

    [Fact]
    public void 旧历史没有快照也能照常读()
    {
        var store = Store();
        Directory.CreateDirectory(store.ChatsDir);
        File.WriteAllText(store.ChatPath("c1"),
            "{\"seq\":0,\"ts\":\"2026-11-10T12:00:00.000Z\",\"role\":\"user\",\"text\":\"老问题\"}\n");

        var turns = store.Load("c1");
        Assert.Single(turns);
        Assert.Equal("老问题", turns[0].Content);
        Assert.Null(turns[0].Meta);
        Assert.Null(PaneSupport.HistoryTurnJson(turns[0])["meta"]);
    }

    [Fact]
    public async Task 快照只进界面回包_不进模型消息()
    {
        var turn = new ChatTurn { Role = "user", Content = "改这一块", Meta = Meta };

        // 界面这条路：history 回包里必须拿得到，气泡才画得出来
        var item = PaneSupport.HistoryTurnJson(turn);
        Assert.Equal("B2:D9", item["meta"]?["scope"]?["a1"]?.GetValue<string>());
        Assert.Equal("改这一块", item["content"]?.GetValue<string>());

        // 模型这条路：跑一遍真的 ChatRunner，看假模型收到的消息
        var client = new RecordingClient();
        var runner = new ChatRunner(client, ToolRegistry.CreateDefault(), TestLog.Instance);
        await runner.RunAsync("现在做", null,
            (_, _, _) => Task.FromResult(ToolEnvelope.Success("noop")),
            null, CancellationToken.None, history: [turn]);

        Assert.NotEmpty(client.Seen);
        var messages = client.Seen[0];

        /* 只钉「历史那条 user 消息」：system 提示词的示例里本来就有 B2:D9,
           对全部消息做 DoesNotContain 会假红（判据写错，不是实现错）。 */
        var historyLine = Assert.Single(messages, m => m.Content == "改这一块");
        Assert.Equal(ChatMessage.User, historyLine.Role);
        Assert.Equal("改这一块", historyLine.Content);           // 正文原样进了模型
        Assert.DoesNotContain("B2:D9", historyLine.Content);     // 快照没跟着混进去
        Assert.DoesNotContain("a.txt", historyLine.Content);
    }

    /// <summary>把每次请求的消息原样记下来，用来证明快照没混进模型上下文。</summary>
    private sealed class RecordingClient : IChatClient
    {
        public List<IReadOnlyList<ChatMessage>> Seen { get; } = [];

        public Task<ModelTurn> CompleteAsync(
            IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct)
        {
            Seen.Add([.. messages]);
            return Task.FromResult(new ModelTurn { Content = "完成" });
        }
    }
}
