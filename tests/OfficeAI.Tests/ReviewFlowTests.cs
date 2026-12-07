using System.ComponentModel;
using System.Reflection;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// P1 序 4「批注闭环」+ 序 5「修订」的静态防线（ADR-041）。真机那一半在 verify_word_ops.py：
/// 回复链、Done 线程级翻转、Revisions 计数归零、TrackRevisions 开关恢复，全用 COM 独立读回。
///
/// 这里钉住四件会悄悄漂的事：
/// 1. 四个新 op / 两个字段 / 一个批次参数只在契约与 OpCatalog 定义一次，
///    结构性标记、提示词、word_review 指南、失败详情同源；
/// 2. `reply_comment` 必须真的是结构性 op——回复会挤进顶层 Comments 集合让后续 index +1，
///    只写在指南里而不写真源，模型把 resolve_comment 排在后面就会删错批注；
/// 3. `track_changes` 要真下发到 wire，且不能与 accept/reject 同批；
/// 4. `comment_id` 这个 COM 里根本不存在的孤儿字段不许回来，指南的规则数与 CheckRules 对齐。
/// </summary>
public sealed class ReviewFlowTests
{
    private const string Word = ToolHosts.Word;
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private static readonly string[] NewOps =
    [
        "reply_comment", "resolve_comment", "accept_changes", "reject_changes",
    ];

    private static JsonObject Ops(params JsonObject[] ops) =>
        new() { ["ops"] = new JsonArray([.. ops.Select(o => (JsonNode)o)]) };

    private static JsonObject Batch(bool? track, params JsonObject[] ops)
    {
        var args = Ops(ops);
        if (track is not null) args["track_changes"] = track.Value;
        return args;
    }

    private static ToolEnvelope? Bind(params JsonObject[] ops) =>
        Registry.TryBind("word_apply_ops", Ops(ops), out _);

    private static ToolEnvelope? BindTracked(bool track, params JsonObject[] ops) =>
        Registry.TryBind("word_apply_ops", Batch(track, ops), out _);

    private static IToolArgs Bound(JsonObject args)
    {
        Assert.Null(Registry.TryBind("word_apply_ops", args, out var bound));
        return bound!;
    }

    private static string Guide()
    {
        var text = GuideCatalog.Load(["word_review"], Word, out var missing);
        Assert.Empty(missing);
        return text;
    }

    [Fact]
    public void 四个新op只在真源登记_结构性标记同源()
    {
        foreach (var name in NewOps) Assert.Contains(name, OpCatalog.Names(Word));
        foreach (var name in NewOps) Assert.Contains(name, WordApplyOpsArgs.VisibleOps);

        // 加 4 个可见 op 后：29 个 / 可见 27 个；撤销专用两个仍不开放
        Assert.Equal(29, OpCatalog.Word.Count);
        Assert.Equal(27, OpCatalog.Visible(Word).Count);
        Assert.DoesNotContain("restore_block", WordApplyOpsArgs.VisibleOps);
        Assert.DoesNotContain("delete_comment", WordApplyOpsArgs.VisibleOps);

        // 关键防线：回复会让批注序号重排，必须是结构性 op。以前只写在指南里，
        // 真源没标——模型把 resolve_comment 排在 reply_comment 后面会落到错的批注上。
        Assert.Contains("reply_comment", OpCatalog.StructuralOps(Word));
        Assert.Contains("accept_changes", OpCatalog.StructuralOps(Word));
        Assert.Contains("reject_changes", OpCatalog.StructuralOps(Word));
        Assert.DoesNotContain("resolve_comment", WordApplyOpsArgs.StructuralOps);
        Assert.DoesNotContain("add_comment", WordApplyOpsArgs.StructuralOps);
        Assert.DoesNotContain("delete_comment", WordApplyOpsArgs.StructuralOps);
        Assert.Equal(OpCatalog.StructuralOps(Word), WordApplyOpsArgs.StructuralOps);
        foreach (var name in NewOps.Where(n => n != "resolve_comment"))
        {
            Assert.Contains(name, Prompts.WordStructuralLine());
        }

        foreach (var name in NewOps)
        {
            Assert.Equal("word_review", OpCatalog.Word.Single(o => o.Name == name).Guide);
        }

        var spec = OpCatalog.FindGuide("word_review", Word);
        Assert.NotNull(spec);
        Assert.Null(OpCatalog.FindGuide("word_review", ToolHosts.Excel));
        Assert.Equal(13, OpCatalog.Guides.Count);
        Assert.Equal(5, OpCatalog.GuidesFor(Word).Count);

        // 字段组用 nameof 绑契约属性，不许手写第二份 snake_case 清单
        foreach (var field in new[]
        {
            nameof(WordOpItem.Text), nameof(WordOpItem.CommentIndex), nameof(WordOpItem.Done),
        })
        {
            Assert.Contains(field, spec!.Fields);
        }

        var jsonNames = ContractFields.Docs(spec!).Select(d => d.Name).ToArray();
        Assert.Contains("comment_index", jsonNames);
        Assert.Contains("done", jsonNames);
        Assert.DoesNotContain("comment_id", jsonNames);
    }

    [Fact]
    public void 提示词与指南覆盖新能力_不留孤儿字段()
    {
        foreach (var name in NewOps)
        {
            Assert.Contains(name, Prompts.WordOpsLine());
            Assert.Contains(name, Prompts.SystemPromptWord);
        }

        Assert.Contains("track_changes", Prompts.SystemPromptWord);
        Assert.Contains("Done 是线程级", Prompts.SystemPromptWord);
        Assert.Contains("confirm: true", Prompts.SystemPromptWord);
        Assert.Contains("批注序号", Prompts.WordStructuralLine());

        var guide = Guide();
        foreach (var name in NewOps) Assert.Contains("`" + name + "`", guide);
        foreach (var field in new[] { "comment_index", "done", "text", "paragraph" })
        {
            Assert.Contains("`" + field + "`", guide);
        }

        Assert.Contains("track_changes", guide);
        Assert.Contains("DeleteRecursively", guide);
        Assert.Contains("Revisions.AcceptAll", guide);
        Assert.Contains("**线程级**", guide);

        var cross = GuideCatalog.Load(["word_review"], ToolHosts.Excel, out var missingCross);
        Assert.Empty(cross);
        Assert.Equal(new[] { "word_review" }, missingCross.ToArray());

        // 契约 description 会进模型 schema：漏一个 op 就是「模型看得到、工具不认」
        var opDescription = typeof(WordOpItem).GetProperty(nameof(WordOpItem.Op))!
            .GetCustomAttribute<DescriptionAttribute>()!.Description!;
        foreach (var name in NewOps) Assert.Contains(name, opDescription);

        var indexDescription = typeof(WordOpItem).GetProperty(nameof(WordOpItem.CommentIndex))!
            .GetCustomAttribute<DescriptionAttribute>()!.Description!;
        Assert.Contains("1-based", indexDescription);
        Assert.Contains("list_comments", indexDescription);

        var toolDescription = Registry.Find("word_apply_ops")!.Description;
        Assert.Contains("track_changes", toolDescription);

        // COM 里根本没有 Comment.Id；这个属性必须从契约里彻底消失
        Assert.Null(typeof(WordOpItem).GetProperty("CommentId"));
        Assert.Equal(typeof(int?), typeof(WordOpItem).GetProperty(nameof(WordOpItem.CommentIndex))!.PropertyType);
        Assert.Equal(typeof(bool?), typeof(WordOpItem).GetProperty(nameof(WordOpItem.Done))!.PropertyType);
    }

    [Fact]
    public void 指南规则数与CheckRules同源_不留10条旧说法()
    {
        var guide = Guide();

        Assert.Equal(11, CheckRules.Word.Length);
        Assert.Contains("check_document：11 条规则", guide);
        Assert.DoesNotContain("10 条规则", guide);
        foreach (var rule in CheckRules.Word) Assert.Contains("`" + rule + "`", guide);

        // ADR-038 加的 toc_stale 之前只进了真源、没进指南
        Assert.Contains("toc_stale", CheckRules.Word);
        Assert.Equal("update_fields", OpCatalog.FixFor(Word, "toc_stale"));
    }

    [Theory]
    [InlineData("""{"op":"add_comment","paragraph":5,"text":"核对附表"}""")]
    [InlineData("""{"op":"reply_comment","comment_index":2,"text":"已核对"}""")]
    [InlineData("""{"op":"resolve_comment","comment_index":2}""")]
    [InlineData("""{"op":"resolve_comment","comment_index":2,"done":false}""")]
    [InlineData("""{"op":"accept_changes"}""")]
    [InlineData("""{"op":"reject_changes"}""")]
    [InlineData("""{"op":"delete_comment","comment_index":1}""")]
    [InlineData("""{"op":"set_style","paragraph":1,"style_built_in":"Heading1"}""")]
    public void 合法形状放行(string json)
    {
        var op = (JsonObject)JsonNode.Parse(json)!;
        Assert.Null(Bind(op));
    }

    [Theory]
    [InlineData("""{"op":"reply_comment","text":"已核对"}""")]                         // 缺序号
    [InlineData("""{"op":"reply_comment","comment_index":0,"text":"已核对"}""")]      // 序号 0
    [InlineData("""{"op":"reply_comment","comment_index":2}""")]                      // 缺内容
    [InlineData("""{"op":"reply_comment","comment_index":2,"text":"   "}""")]         // 空白内容
    [InlineData("""{"op":"resolve_comment"}""")]                                       // 缺序号
    [InlineData("""{"op":"resolve_comment","comment_index":-1}""")]                   // 负数
    [InlineData("""{"op":"delete_comment"}""")]                                        // 撤销专用却没给序号
    [InlineData("""{"op":"delete_comment","comment_index":0}""")]                     // 0
    [InlineData("""{"op":"add_comment","paragraph":1,"text":"  "}""")]                // 空批注
    [InlineData("""{"op":"add_comment","text":"没给段落"}""")]                         // 没给目标段落
    public void 非法形状开流前被拦(string json)
    {
        var op = (JsonObject)JsonNode.Parse(json)!;
        var bad = Bind(op);

        Assert.NotNull(bad);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.True((bad.Detail?["hints"]?["available"]?["ops"]?.AsArray().Count ?? 0) >= 29,
            "失败详情要带上完整 op 清单，别让模型再猜一轮");
    }

    [Fact]
    public void 批注类失败的usage指向word_review()
    {
        var bad = Bind(new JsonObject { ["op"] = "reply_comment", ["text"] = "已核对" });

        Assert.NotNull(bad);
        var hints = bad!.Detail!["hints"]!.AsObject();
        Assert.Equal("word_review", hints["usage"]!["guide"]!.GetValue<string>());
        Assert.Contains("comment_index", hints["usage"]!["fields"]!.AsArray()
            .Select(f => f!["name"]!.GetValue<string>()).ToArray());
    }

    [Fact]
    public void track_changes必须真下发到wire且默认关闭()
    {
        var plain = (WordApplyOpsArgs)Bound(Batch(null,
            new JsonObject { ["op"] = "reply_comment", ["comment_index"] = 1, ["text"] = "x" }));
        Assert.False(plain.EffectiveTrackChanges);
        Assert.True(plain.ToWire().ContainsKey("track_changes"));
        Assert.False(plain.ToWire()["track_changes"]!.GetValue<bool>());

        var tracked = (WordApplyOpsArgs)Bound(Batch(true,
            new JsonObject { ["op"] = "set_paragraph_text", ["paragraph"] = 1, ["text"] = "x" }));
        Assert.True(tracked.EffectiveTrackChanges);
        Assert.True(tracked.ToWire().ContainsKey("track_changes"),
            "批次参数没进 wire，宿主收不到，工具会静默按直接生效写");
        Assert.True(tracked.ToWire()["track_changes"]!.GetValue<bool>());
    }

    [Theory]
    [InlineData("accept_changes")]
    [InlineData("reject_changes")]
    public void track_changes不能和accept_reject同批(string op)
    {
        var bad = BindTracked(true, new JsonObject { ["op"] = op });

        Assert.NotNull(bad);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.Contains("track_changes=true", bad.Message);

        // 分两次提交是合法的：先落修订，再单独定去留
        Assert.Null(BindTracked(true,
            new JsonObject { ["op"] = "set_paragraph_text", ["paragraph"] = 1, ["text"] = "x" }));
        Assert.Null(Bind(new JsonObject { ["op"] = op }));
    }

    [Fact]
    public void 修订与回复是结构性op_只能一条且必须最后()
    {
        var two = Bind(
            new JsonObject { ["op"] = "accept_changes" },
            new JsonObject { ["op"] = "reject_changes" });
        Assert.NotNull(two);
        Assert.Contains("只能有一条结构性 op", two!.Message);

        var outOfOrder = Bind(
            new JsonObject { ["op"] = "accept_changes" },
            new JsonObject { ["op"] = "set_style", ["paragraph"] = 1, ["style_built_in"] = "Heading1" });
        Assert.NotNull(outOfOrder);
        Assert.Contains("必须放在本批最后一条", outOfOrder!.Message);

        // 这条是 ADR-041 最容易漏的：回复插进集合后，按旧 index 解决会翻错线程
        var replyThenResolve = Bind(
            new JsonObject { ["op"] = "reply_comment", ["comment_index"] = 1, ["text"] = "已核对" },
            new JsonObject { ["op"] = "resolve_comment", ["comment_index"] = 2 });
        Assert.NotNull(replyThenResolve);
        Assert.Contains("必须放在本批最后一条", replyThenResolve!.Message);

        var ok = Bind(
            new JsonObject { ["op"] = "resolve_comment", ["comment_index"] = 2 },
            new JsonObject { ["op"] = "reply_comment", ["comment_index"] = 1, ["text"] = "已核对" });
        Assert.Null(ok);
    }

    [Fact]
    public void 失败详情的批注序号来自COM真值()
    {
        var withComments = FailureHints.WordRange(12, 3, 2, 5);
        Assert.Equal("1..5（list_comments 的 index；增删会重排）",
            withComments["comment_index"]!.GetValue<string>());

        // 没读到批注数时不硬塞一个 1..0
        Assert.False(FailureHints.WordRange(12, 3).ContainsKey("comment_index"));

        var failure = FailureHints.Context(Word, withComments)
            .Failure("reply_comment", 0, ErrorCodes.InvalidRange, "第 9 条批注不存在", null, null);
        Assert.Equal("1..5（list_comments 的 index；增删会重排）",
            failure["valid_range"]!["comment_index"]!.GetValue<string>());
        Assert.Equal("word_review", failure["usage"]!["guide"]!.GetValue<string>());
    }
}
