using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// P0-4 的静态防线（ADR-036）。真机那半在 verify_*_ops.py：拿 COM 读到的真实段数/表名
/// 去对账 valid_range 与 available.sheets。
///
/// 钉住四件事：hints 的清单与字段表只从 OpCatalog + 契约 record 来（不许手写第二份）；
/// did_you_mean 真能猜中拼错的名字；**线上走的 Preflight / TryBind 路径**确实挂了 hints；
/// 两份提示词教的字段名与代码一致。
/// </summary>
public sealed class FailureHintsTests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private static JsonArray Strings(JsonNode node) => (JsonArray)node;

    [Fact]
    public void usage的字段表来自契约_发给模型的schema里也有这些字段()
    {
        foreach (var (host, tool, op) in new[]
        {
            (ToolHosts.Excel, "apply_ops", "set_col_width"),
            (ToolHosts.Word, "word_apply_ops", "set_paragraph_text"),
        })
        {
            var hints = FailureHints.Hints(host, op);
            var usage = (JsonObject)hints["usage"]!;
            var spec = OpCatalog.OpsFor(host).Single(o => o.Name == op);

            Assert.Equal(spec.Guide, usage["guide"]!.GetValue<string>());
            Assert.Equal(spec.Note, usage["note"]!.GetValue<string>());
            Assert.Equal("load_guide([\"" + spec.Guide + "\"])", usage["guide_call"]!.GetValue<string>());

            // 发 schema 的那条路（不是单测里另拼的一份 Properties）
            var schema = Registry.BuildFunctionSchemas(host: host);
            var function = schema.Single(n => n!["function"]!["name"]!.GetValue<string>() == tool);
            var itemProps = (JsonObject)function!["function"]!["parameters"]!["properties"]!
                ["ops"]!["items"]!["properties"]!;

            var fields = Strings(usage["fields"]!);
            Assert.NotEmpty(fields);
            foreach (var field in fields)
            {
                Assert.Contains(field!["name"]!.GetValue<string>(), itemProps.Select(kv => kv.Key));
            }
        }
    }

    [Fact]
    public void available的清单就是OpCatalog的词表与指南目录()
    {
        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            var available = (JsonObject)FailureHints.Hints(host, "not_an_op")["available"]!;
            Assert.Equal(OpCatalog.Names(host), Strings(available["ops"]!).Select(n => n!.GetValue<string>()));
            Assert.Equal(OpCatalog.GuidesFor(host).Select(g => g.Name),
                Strings(available["guides"]!).Select(n => n!.GetValue<string>()));
        }

        // 动态清单由宿主传，内容不能被真源覆盖
        var withSheets = FailureHints.Hints(ToolHosts.Excel, "set_values",
            available: new JsonObject { ["sheets"] = new JsonArray("汇总", "明细") });
        Assert.Equal("汇总", Strings(withSheets["available"]!["sheets"]!)[0]!.GetValue<string>());
    }

    [Fact]
    public void did_you_mean能猜中拼错的op名_且不跨宿主()
    {
        var excel = Strings(FailureHints.Hints(ToolHosts.Excel, "set_col_widht")["did_you_mean"]!)
            .Select(n => n!.GetValue<string>()).ToArray();
        var word = Strings(FailureHints.Hints(ToolHosts.Word, "set_paragraph_txt")["did_you_mean"]!)
            .Select(n => n!.GetValue<string>()).ToArray();

        Assert.Equal("set_col_width", excel[0]);
        Assert.Equal("set_paragraph_text", word[0]);
        Assert.DoesNotContain(excel[0], word);
        Assert.DoesNotContain(word[0], excel);

        // 合法 op 不再建议它自己（这时该改的是字段，不是名字）
        Assert.DoesNotContain("set_col_width",
            Strings(FailureHints.Hints(ToolHosts.Excel, "set_col_width")["did_you_mean"]!)
                .Select(n => n!.GetValue<string>()));
    }

    [Fact]
    public void valid_range的数字由宿主给_格式只有一份()
    {
        var range = FailureHints.WordRange(12, 3);
        Assert.Equal("1..12", range["paragraph"]!.GetValue<string>());
        Assert.StartsWith("1..13", range["at"]!.GetValue<string>());
        Assert.Equal("1..3", range["table"]!.GetValue<string>());
        Assert.Contains("available.sheets", FailureHints.ExcelRange()["sheet"]!.GetValue<string>());

        var ctx = FailureHints.Context(ToolHosts.Word, range);
        var failure = ctx.Failure("set_paragraph_text", 2, ErrorCodes.InvalidRange,
            "第 99 段不存在", "用 read_document 确认", JsonNode.Parse("""{"op":"set_paragraph_text","paragraph":99,"text":"x"}"""));

        Assert.Equal(3, failure["index"]!.GetValue<int>());
        Assert.Equal("用 read_document 确认", failure["fix"]!.GetValue<string>());
        Assert.Equal("1..12", failure["valid_range"]!["paragraph"]!.GetValue<string>());
        Assert.Equal(99, failure["usage"]!["submitted"]!["paragraph"]!.GetValue<int>());
        foreach (var key in new[] { "usage", "valid_range", "available", "did_you_mean" })
        {
            Assert.NotNull(failure[key]);
        }
    }

    [Fact]
    public void 开流前的失败走的是活的那条路_TryBind带出hints()
    {
        // Excel：拼错 op 名
        var excel = Registry.TryBind("apply_ops",
            JsonNode.Parse("""{"ops":[{"op":"set_col_widht","columns":[1],"width":12}]}"""), out _);
        Assert.NotNull(excel);
        Assert.Equal(ErrorCodes.InvalidArgs, excel!.Code);
        var excelHints = (JsonObject)excel.Detail!["hints"]!;
        Assert.Equal("set_col_width", Strings(excelHints["did_you_mean"]!)[0]!.GetValue<string>());
        Assert.Equal("set_col_widht", excelHints["usage"]!["submitted"]!["op"]!.GetValue<string>());

        // Word：拼错 op 名，且不能给 Excel 的 op
        var word = Registry.TryBind("word_apply_ops",
            JsonNode.Parse("""{"ops":[{"op":"set_paragraph_txt","paragraph":1,"text":"x"}]}"""), out _);
        Assert.NotNull(word);
        var wordHints = (JsonObject)word!.Detail!["hints"]!;
        Assert.Equal("set_paragraph_text", Strings(wordHints["did_you_mean"]!)[0]!.GetValue<string>());
        Assert.DoesNotContain("set_col_width", Strings(wordHints["available"]!["ops"]!).Select(n => n!.GetValue<string>()));
    }

    [Fact]
    public void 字段名拼错时给最接近的合法字段名()
    {
        var bad = Registry.TryBind("apply_ops",
            JsonNode.Parse("""{"ops":[{"op":"set_cell","addres":"B2","value":1}]}"""), out _);
        Assert.NotNull(bad);
        var guesses = (JsonObject)bad!.Detail!["hints"]!["did_you_mean_fields"]!;
        Assert.Equal("address", guesses["ops[0].addres"]!.GetValue<string>());
        Assert.Contains("did_you_mean_fields", bad.Suggestion!);
    }

    [Fact]
    public void Preflight挂上hints且原有detail不丢()
    {
        var blocked = new ApplyOpsArgs { Ops = [new OpItem { Op = "pivot_style" }] }.Preflight();
        Assert.NotNull(blocked);
        Assert.Equal(ErrorCodes.OpRejected, blocked!.Code);
        Assert.NotNull(blocked.Detail!["blocked_ops"]);
        Assert.NotNull(blocked.Detail["hints"]!["usage"]);
        Assert.NotNull(blocked.Detail["hints"]!["available"]);

        var structural = new WordApplyOpsArgs
        {
            Ops =
            [
                new WordOpItem { Op = "insert_paragraph", At = 1, Text = "x" },
                new WordOpItem { Op = "set_paragraph_text", Paragraph = 2, Text = "y" },
            ],
        }.Preflight();
        Assert.NotNull(structural);
        Assert.Equal(ErrorCodes.InvalidArgs, structural!.Code);
        Assert.NotNull(structural.Detail!["hints"]!["usage"]);
    }

    [Fact]
    public void 未知工具名也带近似建议_清单只从ForHost出()
    {
        var unknown = Registry.UnknownTool(ToolHosts.Word, "read_documnt");
        var names = Registry.ForHost(ToolHosts.Word).Select(d => d.Name).ToArray();
        Assert.Equal(names, Strings(unknown.Detail!["available"]!["tools"]!).Select(n => n!.GetValue<string>()));
        Assert.Equal("read_document", Strings(unknown.Detail["did_you_mean"]!)[0]!.GetValue<string>());

        var bound = Registry.TryBind("read_documnt", new JsonObject(), out _);
        Assert.NotNull(bound);
        Assert.Equal("read_document", Strings(bound!.Detail!["did_you_mean"]!)[0]!.GetValue<string>());
    }

    [Fact]
    public void 指南字段表与失败usage共用ContractFields()
    {
        var guide = OpCatalog.FindGuide("layout", ToolHosts.Excel)!;
        var docs = ContractFields.Docs(guide);
        var fields = Strings(FailureHints.Hints(ToolHosts.Excel, "set_col_width")["usage"]!["fields"]!);
        var width = fields.Single(f => f!["name"]!.GetValue<string>() == "width");

        Assert.Equal("number", width!["type"]!.GetValue<string>());
        Assert.Equal(docs.Count, fields.Count);

        var text = GuideCatalog.Load(["layout"], ToolHosts.Excel, out var missing);
        Assert.Empty(missing);
        Assert.Contains("| `width` | number |", text);
    }

    [Fact]
    public void 两份提示词都教了失败详情的四个字段()
    {
        foreach (var prompt in new[] { Prompts.SystemPrompt, Prompts.SystemPromptWord })
        {
            foreach (var key in new[]
            {
                "usage", "valid_range", "available", "did_you_mean",
                "detail.failures", "detail.hints",
            })
            {
                Assert.Contains(key, prompt);
            }
        }
    }
}
