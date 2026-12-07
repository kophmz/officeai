using System.Reflection;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// P1 序 1「改已有表」的静态防线（ADR-039）。真机那一半在 verify_word_ops.py：
/// 新建干净文档 → 提交 op → **COM 独立读回**行列数 / 合并区 / 格式值 / 样式名。
///
/// 这里钉住三件会悄悄漂的事：
/// 1. 七个新 op 只在 OpCatalog 定义一次，结构性标记 / 提示词 / 指南 / 契约 description 同源；
/// 2. 坐标与格式对象的开流前校验（越界坐标写坏的是用户已有的表，不能等执行阶段炸）；
/// 3. 新增表格 op 不影响既有查修闭环（table_too_wide → delete_table_column 的 suggest）。
/// </summary>
public sealed class TableStructureTests
{
    private const string Word = ToolHosts.Word;
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private static readonly string[] NewOps =
    [
        "insert_table_row",
        "delete_table_row",
        "insert_table_column",
        "merge_table_cells",
        "split_table_cell",
        "set_table_cell_format",
        "set_table_style",
    ];

    private static readonly string[] NewStructural =
    [
        "insert_table_row",
        "delete_table_row",
        "insert_table_column",
        "merge_table_cells",
        "split_table_cell",
    ];

    private static ToolEnvelope? Bind(params JsonObject[] ops) =>
        Registry.TryBind("word_apply_ops",
            new JsonObject { ["ops"] = new JsonArray([.. ops.Select(o => (JsonNode)o)]) }, out _);

    [Fact]
    public void 七个表格op只在真源登记_结构性标记同源()
    {
        foreach (var name in NewOps) Assert.Contains(name, OpCatalog.Names(Word));
        foreach (var name in NewOps) Assert.Contains(name, WordApplyOpsArgs.VisibleOps);

        // 29 个 op / 模型可见 27 个（两个撤销专用 op 不开放；ADR-040 补 3 个、ADR-041 补 4 个）
        Assert.Equal(29, OpCatalog.Word.Count);
        Assert.Equal(27, OpCatalog.Visible(Word).Count);

        foreach (var name in NewStructural) Assert.Contains(name, WordApplyOpsArgs.StructuralOps);
        Assert.DoesNotContain("set_table_cell_format", WordApplyOpsArgs.StructuralOps);
        Assert.DoesNotContain("set_table_style", WordApplyOpsArgs.StructuralOps);
        Assert.Equal(OpCatalog.StructuralOps(Word), WordApplyOpsArgs.StructuralOps);

        // 每个 op 都归 word_structure；指南目录、op 表、失败详情的 usage 都从这里出
        foreach (var name in NewOps)
        {
            Assert.Equal("word_structure", OpCatalog.Word.Single(o => o.Name == name).Guide);
        }
    }

    [Fact]
    public void 提示词与指南覆盖新op和字段_不留旧的手写清单()
    {
        foreach (var name in NewOps)
        {
            Assert.Contains(name, Prompts.WordOpsLine());
            Assert.Contains(name, Prompts.SystemPromptWord);
        }

        Assert.Contains("改已有表格", Prompts.SystemPromptWord);
        Assert.DoesNotContain("插段/删段/插表/删表格列", Prompts.SystemPromptWord);

        var guide = GuideCatalog.Load(["word_structure"], Word, out var missing);
        Assert.Empty(missing);
        foreach (var name in NewOps) Assert.Contains("`" + name + "`", guide);
        foreach (var field in new[] { "row", "to_row", "to_column", "cell_format", "table_style" })
        {
            Assert.Contains("`" + field + "`", guide);
        }

        // 契约 description 会进模型 schema：漏一个 op 就是「模型看得到、工具不认」
        var description = typeof(WordOpItem).GetProperty(nameof(WordOpItem.Op))!
            .GetCustomAttribute<System.ComponentModel.DescriptionAttribute>()!.Description!;
        foreach (var name in NewOps) Assert.Contains(name, description);
    }

    [Theory]
    [InlineData("""{"op":"insert_table_row","table":1,"row":2,"count":2}""")]
    [InlineData("""{"op":"delete_table_row","table":1,"row":2}""")]
    [InlineData("""{"op":"insert_table_column","table":1,"column":3}""")]
    [InlineData("""{"op":"merge_table_cells","table":1,"row":1,"column":1,"to_row":1,"to_column":2}""")]
    [InlineData("""{"op":"split_table_cell","table":1,"row":1,"column":1,"rows":2,"columns":2}""")]
    [InlineData("""{"op":"set_table_cell_format","table":1,"row":1,"column":1,"cell_format":{"shading":"#DDEBF7","bold":true,"alignment":"center"}}""")]
    [InlineData("""{"op":"set_table_style","table":1,"table_style":"table_grid"}""")]
    public void 合法形状放行(string json)
    {
        var op = (JsonObject)JsonNode.Parse(json)!;
        Assert.Null(Bind(op));
    }

    [Theory]
    [InlineData("""{"op":"insert_table_row","row":2}""")]                                   // 缺 table
    [InlineData("""{"op":"insert_table_row","table":1,"row":0}""")]                         // 行号 0
    [InlineData("""{"op":"insert_table_row","table":1,"row":2,"count":0}""")]               // count 越界
    [InlineData("""{"op":"delete_table_row","table":1,"column":2}""")]                      // 缺 row
    [InlineData("""{"op":"insert_table_column","table":1,"row":2}""")]                      // 缺 column
    [InlineData("""{"op":"merge_table_cells","table":1,"row":1,"column":1}""")]             // 缺 to_*
    [InlineData("""{"op":"merge_table_cells","table":1,"row":1,"column":1,"to_row":1,"to_column":1}""")] // 单格
    [InlineData("""{"op":"merge_table_cells","table":1,"row":1,"column":1,"to_row":2}""")] // to_* 不成对
    [InlineData("""{"op":"merge_table_cells","table":1,"row":2,"column":1,"to_row":1,"to_column":2}""")] // 终点在上
    [InlineData("""{"op":"split_table_cell","table":1,"row":1,"column":1,"rows":1,"columns":1}""")]      // 1×1
    [InlineData("""{"op":"split_table_cell","table":1,"row":1,"column":1,"rows":11,"columns":1}""")]     // 上限
    [InlineData("""{"op":"set_table_cell_format","table":1,"row":1,"column":1}""")]        // 缺 cell_format
    [InlineData("""{"op":"set_table_cell_format","table":1,"row":1,"column":1,"cell_format":{"colour":"#FFF"}}""")] // 未知键
    [InlineData("""{"op":"set_table_style","table":1}""")]                                  // 缺 table_style
    public void 非法形状开流前被拦(string json)
    {
        var op = (JsonObject)JsonNode.Parse(json)!;
        var bad = Bind(op);

        Assert.NotNull(bad);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.True((bad.Detail?["hints"]?["available"]?["ops"]?.AsArray().Count ?? 0) >= 22,
            "失败详情要带上完整 op 清单，别让模型再猜一轮");
    }

    [Fact]
    public void 一批只能有一条结构性表格改动()
    {
        var bad = Bind(
            new JsonObject { ["op"] = "insert_table_row", ["table"] = 1, ["row"] = 2 },
            new JsonObject { ["op"] = "split_table_cell", ["table"] = 1, ["row"] = 1, ["column"] = 1, ["rows"] = 2, ["columns"] = 1 });

        Assert.NotNull(bad);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.Contains("只能有一条结构性 op", bad.Message);

        // 结构性表格 op 后面跟别的 op 也不行（索引按批前解释）
        var outOfOrder = Bind(
            new JsonObject { ["op"] = "merge_table_cells", ["table"] = 1, ["row"] = 1, ["column"] = 1, ["to_row"] = 1, ["to_column"] = 2 },
            new JsonObject { ["op"] = "set_table_style", ["table"] = 1, ["table_style"] = "table_grid" });
        Assert.NotNull(outOfOrder);
        Assert.Contains("最后一条", outOfOrder!.Message);
    }

    [Fact]
    public void 非结构性表格op可以和别的op同批()
    {
        var ok = Bind(
            new JsonObject { ["op"] = "set_font", ["paragraphs"] = new JsonArray(1), ["font"] = new JsonObject { ["bold"] = true } },
            new JsonObject { ["op"] = "set_table_cell_format", ["table"] = 1, ["row"] = 1, ["column"] = 1, ["cell_format"] = new JsonObject { ["bold"] = true } },
            new JsonObject { ["op"] = "set_table_style", ["table"] = 1, ["table_style"] = "table_grid" });

        Assert.Null(ok);
    }

    [Fact]
    public void 新增op不影响既有的查修闭环()
    {
        Assert.Equal("delete_table_column", OpCatalog.FixFor(Word, "table_too_wide"));
        Assert.Equal("delete_table_column", OpCatalog.FixFor(Word, "table_col_blank"));
        Assert.Equal("delete_table_column", OpCatalog.FixFor(Word, "table_sparse"));

        var suggest = CheckSuggest.Word("table_too_wide", new WordOpItem
        {
            Op = "delete_table_column",
            Table = 1,
            Column = 9,
            Count = 19,
        });

        // 原样塞回 ops[] 能通过 Preflight
        Assert.Null(Bind((JsonObject)JsonNode.Parse(suggest.ToJsonString(JsonConfig.Options))!));
    }

    [Fact]
    public void 字段组从nameof取_失败详情usage与指南字段表同源()
    {
        var guide = OpCatalog.FindGuide("word_structure", Word);
        Assert.NotNull(guide);

        foreach (var field in new[] { "Row", "ToRow", "ToColumn", "CellFormat", "TableStyle" })
        {
            Assert.Contains(field, guide!.Fields);
        }

        var hints = FailureHints.Hints(Word, "merge_table_cells");
        var usage = hints["usage"]!.AsObject();
        Assert.Equal("word_structure", usage["guide"]!.GetValue<string>());

        var fields = usage["fields"]!.AsArray().Select(n => n!["name"]!.GetValue<string>()).ToArray();
        Assert.Contains("to_row", fields);
        Assert.Contains("cell_format", fields);
        Assert.Contains("table_style", fields);
    }
}
