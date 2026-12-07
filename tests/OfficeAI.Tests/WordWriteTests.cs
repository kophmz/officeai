using System.Text.Json.Nodes;
using OfficeAI.Core;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// Word 写层。这里守两件在真机上最难发现的事：
///
/// 1. **结构性 op 的次序**：段落索引全部按批前解析，中间插/删一段会让后面的 op
///    落到错位的段落上——不抛异常，只是改错了地方。所以必须在开流前拦住。
/// 2. **撤销走的是哪个工具**：Word 的 op 词表和 Excel 完全不同，
///    恢复批交给 apply_ops 就是一堆 invalid_args（而且用户只看到"撤销失败"）。
/// </summary>
public sealed class WordWriteTests : IDisposable
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private readonly string _dir = Path.Combine(
        Path.GetTempPath(), "officeai-word-journal-" + Guid.NewGuid().ToString("N")[..8]);

    public void Dispose()
    {
        if (Directory.Exists(_dir)) Directory.Delete(_dir, recursive: true);
    }

    private static ToolEnvelope? Bind(JsonObject args) => Registry.TryBind("word_apply_ops", args, out _);

    private static JsonObject Ops(params JsonObject[] ops) =>
        new() { ["ops"] = new JsonArray([.. ops.Select(o => (JsonNode)o)]) };

    [Fact]
    public void 结构性op必须排在最后一条()
    {
        var error = Bind(Ops(
            new JsonObject { ["op"] = "insert_paragraph", ["at"] = 2, ["text"] = "插一段" },
            new JsonObject { ["op"] = "set_style", ["paragraphs"] = new JsonArray(1), ["style_built_in"] = "Heading1" }));

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error.Code);
        Assert.Contains("最后一条", error.Message);
    }

    [Fact]
    public void 一批里只允许一条结构性op()
    {
        var error = Bind(Ops(
            new JsonObject { ["op"] = "delete_paragraphs", ["from"] = 1, ["to"] = 1 },
            new JsonObject { ["op"] = "insert_paragraph", ["at"] = 1, ["text"] = "x" }));

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error.Code);
        Assert.Contains("只能有一条结构性 op", error.Message);
    }

    [Fact]
    public void 结构性op排在最后就是合法的()
    {
        var error = Bind(Ops(
            new JsonObject { ["op"] = "set_font", ["paragraphs"] = new JsonArray(1), ["font"] = new JsonObject { ["bold"] = true } },
            new JsonObject { ["op"] = "insert_paragraph", ["at"] = 2, ["text"] = "尾巴" }));

        Assert.Null(error);
    }

    [Fact]
    public void 未知op在开流前就被拒()
    {
        // 只给 op 名、不给别的字段：拼错字段名会先被"未知字段"拦下（那也是对的，只是断言换个方向）
        var error = Bind(Ops(new JsonObject { ["op"] = "set_values" }));

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error.Code);
        Assert.Contains("未知操作", error.Message);
        // 这是最容易犯的跨宿主错：Word 里提交 Excel 的 op
        Assert.Contains("read_document", error.Suggestion);
    }

    [Fact]
    public void set_paragraph_text一次只处理一段()
    {
        var error = Bind(Ops(new JsonObject
        {
            ["op"] = "set_paragraph_text",
            ["paragraphs"] = new JsonArray(1, 2),
            ["text"] = "一起改",
        }));

        Assert.NotNull(error);
        Assert.Contains("一次只处理一段", error.Message);
    }

    [Fact]
    public void 改正文缺text就被拒而不是当成清空()
    {
        var error = Bind(Ops(new JsonObject { ["op"] = "set_paragraph_text", ["paragraph"] = 1 }));

        Assert.NotNull(error);
        Assert.Contains("缺 text", error.Message);
        // 说明里要给出"清空"这个合法写法，否则模型会以为字段可以不传
        Assert.Contains("\"\"", error.Suggestion);
    }

    [Fact]
    public void replace_text缺replace就被拒()
    {
        var error = Bind(Ops(new JsonObject { ["op"] = "replace_text", ["find"] = "甲方" }));

        Assert.NotNull(error);
        Assert.Contains("缺 replace", error.Message);
    }

    [Fact]
    public void from和to必须成对()
    {
        var error = Bind(Ops(new JsonObject
        {
            ["op"] = "set_style",
            ["from"] = 3,
            ["style_built_in"] = "Heading2",
        }));

        Assert.NotNull(error);
        Assert.Contains("成对", error.Message);
    }

    [Fact]
    public void 字体对象的未知字段在开流前就被拒()
    {
        var error = Bind(Ops(new JsonObject
        {
            ["op"] = "set_font",
            ["paragraphs"] = new JsonArray(1),
            ["font"] = new JsonObject { ["fontSize"] = 14 },
        }));

        Assert.NotNull(error);
        Assert.Contains("fontSize", error.Message);
    }

    [Fact]
    public void 表格values形状不对就拒()
    {
        var error = Bind(Ops(new JsonObject
        {
            ["op"] = "insert_table",
            ["rows"] = 2,
            ["columns"] = 2,
            ["values"] = new JsonArray(new JsonArray("只有一格")),
        }));

        Assert.NotNull(error);
        Assert.Contains("2×2", error.Message);
    }

    [Fact]
    public void ToWire把默认值落成dry_run假且不再有confirm字段()
    {
        Registry.TryBind("word_apply_ops", Ops(new JsonObject
        {
            ["op"] = "set_paragraph_text",
            ["paragraph"] = 1,
            ["text"] = "x",
        }), out var bound);

        var wire = bound!.ToWire();

        // ADR-025：默认就是执行（规划与执行同一条路径，规划不过整批不落盘）
        Assert.False(wire["dry_run"]!.GetValue<bool>(), "默认必须直接执行");
        // ADR-050：Word 写批的 confirm 参数已从契约删除（闸门拆完，留着就是个骗模型的死字段）
        Assert.Null(wire["confirm"]);
        Assert.Equal("atomic", wire["commit_mode"]!.GetValue<string>());

        // ops 按契约原样下发：字段名必须已经是 snake_case，窗格不认识 PascalCase
        var op = (JsonObject)wire["ops"]![0]!;
        Assert.Equal("set_paragraph_text", op["op"]!.GetValue<string>());
        Assert.Equal(1, op["paragraph"]!.GetValue<int>());
    }


    [Fact]
    public void insert_toc也是结构性op必须排最后()
    {
        var error = Bind(Ops(
            new JsonObject { ["op"] = "insert_toc" },
            new JsonObject { ["op"] = "set_style", ["paragraphs"] = new JsonArray(1), ["style_built_in"] = "Heading1" }));

        Assert.NotNull(error);
        Assert.Contains("最后一条", error.Message);
    }

    [Fact]
    public void insert_toc的upper不能大于lower()
    {
        var error = Bind(Ops(new JsonObject
        {
            ["op"] = "insert_toc",
            ["upper_heading_level"] = 4,
            ["lower_heading_level"] = 2,
        }));

        Assert.NotNull(error);
        Assert.Contains("upper_heading_level", error.Message);
    }

    [Fact]
    public void insert_toc的级别必须在1到9之间()
    {
        var error = Bind(Ops(new JsonObject { ["op"] = "insert_toc", ["lower_heading_level"] = 12 }));

        Assert.NotNull(error);
        Assert.Contains("1..9", error.Message);
    }

    [Fact]
    public void insert_toc不传at是合法的_表示插到文档开头()
    {
        Assert.Null(Bind(Ops(new JsonObject { ["op"] = "insert_toc" })));
        Assert.Null(Bind(Ops(new JsonObject { ["op"] = "insert_toc", ["at"] = 3 })));
    }

    [Fact]
    public void insert_toc的at不许为0或负()
    {
        var error = Bind(Ops(new JsonObject { ["op"] = "insert_toc", ["at"] = 0 }));

        Assert.NotNull(error);
        Assert.Contains("at 必须 ≥ 1", error.Message);
    }

    [Fact]
    public void 插目录的记录也进skipped()
    {
        WriteLines(Line("t1", "word_apply_ops", "insert_toc", "toc@p2", """{"inserted_toc":true}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("段落结构变更"));
    }


    [Fact]
    public void add_comment必须有段落和内容()
    {
        var noTarget = Bind(Ops(new JsonObject { ["op"] = "add_comment", ["text"] = "x" }));
        Assert.NotNull(noTarget);
        Assert.Contains("没给目标段落", noTarget.Message);

        var noText = Bind(Ops(new JsonObject { ["op"] = "add_comment", ["paragraph"] = 1 }));
        Assert.NotNull(noText);
        Assert.Contains("缺 text", noText.Message);

        Assert.Null(Bind(Ops(new JsonObject
        {
            ["op"] = "add_comment",
            ["paragraphs"] = new JsonArray(2, 3),
            ["text"] = "这里要注明出处",
        })));
    }

    [Fact]
    public void add_comment不是结构性op_可以排在别的op后面()
    {
        // 批注不改段落编号，没有"必须最后一条"这条限制
        Assert.Null(Bind(Ops(
            new JsonObject { ["op"] = "add_comment", ["paragraph"] = 1, ["text"] = "x" },
            new JsonObject { ["op"] = "insert_paragraph", ["at"] = 2, ["text"] = "尾巴" })));

        // 反过来（结构性 op 在前）就要拒
        Assert.NotNull(Bind(Ops(
            new JsonObject { ["op"] = "insert_paragraph", ["at"] = 2, ["text"] = "尾巴" },
            new JsonObject { ["op"] = "add_comment", ["paragraph"] = 1, ["text"] = "x" })));
    }


    [Fact]
    public void delete_comment缺序号就被拒()
    {
        var error = Bind(Ops(new JsonObject { ["op"] = "delete_comment" }));

        Assert.NotNull(error);
        Assert.Contains("缺 comment_index", error.Message);
        Assert.Contains("undo_records", error.Suggestion);
    }

    [Fact]
    public void delete_comment不是结构性op()
    {
        Assert.Null(Bind(Ops(
            new JsonObject { ["op"] = "delete_comment", ["comment_index"] = 1 },
            new JsonObject { ["op"] = "insert_paragraph", ["at"] = 2, ["text"] = "尾巴" })));
    }

    [Fact]
    public void 撤销时按记录里的批注序号生成delete_comment()
    {
        WriteLines(Line("t1", "word_apply_ops", "add_comment", "p2",
            """{"inserted_comment":true,"comment_indexes":[3]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Single(plan.Ops);
        Assert.Equal("delete_comment", plan.Ops[0]["op"]!.GetValue<string>());
        Assert.Equal(3, plan.Ops[0]["comment_index"]!.GetValue<int>());
        Assert.Contains(plan.Lines, l => l.Contains("删除批注 3"));
    }

    [Fact]
    public void 多条批注撤销必须倒序_否则删前一条会让后面的序号重排()
    {
        WriteLines(Line("t1", "word_apply_ops", "add_comment", "p2",
            """{"inserted_comment":true,"comment_indexes":[1,2,3]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal(3, plan.Ops.Count);
        Assert.Equal([3, 2, 1], plan.Ops.Select(o => o["comment_index"]!.GetValue<int>()).ToArray());
    }

    [Fact]
    public void 记录里没有批注序号时如实说只能手动删()
    {
        WriteLines(Line("t1", "word_apply_ops", "add_comment", "p2", """{"inserted_comment":true}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("没有批注序号"));
    }

    [Fact]
    public void 有结构性改动时批注也不撤_避免_说好整批不撤怎么批注没了()
    {
        WriteLines(
            Line("t1", "word_apply_ops", "add_comment", "p2",
                """{"inserted_comment":true,"comment_indexes":[1]}"""),
            Line("t1", "word_apply_ops", "insert_table", "table@9", """{"inserted_table":true}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("段落结构变更"));
    }

    [Fact]
    public void 结构性判定按op名_不依赖WordOps从未写过的before标志()
    {
        // ADR-041 之前 Journal 靠 before.inserted / deleted 标志判结构性，
        // 而 WordOps 从未写过这些标志——这段判定一直是死的。现在按 op 名从
        // OpCatalog.StructuralOps 认，即使 before 里什么标志都没有也必须整批不撤。
        WriteLines(Line("t1", "word_apply_ops", "insert_paragraph", "p3", """{"text":"旧值"}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("段落结构变更"));
    }

    // ── 撤销 ────────────────────────────────────────────────

    private static string Line(string taskId, string tool, string op, string address, string before) =>
        $$"""{"ts":"2026-10-26T01:00:00+08:00","task_id":"{{taskId}}","tool":"{{tool}}","op":"{{op}}","address":"{{address}}","before":{{before}}}""";

    private void WriteLines(params string[] lines)
    {
        Directory.CreateDirectory(_dir);
        File.WriteAllLines(Path.Combine(_dir, "journal-20261026.jsonl"), lines);
    }

    [Fact]
    public void Word的撤销走word_apply_ops而不是apply_ops()
    {
        WriteLines(Line("t1", "word_apply_ops", "set_paragraph_text", "p2",
            """{"text":"原文","style_built_in":"Normal","font":{"bold":false},"para":{"alignment":"left"}}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal("word_apply_ops", plan.Tool);
        Assert.Single(plan.Ops);
        Assert.Equal("restore_block", plan.Ops[0]["op"]!.GetValue<string>());
        Assert.Equal(2, plan.Ops[0]["paragraph"]!.GetValue<int>());
        Assert.Equal("原文", plan.Ops[0]["text"]!.GetValue<string>());
        Assert.Equal("Normal", plan.Ops[0]["style_built_in"]!.GetValue<string>());
        Assert.NotNull(plan.Ops[0]["font"]);
        Assert.NotNull(plan.Ops[0]["format"]);
    }

    [Fact]
    public void Excel的记录仍然走apply_ops()
    {
        WriteLines(Line("t1", "apply_ops", "set_values", "查!A1", """{"values":[[1]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal("apply_ops", plan.Tool);
        Assert.Equal("set_values", plan.Ops[0]["op"]!.GetValue<string>());
    }

    [Fact]
    public void 改了段落结构的任务如实说撤不了而不是乱恢复()
    {
        WriteLines(
            Line("t1", "word_apply_ops", "set_paragraph_text", "p2", """{"text":"原文"}"""),
            Line("t1", "word_apply_ops", "delete_paragraphs", "p5", """{"deleted":true,"text":"被删的那段"}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        // 一条都不恢复：段落索引在删除之后已经变了，硬恢复会写错段落
        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("段落结构变更") && s.Contains("Ctrl+Z"));
        Assert.Equal("word_apply_ops", plan.Tool);
    }

    [Fact]
    public void 插段落的记录也进skipped()
    {
        WriteLines(Line("t1", "word_apply_ops", "insert_paragraph", "p3", """{"inserted":true}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("段落结构变更"));
    }

    [Fact]
    public void 插表格的记录也进skipped()
    {
        WriteLines(Line("t1", "word_apply_ops", "insert_table", "table@12", """{"inserted_table":true}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("段落结构变更"));
    }

    [Fact]
    public void 多处正文改动逆序恢复()
    {
        WriteLines(
            Line("t1", "word_apply_ops", "set_paragraph_text", "p2", """{"text":"第二条原文"}"""),
            Line("t1", "word_apply_ops", "set_paragraph_text", "p5", """{"text":"第五条原文"}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal(2, plan.Ops.Count);
        // 逆序：先恢复后面的，再恢复前面的
        Assert.Equal(5, plan.Ops[0]["paragraph"]!.GetValue<int>());
        Assert.Equal(2, plan.Ops[1]["paragraph"]!.GetValue<int>());
    }
}
