using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Core;

namespace OfficeAI.Tests;

/// <summary>
/// journal 的两条红线：
/// 1. 只记被改到的区域的改动前值，**禁止整表快照**；
/// 2. dry_run 不落盘——所以在没有 undo_records 时一条都不许写。
/// </summary>
public sealed class JournalTests : IDisposable
{
    private readonly string _dir = Path.Combine(
        Path.GetTempPath(), "officeai-journal-" + Guid.NewGuid().ToString("N")[..8]);

    public void Dispose()
    {
        if (Directory.Exists(_dir)) Directory.Delete(_dir, recursive: true);
    }

    private static JsonObject Detail(JsonArray records) => new() { ["undo_records"] = records };

    private static JsonObject Record(string op, string address, JsonNode before) => new()
    {
        ["op"] = op,
        ["address"] = address,
        ["before"] = before,
    };

    private string[] Lines()
    {
        var file = Directory.GetFiles(_dir, "journal-*.jsonl").SingleOrDefault();
        return file is null ? [] : File.ReadAllLines(file);
    }

    [Fact]
    public void dry_run没有undo_records时一条都不写()
    {
        var journal = new Journal(_dir);

        var written = journal.Append("t1", "apply_ops", new JsonObject
        {
            ["op_count"] = 2,
            ["dry_run"] = true,
            ["applied"] = 0,
            ["undo_records"] = new JsonArray(),
        });

        Assert.Equal(0, written);
        Assert.Empty(Directory.GetFiles(_dir, "journal-*.jsonl"));
    }

    [Fact]
    public void 每条改动写一行且只含改动前值()
    {
        var journal = new Journal(_dir);

        var written = journal.Append("task-1", "apply_ops", Detail(new JsonArray
        {
            Record("set_values", "Sheet1!B2:C2",
                new JsonObject { ["values"] = new JsonArray { new JsonArray { 1, 2 } } }),
            Record("clear", "Sheet1!A1",
                new JsonObject { ["values"] = new JsonArray { new JsonArray { "旧值" } } }),
        }));

        Assert.Equal(2, written);

        var lines = Lines();
        Assert.Equal(2, lines.Length);

        using var first = JsonDocument.Parse(lines[0]);
        var root = first.RootElement;
        Assert.Equal("task-1", root.GetProperty("task_id").GetString());
        Assert.Equal("apply_ops", root.GetProperty("tool").GetString());
        Assert.Equal("set_values", root.GetProperty("op").GetString());
        Assert.Equal("Sheet1!B2:C2", root.GetProperty("address").GetString());
        Assert.Equal(1, root.GetProperty("before").GetProperty("values")[0][0].GetInt32());

        // 不许出现整表快照之类的东西
        Assert.False(root.TryGetProperty("snapshot", out _));
        Assert.False(root.TryGetProperty("all_sheets", out _));
    }

    [Fact]
    public void 超过上限时标truncated而不是抄整表()
    {
        var journal = new Journal(_dir);

        // 3000 格，超过 2000 的上限
        var rows = new JsonArray();
        for (var r = 0; r < 30; r++)
        {
            var line = new JsonArray();
            for (var c = 0; c < 100; c++) line.Add(r * 100 + c);
            rows.Add(line);
        }

        journal.Append("t2", "apply_ops", Detail(new JsonArray
        {
            Record("set_values", "Sheet1!A1:CV30", new JsonObject { ["values"] = rows }),
        }));

        using var doc = JsonDocument.Parse(Lines()[0]);
        var before = doc.RootElement.GetProperty("before");

        Assert.True(before.GetProperty("truncated").GetBoolean());
        Assert.Equal(3000, before.GetProperty("cells").GetInt32());
        Assert.Equal(30, before.GetProperty("rows").GetInt32());
        // 只留一小片样本，绝不回退成整表
        Assert.True(before.GetProperty("sample").GetArrayLength() <= 1);
    }

    [Fact]
    public void 没有undo_records字段时安全返回0()
    {
        var journal = new Journal(_dir);

        Assert.Equal(0, journal.Append("t3", "read_range", null));
        Assert.Equal(0, journal.Append("t3", "read_range", new JsonObject { ["rows"] = 5 }));
        Assert.Empty(Directory.GetFiles(_dir, "journal-*.jsonl"));
    }

    /* ── 任务级撤销：把 journal 读回来反推写操作 ───────────────
     * 这是唯一一处会反推写操作的地方，判错的后果是"撤销把别的区域改了"
     * 或者"撤销完公式变成了值"。 */

    private void WriteLines(params string[] lines)
    {
        Directory.CreateDirectory(_dir);
        File.WriteAllLines(Path.Combine(_dir, "journal-20261023.jsonl"), lines);
    }

    private static string Line(string taskId, string op, string address, string? before = null) =>
        before is null
            ? $$"""{"ts":"2026-10-23T01:00:00+08:00","task_id":"{{taskId}}","tool":"apply_ops","op":"{{op}}","address":"{{address}}","before":null}"""
            : $$"""{"ts":"2026-10-23T01:00:00+08:00","task_id":"{{taskId}}","tool":"apply_ops","op":"{{op}}","address":"{{address}}","before":{{before}}}""";

    [Fact]
    public void 撤销只取指定任务的记录()
    {
        WriteLines(
            Line("t1", "set_values", "查!A1", """{"values":[[1]]}"""),
            Line("t2", "set_values", "查!B1", """{"values":[[2]]}"""),
            Line("t1", "set_values", "查!A2", """{"values":[[3]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal(2, plan.Records);
        Assert.Equal(2, plan.Ops.Count);
        Assert.All(plan.Ops, o => Assert.Equal("set_values", o["op"]!.GetValue<string>()));
    }

    [Fact]
    public void detail_journal的条数后缀原样传回也能撤()
    {
        // 写工具返回 detail.journal = "word-20261110-180013:1"（冒号后是写入条数），
        // 但 journal 行里的 task_id 只有前半段。工具描述让模型原样传回，
        // 以前 Exists / Read 直接拿全串比对，undo 一律回 "journal 里没有任务"。
        WriteLines(Line("word-20261110-180013", "set_values", "查!A1", """{"values":[[1]]}"""));

        var journal = new Journal(_dir);
        Assert.True(journal.Exists("word-20261110-180013:1"));
        Assert.Single(journal.Read("word-20261110-180013:1"));

        var plan = journal.PlanUndo("word-20261110-180013:1");
        Assert.Equal(1, plan.Records);
        Assert.Single(plan.Ops);
        Assert.Equal("set_values", plan.Ops[0]["op"]!.GetValue<string>());
    }

    [Theory]
    [InlineData("word-20261110-180013:1", "word-20261110-180013")]
    [InlineData("pane-20261109-191925:12", "pane-20261109-191925")]
    [InlineData("task-1", "task-1")]           // 没后缀，原样
    [InlineData("a:b", "a:b")]                 // 冒号后不是数字，别误伤
    [InlineData("x:", "x:")]
    [InlineData(":1", ":1")]
    public void 任务号只在数字后缀时去掉(string given, string expected)
    {
        Assert.Equal(expected, Journal.NormalizeTaskId(given));
    }

    [Fact]
    public void 同一区域改过两次时逆序恢复_最终落回最早的before()
    {
        // 原值 1 → 改成 2（记 before=1）→ 改成 3（记 before=2）。
        // 逆序恢复才回到 1；正序恢复会停在 2，看着像没撤干净
        WriteLines(
            Line("t1", "set_values", "查!A1", """{"values":[[1]]}"""),
            Line("t1", "set_values", "查!A1", """{"values":[[2]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal(2, plan.Ops.Count);
        Assert.Equal(2, plan.Ops[0]["values"]![0]![0]!.GetValue<int>());
        Assert.Equal(1, plan.Ops[1]["values"]![0]![0]!.GetValue<int>());
    }

    [Fact]
    public void 原来是公式的恢复成set_formulas而不是写死值()
    {
        WriteLines(Line("t1", "set_values", "查!B2",
            """{"values":[[110]],"formulas":[["=A2*1.1"]],"number_format_local":[["General"]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        // 两条：先恢复公式，再恢复数字格式（真实 journal 一定有 format，别假设只有一条）
        Assert.Equal(2, plan.Ops.Count);
        Assert.Equal("set_formulas", plan.Ops[0]["op"]!.GetValue<string>());

        /* 字段名必须是 formulas。这条断言以前写的是 values —— 而这正是 bug 本身：
         * set_formulas 读的是 OpItem.Formulas，给 values 会被规划阶段当"缺必填"挡回来，
         * 于是 undo 恢复公式永远 need_fix。测试当时钉的是错名字，等于替 bug 站岗，
         * 所以"撤销公式"这条链路一直是坏的却全绿（2026-11-11 真机验收撞出来）。 */
        Assert.Equal("=A2*1.1", plan.Ops[0]["formulas"]![0]![0]!.GetValue<string>());
        Assert.Null(plan.Ops[0]["values"]);
        Assert.Equal("set_number_format", plan.Ops[1]["op"]!.GetValue<string>());
    }

    [Fact]
    public void 格式类改动如实进skipped而不是假装撤销了()
    {
        WriteLines(
            Line("t1", "format_range", "查!A1:B2"),
            Line("t1", "set_values", "查!C1", """{"values":[[1]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Single(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("format_range") && s.Contains("Excel 自己的撤销"));
    }

    [Fact]
    public void 超过格数上限的记录标truncated且不尝试恢复()
    {
        WriteLines(Line("t1", "set_values", "查!A1:D1000",
            """{"truncated":true,"cells":4000,"rows":1000,"sample":[[1,2]],"number_format_local":[["General"]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Empty(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("无法完整恢复"));
    }

    [Fact]
    public void 统一格式的区域额外生成一条set_number_format()
    {
        WriteLines(Line("t1", "set_values", "查!A1:B1",
            """{"values":[[1,2]],"number_format_local":[["0.00","0.00"]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal(2, plan.Ops.Count);
        Assert.Equal("set_values", plan.Ops[0]["op"]!.GetValue<string>());
        Assert.Equal("set_number_format", plan.Ops[1]["op"]!.GetValue<string>());
        Assert.Equal("0.00", plan.Ops[1]["format"]!.GetValue<string>());
    }

    [Fact]
    public void 区域里格式五花八门时只恢复值并说明格式需手动()
    {
        WriteLines(Line("t1", "set_values", "查!A1:B1",
            """{"values":[[1,2]],"number_format_local":[["0.00","General"]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Single(plan.Ops);
        Assert.Contains(plan.Skipped, s => s.Contains("2 种数字格式"));
    }

    [Fact]
    public void 撤销时没有记录就是空计划()
    {
        WriteLines(Line("t1", "set_values", "查!A1", """{"values":[[1]]}"""));

        var plan = new Journal(_dir).PlanUndo("不存在的任务");

        Assert.Equal(0, plan.Records);
        Assert.Empty(plan.Ops);
    }

    [Fact]
    public void Exists只判断有没有记录()
    {
        WriteLines(Line("t1", "set_values", "查!A1", """{"values":[[1]]}"""));

        var journal = new Journal(_dir);
        Assert.True(journal.Exists("t1"));
        Assert.False(journal.Exists("t2"));
        Assert.False(journal.Exists("t"), "不能因为是子串就命中");
    }

    [Fact]
    public void 坏行不影响其余记录()
    {
        WriteLines(
            "这一行不是 JSON",
            Line("t1", "set_values", "查!A1", """{"values":[[1]]}"""));

        var plan = new Journal(_dir).PlanUndo("t1");

        Assert.Equal(1, plan.Records);
        Assert.Single(plan.Ops);
    }
}
