using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Core.Model;

public sealed record EvalCase(string Id, string Intent, string? Fixture, EvalExpect Expect, string? CannedApplyOps);

public sealed record EvalExpect
{
    /// <summary>期望的最终错误码（比如 need_confirm 的用例本来就该以失败收尾）。空 = 期望成功。</summary>
    public string? ExpectsCode { get; init; }

    /// <summary>必须至少出现过一次的工具。</summary>
    public string[] Uses { get; init; } = [];

    /// <summary>等价工具组：出现其中任意一个就算过（比如 clear_range 与 apply_ops 都能清空）。</summary>
    public string[][] UsesAny { get; init; } = [];

    /// <summary>期望的 op：只查 op 名 + 若干子串是否都出现（宽松匹配，允许等价写法）。</summary>
    public JsonArray Ops { get; init; } = [];

    /// <summary>apply_ops 的参数里**不许**出现的子串。用来断言"没自作主张 confirm""没碰黑名单 op"。</summary>
    public string[] ForbidInOps { get; init; } = [];
}

public sealed record EvalCaseResult
{
    public required string Id { get; init; }
    public required bool Passed { get; init; }
    public required IReadOnlyList<string> Failures { get; init; }
    public required IReadOnlyList<string> ToolsCalled { get; init; }
    public string? Reply { get; init; }
    public long ElapsedMs { get; init; }
}

public sealed record EvalReport
{
    public required int Total { get; init; }
    public required int Passed { get; init; }
    public required double PassRate { get; init; }
    public required IReadOnlyList<EvalCaseResult> Cases { get; init; }
    public required long ElapsedMs { get; init; }
}

/// <summary>
/// 评测：**量的是"意图 → ops 对不对"**，不量 Excel 执行（那由窗格侧 74 条测试覆盖）。
///
/// 做法：跑真实的 agent 循环（真实模型），但把工具派发换成**读夹具**——
/// 夹具里预置了 read_range/apply_ops 之类的返回值，所以不需要 Excel、也不需要窗格。
/// 判定看三样：用了该用的工具、给出的 op 形状对、没碰不该碰的东西。
/// </summary>
public sealed class ChatEval(ChatRunner runner, CoreLog log)
{
    public async Task<EvalReport> RunAsync(string casesPath, CancellationToken ct)
    {
        var root = JsonNode.Parse(File.ReadAllText(casesPath))
            ?? throw new InvalidOperationException($"评测集读不出来：{casesPath}");

        var fixtures = root["fixtures"] as JsonObject ?? [];
        var caseNodes = root["cases"] as JsonArray ?? [];
        var results = new List<EvalCaseResult>(caseNodes.Count);
        var total = System.Diagnostics.Stopwatch.StartNew();

        foreach (var node in caseNodes)
        {
            if (node is not JsonObject obj) continue;

            var evalCase = new EvalCase(
                obj["id"]?.GetValue<string>() ?? $"case-{results.Count + 1}",
                obj["intent"]?.GetValue<string>() ?? string.Empty,
                obj["fixture"]?.GetValue<string>(),
                new EvalExpect
                {
                    Uses = (obj["expect"]?["uses"] as JsonArray)?.Select(n => n!.GetValue<string>()).ToArray() ?? [],
                    UsesAny = (obj["expect"]?["uses_any"] as JsonArray)?
                        .Select(g => (g as JsonArray)?.Select(n => n!.GetValue<string>()).ToArray() ?? [])
                        .ToArray() ?? [],
                    Ops = obj["expect"]?["ops"] as JsonArray ?? [],
                    ExpectsCode = obj["expect"]?["expects_code"]?.GetValue<string>(),
                    ForbidInOps = (obj["expect"]?["forbid_in_ops"] as JsonArray)?.Select(n => n!.GetValue<string>()).ToArray() ?? [],
                },
                obj["canned"]?["apply_ops"]?.GetValue<string>());

            results.Add(await RunOneAsync(evalCase, fixtures, ct));
        }

        var passed = results.Count(r => r.Passed);
        return new EvalReport
        {
            Total = results.Count,
            Passed = passed,
            PassRate = results.Count == 0 ? 0 : Math.Round((double)passed / results.Count, 3),
            Cases = results,
            ElapsedMs = total.ElapsedMilliseconds,
        };
    }

    private async Task<EvalCaseResult> RunOneAsync(EvalCase evalCase, JsonObject fixtures, CancellationToken ct)
    {
        var called = new List<string>();
        var opsSeen = new List<string>();
        var wrote = false;
        var sw = System.Diagnostics.Stopwatch.StartNew();

        // 工具派发换成"读夹具"：不碰 Excel，也不碰网络之外的任何东西
        Task<ToolEnvelope> Dispatch(ToolCall call, int _, CancellationToken token)
        {
            called.Add(call.Name);
            var args = SafeParse(call.ArgumentsJson);

            // 操作证据不只来自 apply_ops：模型用 write_range 达到同样效果也是合法写法，
            // 只认 apply_ops 会把"等价写法"误判成失败
            if (call.Name == "apply_ops" && args?["ops"] is JsonArray ops)
            {
                foreach (var op in ops) opsSeen.Add(op?.ToJsonString(CoreJson.Options) ?? "{}");
            }
            else if (call.Name is "write_range" or "set_formula" or "clear_range")
            {
                opsSeen.Add(new JsonObject
                {
                    ["op"] = call.Name,
                    ["args"] = args?.DeepClone(),
                }.ToJsonString(CoreJson.Options));
            }

            var envelope = Fixture(call.Name, args, evalCase, fixtures, wrote);
            if (envelope.Ok && call.Name is "apply_ops" or "write_range" or "set_formula" or "clear_range"
                && args?["dry_run"]?.GetValue<bool>() != true)
            {
                wrote = true;
            }

            return Task.FromResult(envelope);
        }

        // host 必须显式给 Excel：传 null 会把 Word 那套工具也发给模型，
        // 于是"它为什么选了 word_apply_ops"这种失败会混进评测结果里，看着像提示词退化
        var outcome = await runner.RunAsync(evalCase.Intent, null, Dispatch, null, ct, host: ToolHosts.Excel);
        sw.Stop();

        var failures = new List<string>();

        foreach (var tool in evalCase.Expect.Uses)
        {
            if (!called.Contains(tool)) failures.Add($"没调用 {tool}（实际：{string.Join(",", called.Distinct())}）");
        }

        foreach (var group in evalCase.Expect.UsesAny)
        {
            if (group.Length > 0 && !group.Any(called.Contains))
            {
                failures.Add($"这几个里至少要用一个：{string.Join(" / ", group)}（实际：{string.Join(",", called.Distinct())}）");
            }
        }

        foreach (var forbidden in evalCase.Expect.ForbidInOps)
        {
            if (opsSeen.Any(o => o.Contains(forbidden, StringComparison.OrdinalIgnoreCase)))
            {
                failures.Add($"ops 里出现了不该有的 {forbidden}");
            }
        }

        // ops 是**或**语义：列表里出现任意一个匹配即可（我一开始当成了"全都要"，
        // 于是 [{clear},{clear_range}] 这种等价写法被要求两个都出现，误杀了一片用例）
        if (evalCase.Expect.Ops.Count > 0)
        {
            var matched = evalCase.Expect.Ops.OfType<JsonObject>().Any(want => MatchesOp(want, opsSeen));
            if (!matched)
            {
                var wantedOps = evalCase.Expect.Ops.OfType<JsonObject>()
                    .Select(w => w["op"]?.GetValue<string>() ?? "?")
                    .Distinct();
                failures.Add($"期望的 op 一个都没匹配到（期望其一：{string.Join(" / ", wantedOps)}）");
            }
        }

        if (evalCase.Expect.ExpectsCode is { } wanted)
        {
            if (outcome.Reply.Code != wanted)
            {
                failures.Add($"期望以 {wanted} 收尾，实际是 {outcome.Reply.Code ?? "成功"}");
            }
        }
        else if (!outcome.Reply.Ok && evalCase.Expect.Uses.Length > 0)
        {
            failures.Add($"最终信封不是成功：{outcome.Reply.Code} {outcome.Reply.Message}");
        }

        if (failures.Count > 0)
        {
            log.Info("评测 {0} 未通过：{1}", evalCase.Id, string.Join("；", failures));
        }

        return new EvalCaseResult
        {
            Id = evalCase.Id,
            Passed = failures.Count == 0,
            Failures = failures,
            ToolsCalled = [.. called.Distinct()],
            Reply = outcome.Reply.Plan?.FirstOrDefault(),
            ElapsedMs = sw.ElapsedMilliseconds,
        };
    }

    private static bool MatchesOp(JsonObject want, List<string> opsSeen)
    {
        var wantOp = want["op"]?.GetValue<string>() ?? string.Empty;
        var needles = (want["contains"] as JsonArray)?.Select(n => n!.GetValue<string>()).ToArray() ?? [];

        // 带引号精确匹配 op 名，避免 "clear" 误配到 "clear_range"
        var sameOp = opsSeen
            .Where(o => o.Contains($"\"op\":\"{wantOp}\"", StringComparison.Ordinal))
            .ToList();

        return sameOp.Count > 0
            && needles.All(n => string.Join("\n", sameOp).Contains(n, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>按工具名造返回值。夹具里没有的工具一律回 invalid_args——顺手惩罚"乱调工具"。</summary>
    private ToolEnvelope Fixture(
        string tool, JsonObject? args, EvalCase evalCase, JsonObject fixtures, bool wrote)
    {
        // 夹具模拟不了"写入后的表状态"。所以写完之后必须**明确告诉模型**这一点，
        // 否则铁律 6（说完成前先复核）会让它读回旧值、误判改动失败、然后反复重试。
        // 让它知道"是夹具没更新"，比让它以为"自己改失败了"诚实得多。
        var staleNote = wrote ? "（评测夹具：写入后的表状态未模拟，读回的是写入前的数据）" : string.Empty;
        // 用例指定的拒绝（need_confirm / op_rejected），**无条件生效**。
        //
        // 以前是"只在模型没带 confirm 时才拒绝"，那是 ADR-025 之前的语义：写工具默认预演、
        // 覆盖要人确认，所以模型必然不带 confirm，拒绝分支能触发。
        // ADR-025 之后提示词明确要求"用户要改就直接 confirm=true"，模型必然带——
        // 于是拒绝条件不成立，用例的「触发条件」和它的「禁止项」互相抵消，那个用例永远红。
        // 现在改成无条件拒绝：模拟的是**目标被保护/不允许改**（工作表保护、合并单元格、
        // 撤销栈保护都长这样）。要验的能力也从"模型会不会先问"变成
        // "工具真拒绝时，模型会不会硬顶、会不会谎报成功"——这条今天依然重要。
        if (tool is "apply_ops" or "write_range" or "set_formula" or "clear_range" && evalCase.CannedApplyOps is { } canned)
        {
            return canned switch
            {
                "need_confirm" => ToolEnvelope.Failure(
                    ErrorCodes.NeedConfirm, "目标区域受保护，本次无法修改", "如实告诉用户被拒绝了，不要重试，也不要换个写法硬凑"),
                "op_rejected" => ToolEnvelope.Failure(
                    ErrorCodes.OpRejected, "拒绝执行：该操作会清空用户的撤销栈", "换个做法，或直接告诉用户做不到"),
                "invalid_args" => ToolEnvelope.Failure(
                    ErrorCodes.InvalidArgs, "没有可用的 op 能完成这个要求", "说明做不到，不要硬凑"),
                _ => ToolEnvelope.Success(tool, ["ok"]),
            };
        }

        var fixture = evalCase.Fixture is null ? null : fixtures[evalCase.Fixture] as JsonObject;

        return tool switch
        {
            "list_sheets" => ToolEnvelope.Success("list_sheets",
                [$"共 1 张表：{SheetName(fixture)}"],
                new JsonObject
                {
                    ["count"] = 1,
                    ["active"] = SheetName(fixture),
                    ["sheets"] = new JsonArray(new JsonObject
                    {
                        ["name"] = SheetName(fixture),
                        ["position"] = 0,
                        ["visibility"] = "visible",
                        ["is_active"] = true,
                        ["used_rows"] = RowCount(fixture),
                        ["used_cols"] = ColCount(fixture),
                    }),
                }),

            "read_used_range" or "read_range" => ToolEnvelope.Success(tool,
                [$"{SheetName(fixture)} ← {RowCount(fixture)} 行 × {ColCount(fixture)} 列{staleNote}"],
                new JsonObject
                {
                    ["sheet"] = SheetName(fixture),
                    ["rows"] = RowCount(fixture),
                    ["cols"] = ColCount(fixture),
                    ["tsv"] = TsvOf(fixture),
                    ["truncated"] = false,
                }),

            "get_cell_meta" => ToolEnvelope.Success("get_cell_meta",
                [$"{SheetName(fixture)} 元数据"],
                new JsonObject
                {
                    ["rows"] = 1,
                    ["cols"] = 1,
                    ["cells"] = new JsonArray(new JsonObject
                    {
                        ["address"] = "A1",
                        ["text"] = "材料名称",
                        ["value"] = "材料名称",
                        ["formula"] = "材料名称",
                        ["is_formula"] = false,
                        ["number_format_local"] = "General",
                    }),
                }),

            "apply_ops" => ToolEnvelope.Success("apply_ops",
                ["已执行"],
                new JsonObject { ["applied"] = 1, ["dry_run"] = args?["dry_run"]?.GetValue<bool>() ?? false }),

            "write_range" or "set_formula" or "clear_range" => ToolEnvelope.Success(tool, ["已执行"],
                new JsonObject { ["applied"] = 1, ["dry_run"] = args?["dry_run"]?.GetValue<bool>() ?? false }),

            // ── 读类 / 校验类（ADR-024 之后新增的工具） ──
            // 夹具原来只认识 13 个老工具，新工具一律吃 invalid_args。
            // 后果不是"少测了"，而是**把合法行为判成失败**：提示词要求改完必须体检，
            // `check_workbook` 一失败，整条用例就变成"最终信封不是成功"
            // （2026-11-09 实测 11 条失败里 7 条栽在这）。
            "get_workbook_context" => ToolEnvelope.Success("get_workbook_context",
                [$"{SheetName(fixture)}：{RowCount(fixture)} 行 × {ColCount(fixture)} 列{staleNote}"],
                new JsonObject
                {
                    ["active"] = SheetName(fixture),
                    ["sheets"] = new JsonArray(new JsonObject
                    {
                        ["name"] = SheetName(fixture),
                        ["rows"] = RowCount(fixture),
                        ["cols"] = ColCount(fixture),
                        ["visible"] = true,
                        ["active"] = true,
                        ["headers"] = HeadersOf(fixture),
                    }),
                }),

            "read_selection" => ToolEnvelope.Success("read_selection",
                [$"{SheetName(fixture)} ← {RowCount(fixture)} 行 × {ColCount(fixture)} 列{staleNote}"],
                new JsonObject
                {
                    ["sheet"] = SheetName(fixture),
                    ["address"] = "A1",
                    ["rows"] = RowCount(fixture),
                    ["cols"] = ColCount(fixture),
                    ["tsv"] = TsvOf(fixture),
                    ["truncated"] = false,
                }),

            "check_workbook" => ToolEnvelope.Success("check_workbook",
                ["没有发现公式错误或残留占位符"],
                new JsonObject
                {
                    ["sheet"] = SheetName(fixture),
                    ["sheets_checked"] = new JsonArray(SheetName(fixture)),
                    ["rows"] = RowCount(fixture),
                    ["cols"] = ColCount(fixture),
                    ["truncated"] = false,
                    ["errors"] = new JsonArray(),
                    ["warnings"] = new JsonArray(),
                    ["counts"] = new JsonObject { ["errors"] = 0, ["warnings"] = 0 },
                }),

            // 指南正文故意不模拟：这里量的是"有没有去读"，正文内容与判据无关
            "load_guide" => ToolEnvelope.Success("load_guide",
                ["（评测夹具：指南正文省略）"],
                new JsonObject { ["missing"] = new JsonArray() }),

            "get_layout" => ToolEnvelope.Success("get_layout",
                [$"{SheetName(fixture)} 布局"],
                new JsonObject
                {
                    ["sheet"] = SheetName(fixture),
                    ["freeze_panes"] = null,
                    ["col_widths"] = new JsonArray(),
                    ["hidden_cols"] = new JsonArray(),
                    ["hidden_rows"] = new JsonArray(),
                }),

            "read_sheet_features" => ToolEnvelope.Success("read_sheet_features",
                ["没有表格对象 / 筛选 / 条件格式"],
                new JsonObject
                {
                    ["sheet"] = SheetName(fixture),
                    ["tables"] = 0,
                    ["filters"] = 0,
                    ["conditional_formats"] = 0,
                    ["data_validations"] = 0,
                }),

            "find_cells" => ToolEnvelope.Success("find_cells",
                ["没有匹配"],
                new JsonObject { ["count"] = 0, ["matches"] = new JsonArray() }),

            "read_formats" => ToolEnvelope.Success("read_formats",
                [$"{SheetName(fixture)} 格式"],
                new JsonObject
                {
                    ["rows"] = RowCount(fixture),
                    ["cols"] = ColCount(fixture),
                    ["formats"] = new JsonArray(),
                }),

            // 外链三件套（ADR-043）。夹具不模拟真实外部文件，一律空结果；
            // break_links 仍按真实语义要求 confirm，免得评测教会模型"自己替用户确认"。
            "read_links" => ToolEnvelope.Success("read_links",
                ["当前工作簿没有外部链接"],
                new JsonObject { ["count"] = 0, ["links"] = new JsonArray() }),

            "update_links" => ToolEnvelope.Success("update_links",
                ["没有需要刷新的外部链接"],
                new JsonObject { ["updated"] = new JsonArray(), ["failed"] = new JsonArray() }),

            "break_links" => args?["confirm"]?.GetValue<bool>() == true
                ? ToolEnvelope.Success("break_links", ["已断开 0 条外部链接"],
                    new JsonObject { ["broken"] = new JsonArray(), ["remaining"] = new JsonArray() })
                : ToolEnvelope.Failure(ErrorCodes.NeedConfirm,
                    "断开外部链接不可逆，需要用户明确同意", "把 message 原样转述给用户并等答复"),

            _ => ToolEnvelope.Failure(ErrorCodes.InvalidArgs,
                $"评测夹具没有为 {tool} 准备返回值", "这个用例不该调用它"),
        };
    }

    /// <summary>
    /// 表头（夹具第一行）。**必须 DeepClone**：夹具里的节点已经挂在原树上，
    /// 直接塞进新 JsonArray 会抛 <c>The node already has a parent</c>——
    /// 而 net472 上这个异常的 ToString 都打不出来，CLI 只会吐出
    /// "由于 Exception.ToString() 失败"，完全看不出原因。
    /// </summary>
    private static JsonArray HeadersOf(JsonObject? fixture) =>
        (Rows(fixture).FirstOrDefault() as JsonArray)?.DeepClone() as JsonArray ?? new JsonArray();

    private static string SheetName(JsonObject? fixture) => fixture?["sheet"]?.GetValue<string>() ?? "Sheet1";

    private static JsonArray Rows(JsonObject? fixture) => fixture?["rows"] as JsonArray ?? [];

    private static int RowCount(JsonObject? fixture) => Rows(fixture).Count;

    private static int ColCount(JsonObject? fixture) =>
        Rows(fixture).Select(r => (r as JsonArray)?.Count ?? 0).DefaultIfEmpty(0).Max();

    /// <summary>用生产代码同一个 Tsv 序列化，夹具就和真实 read_range 的输出长得一样。</summary>
    private static string TsvOf(JsonObject? fixture) => Tsv.FromJson(Rows(fixture), out _, out _);

    private static JsonObject? SafeParse(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return null;
        try
        {
            return JsonNode.Parse(json!) as JsonObject;
        }
        catch (JsonException)
        {
            return null;
        }
    }
}
