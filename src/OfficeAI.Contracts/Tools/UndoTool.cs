using System.ComponentModel;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// <c>undo</c>：撤销一次写批。
///
/// 为什么要有它：写工具会把改动记进 journal（`users/journal/journal-YYYYMMDD.jsonl`），
/// 但**从来没有入口去消费它**——原来的撤销藏在已退役的 TaskRunner 里（ADR-024 换架构时一起没了）。
/// 结果就是"能改不能撤"，而改文档这件事恰恰最需要能退回去。
///
/// **两个宿主共用**（<see cref="ToolHosts.Any"/>）：用户不会记得"Excel 能撤、Word 不能"。
/// 恢复哪一套 op 由 journal 里记的 tool 决定（`apply_ops` / `word_apply_ops`），
/// 规划逻辑在 <c>Journal.PlanUndo</c>——那段 ADR-020 就写好了，一直没人调。
/// </summary>
[Tool("undo",
    "撤销一次写批。task_id 有两种：写批回执里的 host_undo_id（走 Word 自己的撤销栈，"
    + "能退结构性改动，但只限最近一批）；或者 detail.journal（按 journal 反推，能给更早的批次用，"
    + "但结构变更撤不了，会在 detail.skipped 里说清楚）。不给 task_id 就撤最近一次 journal 批次。",
    Mutating = true,
    Host = ToolHosts.Any)]
public sealed record UndoArgs : IToolArgs
{
    [Description("要撤销的 task_id：写批回执里的 host_undo_id 或 detail.journal。省略就取最近一次 journal 批次。")]
    public string? TaskId { get; init; }

    [Description("false（默认）只列出会恢复什么，不动文档；true 才真恢复。")]
    public bool? Confirm { get; init; }

    public bool EffectiveConfirm => Confirm == true;

    public string? Validate() => null;

    public JsonObject ToWire() => Wire.Obj()
        .Put("task_id", TaskId)
        .Put("confirm", EffectiveConfirm);
}
