using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;


namespace OfficeAI.Core;

/// <summary>
/// 改动前值记录。
///
/// 两条硬规则：
/// 1. **只记被改到的区域的改动前值**（`before.values` / `before.number_format_local`），
///    禁止整表快照——整表快照既慢又会把用户工作簿里的无关内容抄进磁盘。
/// 2. 只有**真正落盘**的批才写：dry_run 不产生 undo_records，因此这里一条都不会写。
///
/// 为什么用 JSONL 而不是 SQLite：现在只需要"追加 + 事后翻看"，不需要查询。
/// JSONL 可 grep、可 diff、坏一行不影响其他行。真需要"按任务查撤销记录"时再迁 SQLite。
/// </summary>
public sealed class Journal
{
    /// <summary>单条记录最多抄多少格。超过就只记形状，并标 truncated。</summary>
    public const int MaxCellsPerRecord = 2000;

    private readonly string _dir;
    private readonly object _gate = new();

    public Journal(string directory)
    {
        _dir = directory;
        Directory.CreateDirectory(_dir);
    }

    /// <summary>
    /// 从工具信封的 <c>detail.undo_records</c> 里取改动前值并落盘。
    /// 返回写入条数（dry_run 或读类工具返回 0）。
    /// </summary>
    public int Append(string taskId, string tool, JsonNode? detail)
    {
        if (detail is not JsonObject obj) return 0;
        if (obj["undo_records"] is not JsonArray records || records.Count == 0) return 0;

        var file = Path.Combine(_dir, $"journal-{DateTime.Now:yyyyMMdd}.jsonl");
        var lines = new List<string>(records.Count);

        foreach (var node in records)
        {
            if (node is not JsonObject record) continue;

            var before = record["before"] as JsonObject;
            var record2 = new JsonObject
            {
                ["ts"] = DateTimeOffset.Now.ToString("O"),
                ["task_id"] = taskId,
                ["tool"] = tool,
                ["op"] = record["op"]?.GetValue<string>(),
                ["address"] = record["address"]?.GetValue<string>(),
                ["before"] = Trim(before),
            };

            lines.Add(record2.ToJsonString(CoreJson.Options));
        }

        if (lines.Count == 0) return 0;

        lock (_gate)
        {
            // 追加写：ReadWrite 共享，方便一边跑一边 tail
            using var stream = new FileStream(file, FileMode.Append, FileAccess.Write, FileShare.ReadWrite);
            using var writer = new StreamWriter(stream, new UTF8Encoding(false));
            foreach (var line in lines) writer.WriteLine(line);
        }

        return lines.Count;
    }

    /// <summary>
    /// 这个任务有没有留下改动记录。只给界面判断"要不要显示撤销按钮"用，
    /// 所以**不解析 JSON、找到一条就返回**：正常任务是刚写完的，第一条就命中。
    /// </summary>
    /// <summary>
    /// 最近一次写批的 task_id（没有就 null）。给"撤销刚才那个"用——
    /// 用户说"撤回"，不会记得那串 <c>pane-20261109-191925:1</c>。
    /// </summary>
    public string? LatestTaskId()
    {
        if (!Directory.Exists(_dir)) return null;

        var files = Directory.GetFiles(_dir, "journal-*.jsonl");
        Array.Sort(files, (a, b) => string.CompareOrdinal(b, a));

        foreach (var file in files)
        {
            var lines = File.ReadAllLines(file);
            for (var i = lines.Length - 1; i >= 0; i--)
            {
                if (string.IsNullOrWhiteSpace(lines[i])) continue;

                try
                {
                    var row = JsonNode.Parse(lines[i]) as JsonObject;
                    var task = row?["task_id"]?.GetValue<string>();
                    if (!string.IsNullOrWhiteSpace(task)) return task;
                }
                catch (JsonException)
                {
                    // 坏行跳过，继续往前找
                }
            }
        }

        return null;
    }

    /// <summary>
    /// 写工具的 <c>detail.journal</c> 形如 <c>word-20261110-180013:1</c>：
    /// 冒号后面是本次写入的记录条数，而 journal 行里的 <c>task_id</c> 只有前半段。
    /// 工具描述明确让模型/用户把 <c>detail.journal</c> 原样传回 <c>undo</c>，
    /// 所以两个宿主都必须在查记录前去掉这个后缀；不带后缀的旧写法也照常可用。
    /// 只在「冒号后全是数字」时去掉，避免误伤本来就带冒号的任务号。
    /// </summary>
    public static string NormalizeTaskId(string taskId)
    {
        if (string.IsNullOrWhiteSpace(taskId)) return taskId;

        var sep = taskId.LastIndexOf(':');
        if (sep <= 0 || sep == taskId.Length - 1) return taskId;

        for (var i = sep + 1; i < taskId.Length; i++)
        {
            if (!char.IsDigit(taskId[i])) return taskId;
        }

        return taskId.Substring(0, sep);
    }

    public bool Exists(string taskId)
    {
        if (!Directory.Exists(_dir)) return false;
        taskId = NormalizeTaskId(taskId);
        var needle = $"\"{taskId}\"";

        // 从最新的文件往回扫：跨零点的任务也只在最近两个文件里
        var files = Directory.GetFiles(_dir, "journal-*.jsonl");
        Array.Sort(files, (a, b) => string.CompareOrdinal(b, a));

        foreach (var file in files)
        {
            foreach (var line in File.ReadLines(file))
            {
                if (line.IndexOf(needle, StringComparison.Ordinal) >= 0) return true;
            }
        }

        return false;
    }

    /// <summary>
    /// 按任务号把 journal 里的记录读回来。跨零点的任务会落在两个文件里，所以按文件名顺序扫全部。
    /// 坏行跳过：一行坏了不该让整个撤销失败。
    /// </summary>
    public IReadOnlyList<JsonObject> Read(string taskId)
    {
        var hits = new List<JsonObject>();
        if (!Directory.Exists(_dir)) return hits;
        taskId = NormalizeTaskId(taskId);

        foreach (var file in Directory.GetFiles(_dir, "journal-*.jsonl").OrderBy(f => f, StringComparer.Ordinal))
        {
            foreach (var line in File.ReadLines(file))
            {
                if (string.IsNullOrWhiteSpace(line)) continue;

                JsonObject? obj;
                try
                {
                    obj = JsonNode.Parse(line) as JsonObject;
                }
                catch (JsonException)
                {
                    continue;
                }

                if (obj?["task_id"]?.GetValue<string>() != taskId) continue;
                hits.Add(obj);
            }
        }

        return hits;
    }

    /// <summary>
    /// 生成"把这个任务改回去"的 op 批。**故意只做能如实做到的部分**：
    /// journal 记了值和（现在的）公式，没记格式/列宽/结构，所以这些如实列进 Skipped，
    /// 而不是假装撤销干净了。
    /// </summary>
    public UndoPlan PlanUndo(string taskId)
    {
        var records = Read(taskId);

        // 哪个宿主改的，就用哪个宿主的 op 恢复。混在一批里是不可能的：
        // 一个任务只在一个宿主的窗格里跑。
        var tool = records
            .Select(r => r["tool"] is JsonValue v && v.TryGetValue<string>(out var t) ? t : null)
            .FirstOrDefault(t => !string.IsNullOrEmpty(t)) ?? "apply_ops";

        if (tool == "word_apply_ops") return PlanWordUndo(records);

        var ops = new List<JsonObject>();
        var lines = new List<string>();
        var skipped = new List<string>();

        // 逆序：同一区域被改过两次时，先恢复后一次再恢复前一次，最终才落在最早的 before。
        // 正序恢复会把最终值留成"中间那次"，看着像没撤干净。
        for (var i = records.Count - 1; i >= 0; i--)
        {
            var rec = records[i];
            var op = rec["op"]?.GetValue<string>() ?? "?";
            var address = rec["address"]?.GetValue<string>();

            if (string.IsNullOrWhiteSpace(address))
            {
                skipped.Add($"第 {i + 1} 条 {op}：记录里没有地址，跳过");
                continue;
            }

            if (rec["before"] is not JsonObject before)
            {
                skipped.Add($"{address}（{op}）：格式/结构类改动 journal 不记，只能用 Excel 自己的撤销");
                continue;
            }

            if (before["truncated"]?.GetValue<bool>() == true)
            {
                skipped.Add($"{address}（{op}）：超过 {MaxCellsPerRecord} 格，只存了样本，无法完整恢复");
                continue;
            }

            var restored = false;

            if (before["formulas"] is JsonArray formulas && HasFormula(formulas))
            {
                ops.Add(new JsonObject
                {
                    ["op"] = "set_formulas",
                    ["address"] = address,
                    // 字段名必须是 formulas：set_formulas 读的是 OpItem.Formulas，
                    // 写成 values 会被规划阶段当成"缺必填"挡回来（need_fix），
                    // 而 undo 只测过恢复值、没测过恢复公式，这个错一直没被撞见。
                    ["formulas"] = formulas.DeepClone(),
                });
                lines.Add($"恢复公式 {address}（{CountCells(formulas)} 格）");
                restored = true;
            }
            else if (before["values"] is JsonArray values)
            {
                ops.Add(new JsonObject
                {
                    ["op"] = "set_values",
                    ["address"] = address,
                    ["values"] = values.DeepClone(),
                });
                lines.Add($"恢复内容 {address}（{CountCells(values)} 格）");
                restored = true;
            }

            // 数字格式单独一条：set_values 会把格式刷成常规，不跟着恢复就是"值回来了、样子变了"
            if (before["number_format_local"] is JsonArray formats)
            {
                var distinct = DistinctFormats(formats);
                if (distinct.Count == 1)
                {
                    ops.Add(new JsonObject
                    {
                        ["op"] = "set_number_format",
                        ["address"] = address,
                        ["format"] = distinct[0],
                    });
                }
                else if (distinct.Count > 1)
                {
                    skipped.Add($"{address}：这片区域有 {distinct.Count} 种数字格式，一条 op 恢复不了，值已恢复、格式请手动刷");
                }
            }

            if (!restored)
            {
                skipped.Add($"{address}（{op}）：记录里没有可恢复的值");
            }
        }

        return new UndoPlan
        {
            Records = records.Count,
            Ops = ops,
            Lines = lines,
            Skipped = skipped,
            Tool = tool,
        };
    }

    /// <summary>
    /// Word 的恢复计划。**只做能如实做到的**：正文 + 样式 + 字体 + 段落格式。
    ///
    /// 为什么结构性改动一律不恢复：journal 记的是**改动前**的段落索引，而删除/插入段落
    /// 会改变之后所有段落的索引。要精确回填得重建"索引映射表"，那是另一个功能；
    /// 在没有它之前硬恢复，会把内容写进错误的段落——**静默改错地方比撤不干净更糟**。
    /// Word 宿主已把每次真实写批包成一个自定义撤销单元（ADR-042），用户按一次 Ctrl+Z
    /// 能整批退回；这里只说 journal 反推不了，不再写「我们从不碰它的撤销栈」。
    /// </summary>
    private static UndoPlan PlanWordUndo(IReadOnlyList<JsonObject> records)
    {
        var ops = new List<JsonObject>();
        var lines = new List<string>();
        var skipped = new List<string>();

        static bool Flag(JsonObject? before, string key) =>
            before?[key] is JsonValue v && v.TryGetValue<bool>(out var b) && b;

        /* 结构性改动整批不撤。清单只从 OpCatalog.StructuralOps(word) 出（ADR-041）：
         * 以前靠 before 里的 inserted/deleted/inserted_table/inserted_toc 标志判定，
         * 但 WordOps 从未写过这些标志——那段判定一直是死的，撤销会按旧段落索引
         * 把内容写到错段落上。改成按 op 名认，才和 Preflight / 提示词同源。 */
        var structuralNames = new HashSet<string>(
            OfficeAI.Contracts.Tools.OpCatalog.StructuralOps(OfficeAI.Contracts.Tools.ToolHosts.Word),
            StringComparer.Ordinal);

        var structural = records.FirstOrDefault(r =>
            structuralNames.Contains(r["op"]?.GetValue<string>() ?? string.Empty));

        // 批注是"加了能删"的唯一一种结构外改动。COM 里 Comment.Id 根本不存在，
        // 只有会重排的 Index（ADR-041 探测实证）：Comments.Add 返回对象的 Index
        // 记进 before.comment_indexes，撤销时**倒序**删——正序删会让后面的序号全部左移。
        // 有结构性改动时整批不撤，批注也跟着不删：否则用户看到
        // "说好整批不撤，怎么批注没了"。
        if (structural is null)
        {
            var commentIndexes = new List<int>();
            foreach (var rec in records)
            {
                if (rec["before"] is not JsonObject b || !Flag(b, "inserted_comment")) continue;

                if (b["comment_indexes"] is JsonArray array)
                {
                    foreach (var node in array)
                    {
                        if (node is JsonValue value && value.TryGetValue<int>(out var index) && index > 0)
                        {
                            commentIndexes.Add(index);
                        }
                    }
                }
                else if (b["comment_index"] is JsonValue single && single.TryGetValue<int>(out var one) && one > 0)
                {
                    // 兼容早期单条记录（旧格式）：单独一个序号
                    commentIndexes.Add(one);
                }
                else
                {
                    skipped.Add($"{rec["address"]?.GetValue<string>()}（add_comment）：记录里没有批注序号，只能手动删");
                }
            }

            commentIndexes.Sort((a, b) => b.CompareTo(a)); // 倒序：先删大的，小的不受影响
            foreach (var index in commentIndexes)
            {
                ops.Add(new JsonObject { ["op"] = "delete_comment", ["comment_index"] = index });
                lines.Add($"删除批注 {index}");
            }
        }

        if (structural is not null)
        {
            var what = structural["address"]?.GetValue<string>() is { Length: > 0 } addr ? addr : "某处";
            skipped.Add($"{what}：这批改动包含段落结构变更（插入/删除段落或表格），"
                + "段落索引已经变了，自动恢复会把内容写错段落——"
                + OfficeAI.Contracts.Tools.WordUndoUnit.SkippedHint());
            return new UndoPlan
            {
                Records = records.Count,
                Ops = ops,
                Lines = lines,
                Skipped = skipped,
                Tool = "word_apply_ops",
            };
        }

        for (var i = records.Count - 1; i >= 0; i--)
        {
            var rec = records[i];
            var address = rec["address"]?.GetValue<string>();
            var opName = rec["op"]?.GetValue<string>() ?? "?";

            if (string.IsNullOrWhiteSpace(address) || !address!.StartsWith("p", StringComparison.Ordinal)
                || !int.TryParse(address.Substring(1), out var index) || index < 1)
            {
                skipped.Add($"第 {i + 1} 条 {opName}：记录里没有可用的段落地址，跳过");
                continue;
            }

            if (rec["before"] is not JsonObject before)
            {
                skipped.Add($"{address}：记录里没有改动前值，跳过");
                continue;
            }

            // 批注记录已经在上面换成 delete_comment 了，**不能再进 restore_block**：
            // 它的 before 里没有 text，硬走恢复会把这一段正文写成空串
            if (before["inserted_comment"] is not null || before["deleted_comment"] is not null
                || structuralNames.Contains(opName)) continue;

            var restore = new JsonObject
            {
                ["op"] = "restore_block",
                ["paragraph"] = index,
                ["text"] = before["text"]?.DeepClone() ?? string.Empty,
            };

            if (before["style_built_in"] is JsonValue style
                && style.TryGetValue<string>(out var styleText) && styleText.Length > 0)
            {
                restore["style_built_in"] = styleText;
            }

            if (before["font"] is JsonObject font && font.Count > 0) restore["font"] = font.DeepClone();
            if (before["para"] is JsonObject para && para.Count > 0) restore["format"] = para.DeepClone();

            ops.Add(restore);
            lines.Add($"恢复 {address} 的正文与格式");
        }

        return new UndoPlan
        {
            Records = records.Count,
            Ops = ops,
            Lines = lines,
            Skipped = skipped,
            Tool = "word_apply_ops",
        };
    }

    /// <summary>批量以 <c>op</c> 写值的记录里，有没有一处原来是公式。</summary>
    private static bool HasFormula(JsonArray formulas)
    {
        foreach (var row in formulas)
        {
            if (row is not JsonArray cells) continue;
            foreach (var cell in cells)
            {
                if (cell is JsonValue v && v.TryGetValue<string>(out var s) && s.StartsWith("=", StringComparison.Ordinal)) return true;
            }
        }

        return false;
    }

    private static int CountCells(JsonArray grid)
    {
        var n = 0;
        foreach (var row in grid)
        {
            if (row is JsonArray cells) n += cells.Count;
        }

        return n;
    }

    /// <summary>格式矩阵里出现了哪几种格式（保持出现顺序，方便原样报给用户）。</summary>
    private static List<string> DistinctFormats(JsonArray formats)
    {
        var seen = new List<string>();
        foreach (var row in formats)
        {
            if (row is not JsonArray cells) continue;
            foreach (var cell in cells)
            {
                var s = cell is JsonValue v && v.TryGetValue<string>(out var text) ? text : null;
                if (string.IsNullOrEmpty(s) || seen.Contains(s!)) continue;
                seen.Add(s!);
            }
        }

        return seen;
    }

    /// <summary>超上限时只保留形状与一小片样本，并明确标 truncated（不回退成"整表快照"）。</summary>
    private static JsonNode? Trim(JsonObject? before)
    {
        if (before is null) return null;
        if (before["values"] is not JsonArray rows) return before.DeepClone();

        var cellCount = 0;
        foreach (var row in rows)
        {
            if (row is JsonArray line) cellCount += line.Count;
        }

        if (cellCount <= MaxCellsPerRecord) return before.DeepClone();

        var sample = new JsonArray();
        var taken = 0;
        foreach (var row in rows)
        {
            if (row is not JsonArray line) continue;
            var copy = new JsonArray();
            foreach (var cell in line)
            {
                if (taken >= 5) break;
                copy.Add(cell?.DeepClone());
                taken++;
            }
            sample.Add(copy);
            if (taken >= 5) break;
        }

        return new JsonObject
        {
            ["truncated"] = true,
            ["cells"] = cellCount,
            ["rows"] = rows.Count,
            ["sample"] = sample,
            ["number_format_local"] = before["number_format_local"]?.DeepClone(),
        };
    }
}

/// <summary>
/// 一个任务的撤销计划。Ops 是能直接交给 apply_ops 的恢复批；
/// Lines / Skipped 是给人看的话——**恢复不了的部分必须说出来**，
/// 不然用户会以为"撤销"等于"回到任务之前"。
/// </summary>
public sealed record UndoPlan
{
    /// <summary>journal 里这个任务一共记了多少条。</summary>
    public required int Records { get; init; }

    public required List<JsonObject> Ops { get; init; }

    public required List<string> Lines { get; init; }

    public required List<string> Skipped { get; init; }

    /// <summary>恢复批要交给哪个工具。Word 的 op 词表和 Excel 完全不同，走错工具就是一堆 invalid_args。</summary>
    public string Tool { get; init; } = "apply_ops";
}
