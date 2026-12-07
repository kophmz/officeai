using System.Text.Json.Nodes;

namespace OfficeAI.Core.Model;

/// <summary>
/// 合并指令里的一条目标。**只是数据形状**：段落号、原文摘录、要求各是什么。
/// 提示词模板只认这个形状，不认 Word COM、也不认面板的 JSON。
/// </summary>
public sealed class EditQueueTarget
{
    public EditQueueTarget(int paragraph, string quote, string instruction)
    {
        Paragraph = paragraph;
        Quote = quote ?? string.Empty;
        Instruction = instruction ?? string.Empty;
    }

    public int Paragraph { get; }
    public string Quote { get; }
    public string Instruction { get; }
}

/// <summary>
/// 一次"合并发送"的产物：给模型的**一条**指令 + 给面板的结构化事实。
/// 面板的中文文案不在这里生成，模型看到的提示词只在 <see cref="Prompts.EditQueueInstruction"/> 拼。
/// </summary>
public sealed class EditQueueBatch
{
    public EditQueueBatch(string prompt, int count, JsonArray items)
    {
        Prompt = prompt;
        Count = count;
        Items = items;
    }

    public string Prompt { get; }
    public int Count { get; }
    public JsonArray Items { get; }
}

/// <summary>
/// 编辑队列里的一条（ADR-052）。qid 只是面板与宿主之间的把手；
/// <c>Bookmark</c> 才是锚点，写在 Word 文档里，会跟着编辑移动。
/// <c>CapturedText</c> 是圈选那一刻的快照——锚点失效后界面仍能说清"原本要改什么"。
/// </summary>
public sealed class EditQueueItem
{
    public EditQueueItem(int qid, string bookmark, string instruction, string capturedText, int paragraph, string liveText)
    {
        Qid = qid;
        Bookmark = bookmark;
        Instruction = instruction;
        CapturedText = capturedText ?? string.Empty;
        Paragraph = paragraph;
        Text = string.IsNullOrEmpty(liveText) ? CapturedText : liveText;
        Alive = true;
    }

    public int Qid { get; }
    public string Bookmark { get; }
    public string Instruction { get; private set; }
    public string CapturedText { get; }

    /// <summary>宿主每次 list 时用书签读回的实时值（ADR-052 的失效判定就看它）。</summary>
    public string Text { get; set; }
    public int Paragraph { get; set; }
    public bool Alive { get; set; }

    /// <summary>锚点没了、或锚点覆盖的文字被删光，就不能发送，但可以删掉。</summary>
    public bool Sendable => Alive && !string.IsNullOrWhiteSpace(Instruction)
        && !string.IsNullOrWhiteSpace(Text);

    /// <summary>原文摘录：活着用实时值，失效了用圈选时的快照（界面仍要显示原话）。</summary>
    public string Quote(int maxChars)
    {
        var text = Alive ? Text : CapturedText;
        text = (text ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
        if (text.Length <= maxChars) return text;
        return text.Substring(0, maxChars) + "…";
    }

    public string? SetInstruction(string value)
    {
        var text = (value ?? string.Empty).Trim();
        if (text.Length == 0) return "先写一句要改什么";
        if (text.Length > EditQueue.MaxInstructionChars)
            return "一条指令最多 " + EditQueue.MaxInstructionChars + " 字（现在 " + text.Length + " 字）";
        Instruction = text;
        return null;
    }

    public JsonObject ToJson() => new()
    {
        ["qid"] = Qid,
        ["bookmark"] = Bookmark,
        ["instruction"] = Instruction,
        ["captured_text"] = Quote(EditQueue.MaxQuoteChars),
        ["text"] = Quote(EditQueue.MaxQuoteChars),
        ["paragraph"] = Paragraph,
        ["alive"] = Alive,
        ["sendable"] = Sendable,
    };
}

/// <summary>
/// Word 编辑队列（ADR-052 / 方案 §11.1）：把多处选区 + 每处一句要求攒成一批，
/// 最后合成**一次**请求。这里只管条目、上限、排序和合并指令，**不碰 COM**——
/// 书签由 WordAddIn 管，Core 才能被 net10 的测试直接引用。
///
/// 锚点对应关系：ProseMirror 的 DecorationSet 在这里由 Word Bookmark 承担；
/// 它按 block 号倒序拼指令，这里按起始段落号倒序——理由相同：从后往前改不会让前面的号漂移。
/// </summary>
public sealed class EditQueue
{
    public const int MaxItems = 10;
    public const int MaxInstructionChars = 500;
    public const int MaxQuoteChars = 160;
    public const string BookmarkPrefix = "__aiq_";

    private readonly List<EditQueueItem> _items = new();
    private int _nextQid = 1;

    public IReadOnlyList<EditQueueItem> Items => _items;
    public int Count => _items.Count;
    public int SendableCount => Sendable().Count;

    /// <summary>返回 null = 成功；否则是给用户的中文理由（不静默丢弃）。</summary>
    public string? Add(string bookmark, string instruction, string capturedText, int paragraph, string liveText)
    {
        var problem = EditQueueItemProbe(instruction, capturedText);
        if (problem != null) return problem;
        if (_items.Count >= MaxItems)
            return "最多攒 " + MaxItems + " 条，先发一批或者删一条";
        if (string.IsNullOrWhiteSpace(bookmark)) return "锚点没建起来，这一条没加入队列";

        _items.Add(new EditQueueItem(
            _nextQid++, bookmark!, instruction!.Trim(), capturedText!, paragraph, liveText!));
        return null;
    }

    private static string? EditQueueItemProbe(string instruction, string capturedText)
    {
        var text = (instruction ?? string.Empty).Trim();
        if (text.Length == 0) return "先写一句要改什么";
        if (text.Length > MaxInstructionChars)
            return "一条指令最多 " + MaxInstructionChars + " 字（现在 " + text.Length + " 字）";
        if (string.IsNullOrWhiteSpace(capturedText)) return "还没选中文字，先圈一段再加进队列";
        return null;
    }

    public string? Update(int qid, string instruction)
    {
        var hit = Find(qid);
        return hit is null ? "这一条已经不在队列里了" : hit.SetInstruction(instruction);
    }

    public EditQueueItem? Find(int qid)
    {
        foreach (var item in _items)
            if (item.Qid == qid) return item;
        return null;
    }

    public bool Remove(int qid)
    {
        var hit = Find(qid);
        return hit is not null && _items.Remove(hit);
    }

    public void Clear() => _items.Clear();

    /// <summary>能发的那些，按起始段落号**从大到小**；同段按加入先后稳定排。</summary>
    public List<EditQueueItem> Sendable()
    {
        var list = new List<EditQueueItem>();
        foreach (var item in _items)
            if (item.Sendable) list.Add(item);

        list.Sort((a, b) =>
        {
            var byParagraph = b.Paragraph.CompareTo(a.Paragraph);
            return byParagraph != 0 ? byParagraph : a.Qid.CompareTo(b.Qid);
        });
        return list;
    }

    /// <summary>合成一条请求。失效项不进指令，但留在队列里由用户删。</summary>
    public EditQueueBatch Compose()
    {
        var sendable = Sendable();
        var targets = new List<EditQueueTarget>(sendable.Count);
        var items = new JsonArray();

        foreach (var item in sendable)
        {
            targets.Add(new EditQueueTarget(
                item.Paragraph, item.Quote(MaxQuoteChars), item.Instruction));
            items.Add(item.ToJson());
        }

        return new EditQueueBatch(Prompts.EditQueueInstruction(targets), sendable.Count, items);
    }

    public JsonObject ToJson()
    {
        var items = new JsonArray();
        foreach (var item in _items) items.Add(item.ToJson());

        return new JsonObject
        {
            ["items"] = items,
            ["count"] = _items.Count,
            ["max"] = MaxItems,
            ["sendable"] = SendableCount,
        };
    }
}
