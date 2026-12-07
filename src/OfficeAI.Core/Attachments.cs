using System.Text;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Core;

/// <summary>一个已登记的附件。**只有登记信息，没有内容**——内容由 read_attachment 分页读。</summary>
public sealed record AttachmentInfo
{
    public required string Id { get; init; }
    public required string Name { get; init; }
    public int Chars { get; init; }

    /// <summary>给模型看的一行。文件名在前，模型更容易认出来。</summary>
    public string ToLine() => $"- {Name}（id={Id}，{Chars} 字符）";

    /// <summary>页面 chip 与宿主 attach_ok 回包共用这一份形状，两个宿主不许各写一份。</summary>
    public JsonObject ToJson() => new()
    {
        ["id"] = Id,
        ["name"] = Name,
        ["chars"] = Chars,
    };

}

/// <summary>
/// 附件：落盘 + 分页读。
///
/// 与原版（Bridge）的差别只在传输：Bridge 时代前端把 File 上传给桥，桥落盘再抽文本；
/// 进程内没有 HTTP，前端用 FileReader 把文本读出来，走 WebMessage 交给这里。
/// **落盘形状、分页语义、问模型的方式完全一致**——模型看到的还是
/// 「附件清单 → read_attachment 分页读」，不需要知道传输层换了。
///
/// 目录：users/attachments/&lt;id&gt;/{meta.json, extracted.txt}
/// </summary>
public sealed class Attachments
{
    /// <summary>单页上限。24000 字符约 8k token，够模型判断内容，又不会一次灌爆上下文。</summary>
    public const int MaxPageChars = 24000;

    /// <summary>
    /// WebMessage 一次能搬的文本上限。两个宿主共用这一个数：
    /// 再大就明显卡顿，而 read_attachment 本来就是分页读的，
    /// 真需要更多内容让用户截取那一段比传 10MB 更实用。
    /// </summary>
    public const int MaxWireChars = 500_000;

    private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

    private readonly string _root;

    public Attachments(string dataDir)
    {
        _root = Path.Combine(dataDir, "attachments");
    }

    /// <summary>登记一个附件。文本为空也照常登记——空文件本身是信息（"这文件是空的"）。</summary>
    public AttachmentInfo Save(string name, string text)
    {
        var safeName = SafeName(name);
        var id = NewId();

        var dir = Path.Combine(_root, id);
        Directory.CreateDirectory(dir);

        File.WriteAllText(Path.Combine(dir, "extracted.txt"), text ?? string.Empty, Utf8NoBom);
        File.WriteAllText(
            Path.Combine(dir, "meta.json"),
            new JsonObject
            {
                ["id"] = id,
                ["name"] = safeName,
                ["chars"] = (text ?? string.Empty).Length,
                ["saved_at"] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
            }.ToJsonString(CoreJson.Options),
            Utf8NoBom);

        return new AttachmentInfo { Id = id, Name = safeName, Chars = (text ?? string.Empty).Length };
    }

    /// <summary>最近的附件，新的在前。清单只给模型"有什么"，读不读由它决定。</summary>
    public IReadOnlyList<AttachmentInfo> List()
    {
        if (!Directory.Exists(_root)) return [];

        var list = new List<AttachmentInfo>();

        foreach (var dir in Directory.GetDirectories(_root))
        {
            try
            {
                var metaPath = Path.Combine(dir, "meta.json");
                if (!File.Exists(metaPath)) continue;

                var meta = JsonNode.Parse(File.ReadAllText(metaPath, Encoding.UTF8));
                var id = meta?["id"]?.GetValue<string>() ?? Path.GetFileName(dir);
                var name = meta?["name"]?.GetValue<string>() ?? id;
                var chars = meta?["chars"]?.GetValue<int>() ?? 0;

                list.Add(new AttachmentInfo { Id = id, Name = name, Chars = chars });
            }
            catch (Exception)
            {
                // 单个坏目录不该拖垮整个清单
            }
        }

        // id 以 MMddHHmmss 开头，倒序即「新的在前」——页面 chip 与模型清单都靠这个顺序
        list.Sort((a, b) => string.CompareOrdinal(b.Id, a.Id));
        return list;
    }

    /// <summary>
    /// 给模型的「附件」段。**两个宿主共用这一份**：以前 Excel 在 PaneControl 里手拼、
    /// Word 没有，界面上把 chip 摘掉而上下文还列着的事迟早会发生。
    /// </summary>
    public string? Context()
    {
        var files = List();
        if (files.Count == 0) return null;

        var text = new StringBuilder();
        text.AppendLine("## 附件（用户附加的文件）");
        text.AppendLine("内容不在这里，要用 read_attachment 分页读（参数 attachment 填 id 或文件名）：");

        foreach (var file in files) text.AppendLine(file.ToLine());

        text.Append("用户提到「这个文件」「附件」时指的是上面这些；不要从文件名猜内容，先读再答。");
        return text.ToString();
    }

    /// <summary>整份清单给页面（attach_list / 重开面板时恢复 chip）。</summary>
    public JsonArray ToJsonArray()
    {
        var array = new JsonArray();
        foreach (var file in List()) array.Add(file.ToJson());
        return array;
    }

    /// <summary>
    /// 分页读。<paramref name="idOrName"/> 先按 id 精确找，再按文件名找——
    /// 模型经常直接抄文件名，不抄 id。
    /// </summary>
    public (bool Ok, string? Error, JsonObject? Detail) Read(
        string idOrName, int offset, int maxChars)
    {
        var hit = Find(idOrName);
        if (hit is null)
        {
            var known = List();
            return (false,
                $"找不到附件「{idOrName}」。" + (known.Count == 0
                    ? "当前没有任何附件。"
                    : "现有附件：" + string.Join("；", known.Select(a => a.Name + "（id=" + a.Id + "）"))),
                null);
        }

        string text;
        try
        {
            text = File.ReadAllText(Path.Combine(_root, hit.Id, "extracted.txt"), Encoding.UTF8);
        }
        catch (Exception ex)
        {
            return (false, "附件读不出来：" + ex.Message, null);
        }

        offset = Math.Max(0, offset);
        // net472 没有 Math.Clamp
        var page = maxChars <= 0 ? MaxPageChars : Math.Max(1, Math.Min(maxChars, MaxPageChars));

        if (offset >= text.Length)
        {
            return (true, null, new JsonObject
            {
                ["attachment"] = hit.Name,
                ["id"] = hit.Id,
                ["total_chars"] = text.Length,
                ["offset"] = offset,
                ["text"] = string.Empty,
                ["note"] = "offset 已经超过文件长度了，没有更多内容",
            });
        }

        var length = Math.Min(page, text.Length - offset);
        var slice = text.Substring(offset, length);
        var next = offset + length;

        return (true, null, new JsonObject
        {
            ["attachment"] = hit.Name,
            ["id"] = hit.Id,
            ["total_chars"] = text.Length,
            ["offset"] = offset,
            ["returned_chars"] = length,
            ["next_offset"] = next < text.Length ? next : null,
            ["truncated"] = next < text.Length,
            ["text"] = slice,
        });
    }

    /// <summary>
    /// <c>read_attachment</c> 的**唯一实现**（ADR-051）。Excel 与 Word 两个宿主各调这一行：
    /// 以前分页口径只写在 ExcelTools 里，Word 想接就得复制一遍，两处必然漂。
    /// </summary>
    public ToolEnvelope ReadForTool(ReadAttachmentArgs args)
    {
        var (ok, error, detail) = Read(
            args.Attachment, args.Offset ?? 0, args.MaxChars ?? MaxPageChars);

        if (!ok)
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                error ?? "读不到这个附件",
                "用附件清单里的 id 或文件名重试；清单在系统提示的「附件」一节");
        }

        var offset = detail!["offset"]!.GetValue<int>();
        var returned = detail["returned_chars"]?.GetValue<int>() ?? 0;
        var total = detail["total_chars"]!.GetValue<int>();

        var plan = returned == 0
            ? $"{args.Attachment}：已到结尾（共 {total} 字符）"
            : $"{args.Attachment}：第 {offset}–{offset + returned} / {total} 字符"
              + (detail["truncated"]?.GetValue<bool>() == true
                    ? "（后面还有，用 next_offset 翻页）"
                    : "（已读完）");

        return ToolEnvelope.Success("read_attachment", [plan], detail);
    }

    /// <summary>
    /// 删单个附件（chip 上的 ×）。**必须真删落盘文件**：只把 chip 从界面摘掉、
    /// 模型还能从清单里读到它，等于明着骗用户。
    /// 返回 false = 没找到（可能已经被清空了），宿主照常回包让页面收掉 chip。
    /// </summary>
    public bool Remove(string id)
    {
        var hit = Find(id ?? string.Empty);
        if (hit is null) return false;

        try
        {
            var dir = Path.Combine(_root, hit.Id);
            if (Directory.Exists(dir)) Directory.Delete(dir, true);
            return true;
        }
        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>整份删掉（"清空附件"用）。错误吞掉：删不掉不是用户的问题。</summary>
    public void Clear()
    {
        if (!Directory.Exists(_root)) return;

        foreach (var dir in Directory.GetDirectories(_root))
        {
            try { Directory.Delete(dir, true); } catch (Exception) { }
        }
    }

    private AttachmentInfo? Find(string idOrName)
    {
        var wanted = (idOrName ?? string.Empty).Trim();
        if (wanted.Length == 0) return null;

        var all = List();

        foreach (var item in all)
        {
            if (string.Equals(item.Id, wanted, StringComparison.OrdinalIgnoreCase)) return item;
        }

        foreach (var item in all)
        {
            if (string.Equals(item.Name, wanted, StringComparison.OrdinalIgnoreCase)) return item;
        }

        return null;
    }

    private static string NewId() =>
        DateTime.Now.ToString("MMddHHmmss") + "-" + Guid.NewGuid().ToString("N").Substring(0, 4);

    /// <summary>文件名只留最后一段，去掉路径分隔符——它会被写进 meta.json 并回显给模型。</summary>
    private static string SafeName(string name)
    {
        var bare = (name ?? string.Empty).Replace('\\', '/');
        var slash = bare.LastIndexOf('/');
        if (slash >= 0) bare = bare.Substring(slash + 1);

        bare = bare.Trim();
        return bare.Length == 0 ? "未命名" : bare;
    }
}
