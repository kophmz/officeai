using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 失败信封的"下一轮就改对"信息（r2 P0-4 / ADR-036）。
///
/// 之前 <c>need_fix</c> 的 <c>detail.failures[]</c> 只有 op / code / message：
/// 模型写错一个 op 名、段号越界或字段名拼错，只能再猜一轮，直接吃步数。
/// 现在补 <c>usage</c> / <c>valid_range</c> / <c>available</c> / <c>did_you_mean</c>，
/// 且**全部从真源生成**：op 名与指南归属来自 <see cref="OpCatalog"/>，
/// 字段名/类型/说明来自契约 record（<see cref="ContractFields"/>），
/// 可用范围由宿主把 COM 读到的真实值传进来。两侧宿主共用这一份实现，不许各写一遍。
/// </summary>
public static class FailureHints
{
    /// <summary>把模型提交的这条 op 原样回显（null 字段按全项目约定省略）。</summary>
    public static JsonNode? Submitted<T>(T op) => JsonSerializer.SerializeToNode(op, JsonConfig.Options);

    public static JsonArray Strings(IEnumerable<string> values)
    {
        var array = new JsonArray();
        foreach (var value in values) array.Add(value);
        return array;
    }

    /// <summary>
    /// 一次写批的失败上下文。available.ops（Excel 53 / Word 29 个名字）只算一次，
    /// 每条 failure 深拷贝，避免一批 200 条失败把清单复制 200 遍。
    /// </summary>
    public static FailureHintContext Context(
        string host, JsonObject? range = null, JsonObject? available = null) =>
        new(host, range, available);

    /// <summary>
    /// Word 的合法索引范围，数字必须来自 COM（段落数 / 表数 / 节数 / 批注数）。
    /// 节数是 ADR-040 加的；批注数是 ADR-041 加的：COMMENT 没有稳定 Id，
    /// 只有会重排的 Index，报错时模型得知道文档到底有几条批注。
    /// </summary>
    public static JsonObject WordRange(int paragraphs, int tables, int sections = 0, int comments = 0)
    {
        var range = new JsonObject
        {
            ["paragraph"] = "1.." + paragraphs,
            ["paragraphs"] = "1.." + paragraphs,
            ["from_to"] = "1.." + paragraphs + "（to >= from）",
            ["at"] = "1.." + (paragraphs + 1) + "（insert_paragraph 可插到末尾）",
            ["table"] = "1.." + tables,
        };

        if (sections > 0) range["section"] = "1.." + sections;
        if (comments > 0) range["comment_index"] = "1.." + comments + "（list_comments 的 index；增删会重排）";
        return range;
    }

    /// <summary>Excel 的寻址口径；真实表名由宿主放进 available.sheets。</summary>
    public static JsonObject ExcelRange() => new()
    {
        ["address"] = "A1 记法；跨表写用 表名!A1:B2",
        ["sheet"] = "必须是 available.sheets 里的名字",
    };

    /// <summary>
    /// 给"开流前就被拦下"的失败信封（Preflight / 未知工具）挂 hints。
    /// 原有 detail（blocked_ops 之类）必须保留，不能覆盖掉。
    /// </summary>
    public static ToolEnvelope Attach(
        ToolEnvelope envelope, string host, string? op,
        JsonNode? submitted = null, JsonObject? range = null, JsonObject? available = null)
    {
        JsonObject detail;
        if (envelope.Detail is JsonObject existing)
        {
            detail = existing;
        }
        else
        {
            detail = new JsonObject();
            if (envelope.Detail is not null) detail["raw"] = envelope.Detail.DeepClone();
        }

        detail["hints"] = Hints(host, op, submitted, range, available);
        return envelope with { Detail = detail };
    }

    /// <summary>单独取四组提示（Preflight 的 detail.hints 用）。</summary>
    public static JsonObject Hints(
        string host, string? op, JsonNode? submitted = null,
        JsonObject? range = null, JsonObject? available = null)
    {
        var hints = new JsonObject();
        Fill(hints, host, op, submitted, range, available);
        return hints;
    }

    /// <summary>
    /// 最接近的候选名。用编辑距离，阈值随名字长度放宽（短名最多差 2 个字符）。
    /// 精确命中不再建议——这时模型该改的是别的字段，不是名字。
    /// </summary>
    public static string[] Closest(string input, IEnumerable<string> candidates, int take = 3)
    {
        if (string.IsNullOrWhiteSpace(input)) return [];

        var needle = input.ToLowerInvariant();
        var scored = new List<(string Name, int Distance)>();

        foreach (var candidate in candidates)
        {
            if (string.Equals(candidate, input, StringComparison.OrdinalIgnoreCase)) continue;

            var distance = Distance(needle, candidate.ToLowerInvariant());
            var limit = Math.Max(2, Math.Min(needle.Length, candidate.Length) / 3);
            if (distance <= limit) scored.Add((candidate, distance));
        }

        return scored
            .OrderBy(s => s.Distance)
            .ThenBy(s => s.Name, StringComparer.Ordinal)
            .Take(take)
            .Select(s => s.Name)
            .ToArray();
    }

    /// <summary>Levenshtein：op 名最长几十个字符，朴素 DP 足够。</summary>
    private static int Distance(string a, string b)
    {
        if (a.Length == 0) return b.Length;
        if (b.Length == 0) return a.Length;

        var previous = new int[b.Length + 1];
        var current = new int[b.Length + 1];

        for (var j = 0; j <= b.Length; j++) previous[j] = j;

        for (var i = 1; i <= a.Length; i++)
        {
            current[0] = i;
            for (var j = 1; j <= b.Length; j++)
            {
                var cost = a[i - 1] == b[j - 1] ? 0 : 1;
                current[j] = Math.Min(Math.Min(current[j - 1] + 1, previous[j] + 1), previous[j - 1] + cost);
            }

            (previous, current) = (current, previous);
        }

        return previous[b.Length];
    }

    /// <summary>failures[] 的一条与 detail.hints 共用同一套填充逻辑，不许两处各写一份字段清单。</summary>
    internal static void Fill(
        JsonObject target, string host, string? op, JsonNode? submitted,
        JsonObject? range, JsonObject? available)
    {
        target["usage"] = Usage(host, op, submitted);
        if (range is not null) target["valid_range"] = range.DeepClone();
        target["available"] = Available(host, available);
        target["did_you_mean"] = Strings(Closest(op ?? string.Empty, OpCatalog.Names(host)));
    }

    /// <summary>
    /// 这条 op 该长什么样。字段表是**它所属那份指南**的字段组（<c>nameof</c> 强绑定），
    /// 不是全 record 的字段全集——否则模型会以为 30 个字段都要填。
    /// </summary>
    private static JsonObject Usage(string host, string? op, JsonNode? submitted)
    {
        var spec = OpCatalog.OpsFor(host)
            .FirstOrDefault(o => string.Equals(o.Name, op, StringComparison.Ordinal));
        var guide = spec is null ? null : OpCatalog.FindGuide(spec.Guide, host);

        var usage = new JsonObject();
        Put(usage, "op", op);
        Put(usage, "guide", spec?.Guide);
        Put(usage, "note", spec?.Note);

        var fields = new JsonArray();
        if (guide is not null)
        {
            foreach (var doc in ContractFields.Docs(guide))
            {
                fields.Add(new JsonObject
                {
                    ["name"] = doc.Name,
                    ["type"] = doc.Type,
                    ["description"] = doc.Description,
                });
            }

            usage["guide_call"] = "load_guide([\"" + guide.Name + "\"])";
        }
        else
        {
            usage["hint"] = "op 名不在词表里；照 available.ops 与 did_you_mean 改成真实名字";
        }

        usage["fields"] = fields;
        if (submitted is not null) usage["submitted"] = submitted.DeepClone();
        return usage;
    }

    private static JsonObject Available(string host, JsonObject? dynamic)
    {
        var node = new JsonObject
        {
            ["ops"] = Strings(OpCatalog.Names(host)),
            ["guides"] = Strings(OpCatalog.GuidesFor(host).Select(g => g.Name)),
        };

        // 动态清单（Excel 表名 / Word 表序号等）由宿主传，名字不许在别处手写
        if (dynamic is not null)
        {
            foreach (var pair in dynamic) node[pair.Key] = pair.Value?.DeepClone();
        }

        return node;
    }

    private static void Put(JsonObject node, string key, string? value)
    {
        if (value is not null) node[key] = value;
    }
}

/// <summary>一次写批的 hints 缓存 + 逐条 failure 组装。</summary>
public sealed class FailureHintContext
{
    private readonly string _host;
    private readonly JsonObject? _range;
    private readonly JsonObject? _available;

    internal FailureHintContext(string host, JsonObject? range, JsonObject? available)
    {
        _host = host;
        _range = range;
        _available = available;
    }

    public JsonObject Failure(
        string? op, int index, string code, string message,
        string? fix = null, JsonNode? submitted = null)
    {
        var node = new JsonObject
        {
            ["index"] = index + 1,
            ["code"] = code,
            ["message"] = message,
        };

        if (op is not null) node["op"] = op;
        if (!string.IsNullOrWhiteSpace(fix)) node["fix"] = fix;

        FailureHints.Fill(node, _host, op, submitted, _range, _available);
        return node;
    }
}
