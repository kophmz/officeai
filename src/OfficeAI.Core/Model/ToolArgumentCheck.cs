using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Core.Model;

/// <summary>
/// 调用工具之前的参数体检。存在的理由：模型给出的参数坏掉时，**最常见的三种**
/// 都不是"工具执行失败"，而是"根本没送进来"——
///   1. 参数 JSON 被 max_tokens 截断（半截 JSON，解析必然失败）；
///   2. 必填字段漏了（模型把参数写进了正文，tool call 里是空对象）；
///   3. 数字被加了引号（<c>"5"</c> 而不是 <c>5</c>）。
/// 这三种如果直接丢给工具，工具只会报一句"参数反序列化失败"，模型看不出该改什么，
/// 于是原样再发一遍——白烧一轮，还可能进死循环。
///
/// 处置分两档（先救、救不了才教）：
///   - **能无损转的自动转**（数字/布尔字符串），不让模型为一对引号多跑一轮；
///   - **转不了的输出可执行的纠正**：说清缺哪个字段、哪一行坏了，让下一轮能自愈。
/// 这是"误导模型"的高危区：提示里绝不能出现"已执行""已修改"，否则模型会当成成功。
/// </summary>
public static class ToolArgumentCheck
{
    /// <summary>体检结果。<see cref="Problem"/> 非空时 <see cref="Call"/> 不可执行。</summary>
    public sealed record Verdict(ToolCall Call, Problem? Problem);

    public sealed record Problem(string Message, string Suggestion, JsonObject Detail);

    /// <summary>
    /// 检查并按需纠正。工具不在 schema 里时返回原样——那是 registry 的职责，
    /// 不在这里判两次（两处判据必然漂）。
    /// </summary>
    public static Verdict Inspect(JsonArray? tools, ToolCall call)
    {
        var parameters = FindParameters(tools, call.Name);
        if (parameters is null) return new Verdict(call, null);

        var raw = (call.ArgumentsJson ?? string.Empty).Trim();
        JsonObject args;
        if (raw.Length == 0)
        {
            args = new JsonObject();
        }
        else
        {
            try
            {
                if (JsonNode.Parse(raw) is not JsonObject parsed)
                {
                    return Bad(call, $"{call.Name} 的参数必须是一个 JSON 对象，实际不是，工具未执行",
                        "把参数写成 {\"字段\":值} 的对象形式重发",
                        new JsonObject { ["tool"] = call.Name, ["args_head"] = Head(raw, 120) });
                }
                args = parsed;
            }
            catch (JsonException)
            {
                // 半截 JSON 几乎总是 max_tokens 截断：这时"补全"没用，得让它拆小。
                return Bad(call, $"{call.Name} 的参数不是合法 JSON（通常是被截断了），工具未执行",
                    "把参数完整放进 tool call 再发一次；如果内容本身太长，拆成多次调用，每次改一部分",
                    new JsonObject { ["tool"] = call.Name, ["args_head"] = Head(raw, 120) });
            }
        }

        var missing = MissingRequired(parameters, args);
        if (missing.Count > 0)
        {
            var listed = new JsonArray();
            foreach (var name in missing) listed.Add(name);
            return Bad(call, $"{call.Name} 缺必填字段：{string.Join("、", missing)}，工具未执行",
                "把这些字段补进 tool call 的 parameters 里重新发一次（不要写在正文里）",
                new JsonObject
                {
                    ["tool"] = call.Name,
                    ["missing"] = listed,
                });
        }

        var coerced = CoerceScalars(parameters, args);
        return new Verdict(coerced is null ? call : call with { ArgumentsJson = coerced.ToJsonString() }, null);
    }

    /// <summary>找到某个工具在 function schema 里的 <c>parameters</c> 节点。</summary>
    public static JsonObject? FindParameters(JsonArray? tools, string name)
    {
        if (tools is null) return null;
        foreach (var node in tools)
        {
            if (node?["function"] is not JsonObject function) continue;
            if (function["name"]?.GetValue<string>() != name) continue;
            return function["parameters"] as JsonObject;
        }
        return null;
    }

    private static List<string> MissingRequired(JsonObject parameters, JsonObject args)
    {
        var missing = new List<string>();
        if (parameters["required"] is not JsonArray required) return missing;

        foreach (var node in required)
        {
            string? name;
            try { name = node?.GetValue<string>(); }
            catch { continue; }
            // 显式 null 等同于没给：工具反序列化出来也是 null，早报比晚报好。
            if (name is null) continue;
            if (!args.TryGetPropertyValue(name, out var value) || value is null) missing.Add(name);
        }
        return missing;
    }

    /// <summary>
    /// 把 <c>"5"</c> / <c>"true"</c> 改成裸值。只动数字和布尔，不动字符串字段
    /// （把 <c>"007"</c> 当数字转会把前导零吃掉，那是数据损坏不是纠正）。
    /// 返回 null 表示无需改动。
    /// </summary>
    private static JsonObject? CoerceScalars(JsonObject parameters, JsonObject args)
    {
        if (parameters["properties"] is not JsonObject properties) return null;

        JsonObject? copy = null;
        foreach (var pair in properties)
        {
            var declared = TypeOf(pair.Value);
            if (declared is not ("number" or "integer" or "boolean")) continue;
            if (!args.TryGetPropertyValue(pair.Key, out var value)) continue;
            if (value is not JsonValue scalar || !scalar.TryGetValue<string>(out var text)) continue;

            JsonNode? replacement = null;
            if (declared == "boolean")
            {
                if (bool.TryParse(text, out var flag)) replacement = JsonValue.Create(flag);
            }
            else if (declared == "integer")
            {
                if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var whole))
                    replacement = JsonValue.Create(whole);
            }
            else if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            {
                replacement = JsonValue.Create(number);
            }

            if (replacement is null) continue;

            copy ??= (JsonObject)args.DeepClone();
            copy[pair.Key] = replacement;
        }

        return copy;
    }

    private static string? TypeOf(JsonNode? schema) => schema?["type"]?.GetValue<string>();

    private static Verdict Bad(ToolCall call, string message, string suggestion, JsonObject detail) =>
        new(call, new Problem(message, suggestion, detail));

    private static string Head(string text, int max) =>
        text.Length <= max ? text : text.Substring(0, max) + "…";
}
