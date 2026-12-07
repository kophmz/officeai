using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>构造 <see cref="IToolArgs.ToWire"/> 的小工具：null 一律不写进 JSON。</summary>
public static class Wire
{
    public static JsonObject Obj() => [];

    public static JsonObject Put(this JsonObject obj, string key, string? value)
    {
        if (value is not null) obj[key] = value;
        return obj;
    }

    public static JsonObject Put(this JsonObject obj, string key, int? value)
    {
        if (value is not null) obj[key] = value;
        return obj;
    }

    public static JsonObject Put(this JsonObject obj, string key, IReadOnlyList<int>? values)
    {
        if (values is null) return obj;

        var arr = new JsonArray();
        foreach (var v in values) arr.Add(v);
        obj[key] = arr;
        return obj;
    }

    public static JsonObject Put(this JsonObject obj, string key, JsonNode? value)
    {
        if (value is not null) obj[key] = value;
        return obj;
    }
}

/// <summary>
/// 把一个 record 声明成一个工具。名字与描述是**唯一来源**：
/// 模型看到的 function schema 和桥侧入参校验都从它生成，不许另写一份。
/// </summary>
[AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct)]
public sealed class ToolAttribute(string name, string description) : Attribute
{
    public string Name { get; } = name;

    /// <summary>给模型看的能力说明。写"能做什么/边界在哪"，不要写实现。</summary>
    public string Description { get; } = description;

    /// <summary>
    /// 是否改动工作簿。写操作要过 journal + commit_mode（T5）。
    /// 读操作一律 false —— 这个标记决定 T5 的拦截点，标错等于绕过 journal。
    /// </summary>
    public bool Mutating { get; init; }

    /// <summary>
    /// 这个工具属于哪个宿主：`excel`（默认）或 `word`。
    /// **必须分开**：Word 的块索引寻址和 Excel 的 A1 地址是两套世界，
    /// 把 Excel 的 apply_ops 摆在 Word 里，模型会拿 A1 去改文档。
    /// </summary>
    public string Host { get; init; } = ToolHosts.Excel;
}

/// <summary>宿主名。线上传的是这两个小写词。</summary>
public static class ToolHosts
{
    public const string Excel = "excel";

    public const string Word = "word";

    /// <summary>两个宿主都有：`undo`（撤销不该分宿主）、`read_attachment`（附件落在 Core，ADR-051）。</summary>
    public const string Any = "any";
}

/// <summary>
/// 工具入参的语义校验。反射只能验类型，验不了"MaxRows 不许超过 5000"这种。
/// 返回 null = 通过；返回文案 = 不合法（会变成 invalid_args 的 message）。
/// </summary>
public interface IToolArgs
{
    /// <summary>类型之外的范围/取值校验。null = 通过。</summary>
    string? Validate();

    /// <summary>
    /// 发给窗格的实际参数：默认值已填好、未知字段已剔除。
    ///
    /// 为什么不让桥原样转发请求 JSON：默认值（比如 max_rows=500）会同时活在 C# 和 JS 两边，
    /// 谁改了一边就是静默漂移。这里显式落成"窗格该收到的东西"，默认值只在 C# 定义一次。
    /// </summary>
    JsonObject ToWire();
}
