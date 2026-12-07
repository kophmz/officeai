using System.ComponentModel;
using System.Reflection;
using OfficeAI.Contracts;

namespace OfficeAI.Contracts.Tools;

/// <summary>一份契约字段的说明。字段名走 <see cref="JsonConfig"/> 的命名策略，与 function schema 同源。</summary>
public sealed record FieldDoc(string Name, string Type, string Description);

/// <summary>
/// 契约 record 的字段速查表。**类型名映射、字段名转换、说明读取只在这里写一次**：
/// 按需指南的 <c>{{FIELDS}}</c> 表与失败信封的 <c>usage.fields</c> 都调它，
/// 不各写一份反射（ADR-036）。
/// </summary>
public static class ContractFields
{
    public static IReadOnlyList<FieldDoc> Docs(GuideSpec spec)
    {
        var docs = new List<FieldDoc>();

        foreach (var field in spec.Fields)
        {
            var prop = spec.OpRecord.GetProperty(field, BindingFlags.Public | BindingFlags.Instance)
                ?? throw new InvalidOperationException(
                    $"指南 {spec.Name} 引了 {spec.OpRecord.Name}.{field}，但契约里没有这个属性");

            var description = prop.GetCustomAttribute<DescriptionAttribute>()?.Description ?? string.Empty;
            docs.Add(new FieldDoc(JsonName(prop), TypeName(prop.PropertyType), description));
        }

        return docs;
    }

    /// <summary>契约字段名 → wire 里的 snake_case 名。与 ToolRegistry 反射 schema 用的是同一份配置。</summary>
    public static string JsonName(PropertyInfo prop) =>
        JsonConfig.Options.PropertyNamingPolicy!.ConvertName(prop.Name);

    /// <summary>给模型看的类型名（不暴露 CLR 类型全名）。</summary>
    public static string TypeName(Type type)
    {
        type = Nullable.GetUnderlyingType(type) ?? type;
        if (type == typeof(string)) return "string";
        if (type == typeof(bool)) return "boolean";
        if (type == typeof(int) || type == typeof(long) || type == typeof(short)) return "integer";
        if (type == typeof(double) || type == typeof(float) || type == typeof(decimal)) return "number";
        if (type == typeof(System.Text.Json.Nodes.JsonNode)
            || type == typeof(System.Text.Json.Nodes.JsonObject)
            || type == typeof(System.Text.Json.Nodes.JsonArray)
            || type == typeof(System.Text.Json.JsonElement)) return "object";
        if (type.IsArray || (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(List<>))) return "array";
        return "object";
    }
}
