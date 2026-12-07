using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace OfficeAI.Contracts;

/// <summary>
/// 全项目唯一的 JSON 序列化配置。桥、测试、批量进程都必须用它，
/// 否则字段名会一边 snake_case 一边 camelCase，契约就散了。
/// </summary>
public static class JsonConfig
{
    public static readonly JsonSerializerOptions Options = new()
    {
        // 线上格式是 snake_case（task_id / api_set / elapsed_ms），C# 侧保持 PascalCase
        PropertyNamingPolicy = JsonNamingPolicy.SnakeCaseLower,
        PropertyNameCaseInsensitive = true,
        // 契约里 null 一律省略，避免"字段在但为空"和"字段不存在"两种表达混用
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
        // 中文不转义成 \uXXXX，日志和 curl 输出才看得懂
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        WriteIndented = false,
        // 枚举走字符串 + snake_case：状态码/提交模式这类值不许在线上变成 0 / 1
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.SnakeCaseLower) },
    };

    public static string Serialize<T>(T value) => JsonSerializer.Serialize(value, Options);

    public static T? Deserialize<T>(string json) => JsonSerializer.Deserialize<T>(json, Options);
}
