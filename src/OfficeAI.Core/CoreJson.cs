using System.Text.Json;
using OfficeAI.Contracts;

namespace OfficeAI.Core;

/// <summary>
/// 兼容层：契约层 <c>OfficeAI.Contracts</c> 已支持 net472，这里不再自己实现 snake_case，
/// 全部委托给 <see cref="JsonConfig"/> —— **全项目唯一的 JSON 序列化配置**。
/// 之所以留这层薄封装，是为了让 Core 的代码不必到处写 Contracts 命名空间。
/// </summary>
public static class CoreJson
{
    public static JsonSerializerOptions Options => JsonConfig.Options;

    public static string Serialize<T>(T value) => JsonConfig.Serialize(value);

    public static T? Deserialize<T>(string json) => JsonConfig.Deserialize<T>(json);
}
