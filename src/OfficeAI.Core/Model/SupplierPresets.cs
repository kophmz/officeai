namespace OfficeAI.Core.Model;

/// <summary>
/// 一个供应商的预设：名字、base 地址、默认模型候选。
///
/// **只内置国内直连可用的厂商**（这是从 CADAI 那边验证过的取舍）：
/// OpenAI / Anthropic / Gemini 的官方端点在国内连不上，需要的人选「自定义」自己填。
///
/// 地址填的是**它真正吃的那套 base**：
///   千问必须带 `/compatible-mode`、智谱必须带 `/paas/v4` —— 少一段就是 404，
///   而 404 在窗格里只会显示"连不上"，用户会以为是 key 错了。
///
/// 模型清单只是"给个默认值 + 下拉候选"，**真名以厂商 /models 返回的为准**。
/// </summary>
public sealed record SupplierPreset(
    string Id,
    string Name,
    string BaseUrl,
    string[] Models,
    string Note = "")
{
    /// <summary>自定义：地址、模型全靠手填，没有候选。</summary>
    public bool IsCustom => Id == CustomId;

    public const string CustomId = "custom";
}

public static class SupplierPresets
{
    // 用传统数组初始化而不是 C# 12 集合表达式：net472 下少一个编译器/运行时耦合点。
    public static readonly SupplierPreset[] All = new SupplierPreset[]
    {
        new SupplierPreset("deepseek", "DeepSeek", "https://api.deepseek.com/v1",
            new[] { "deepseek-flash", "deepseek-v4-pro" }),

        new SupplierPreset("dashscope", "通义千问", "https://dashscope.aliyuncs.com/compatible-mode/v1",
            new[] { "qwen-max", "qwen-plus", "qwen-turbo", "qwen-long" },
            "base 必须带 /compatible-mode/v1"),

        new SupplierPreset("zhipu", "智谱AI", "https://open.bigmodel.cn/api/paas/v4",
            new[] { "glm-4-plus", "glm-4-air", "glm-4-flash" },
            "base 必须带 /paas/v4"),

        new SupplierPreset("hunyuan", "腾讯混元", "https://api.hunyuan.cloud.tencent.com/v1",
            new[] { "hunyuan-turbo", "hunyuan-pro", "hunyuan-standard" }),

        new SupplierPreset("minimax", "MiniMax", "https://api.minimax.chat/v1",
            new[] { "MiniMax-Text-01", "abab6.5s-chat" }),

        new SupplierPreset("kimi", "Kimi", "https://api.moonshot.cn/v1",
            new[] { "kimi-latest", "moonshot-v1-128k", "moonshot-v1-32k", "moonshot-v1-8k" }),

        new SupplierPreset(SupplierPreset.CustomId, "自定义", "",
            new string[0],
            "手填端点（OpenAI 兼容）与模型名"),
    };

    public static SupplierPreset? Find(string? id)
    {
        if (string.IsNullOrWhiteSpace(id)) return null;
        var key = id!.Trim();
        return All.FirstOrDefault(p => string.Equals(p.Id, key, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>按端点反推是哪一家。用于旧配置迁移：只有 base_url 没有 supplier 时靠它认领。</summary>
    public static string GuessId(string? baseUrl)
    {
        if (string.IsNullOrWhiteSpace(baseUrl)) return SupplierPreset.CustomId;
        var u = baseUrl!.ToLowerInvariant();

        if (u.Contains("deepseek")) return "deepseek";
        if (u.Contains("dashscope") || u.Contains("aliyuncs")) return "dashscope";
        if (u.Contains("bigmodel")) return "zhipu";
        if (u.Contains("minimax")) return "minimax";
        if (u.Contains("hunyuan") || u.Contains("tencentmaas")) return "hunyuan";
        if (u.Contains("moonshot")) return "kimi";
        return SupplierPreset.CustomId;
    }

    /// <summary>id → 显示名。找不到就原样返回（自定义配的名字不该被吞掉）。</summary>
    public static string NameOf(string? id) => Find(id)?.Name ?? (id ?? string.Empty);
}
