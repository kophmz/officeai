namespace OfficeAI.Core.Model;

/// <summary>
/// 模型端点的配置。**全部来自环境变量，不写进代码也不写进仓库**——
/// 密钥进了源码就等于进了备份、进了截图、进了发给别人的日志。
/// </summary>
public sealed record ModelConfig
{
    /// <summary>
    /// 当前用的是哪一家（<see cref="SupplierPresets"/> 的 id）。只用于界面回显"选中的是哪家"，
    /// 运行时逻辑一律只看 BaseUrl / Model / ApiKey —— 供应商只是**填这三样的快捷方式**。
    /// 旧配置里没有这一行，就按 base_url 反推一个。
    /// </summary>
    public string SupplierId { get; init; } = SupplierPreset.CustomId;

    public required string BaseUrl { get; init; }
    public required string Model { get; init; }
    public required string ApiKey { get; init; }

    /// <summary>温度固定 0：这是工具调用，不是创作。要的是可复现，不是多样性。</summary>
    public double Temperature { get; init; } = 0;

    /// <summary>
    /// 只允许本地端点。默认 **false**（因为用户明确选了 DeepSeek 云端）；
    /// 设 OFFICEAI_OFFLINE=1 就回到"数据不出机器"。
    /// </summary>
    public bool OfflineMode { get; init; }

    public int MaxTokens { get; init; } = 4096;

    /// <summary>
    /// 厂商私有请求参数的 JSON 对象字符串（如 {"thinking":{"type":"enabled"}}）。
    /// 这就是 extra_body：标准协议没地方放这些开关，各家名字还不一样。
    /// </summary>
    public string? ExtraBody { get; init; }

    public bool HasKey => !string.IsNullOrWhiteSpace(ApiKey);

    public bool IsLocalEndpoint =>
        Uri.TryCreate(BaseUrl, UriKind.Absolute, out var uri) && uri.IsLoopback;

    /// <summary>
    /// 配置文件（<c>KEY=VALUE</c> 每行一条）。落点由 <see cref="AppPaths.EnvFile"/> 决定：
    /// **绿色包里是 `data\model.env`**（跟着文件夹走，换机器不丢），开发时仍是
    /// <c>%USERPROFILE%\.officeai\model.env</c>（不跟代码被拷走、不会被项目截图带上、不会误提交）。
    /// **优先级：进程环境变量 &gt; 这个文件**——临时切换端点时直接设环境变量即可，不用改文件。
    /// </summary>
    public static string PreferredEnvFile => AppPaths.EnvFile;

    private static Dictionary<string, string>? _fileCache;

    private static Dictionary<string, string> ReadEnvFile()
    {
        if (_fileCache is not null) return _fileCache;

        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var path = PreferredEnvFile;
        if (File.Exists(path))
        {
            foreach (var raw in File.ReadAllLines(path))
            {
                var line = raw.Trim();
                if (line.Length == 0 || line.StartsWith("#")) continue;

                var eq = line.IndexOf('=');
                if (eq <= 0) continue;

                var name = line.Substring(0, eq).Trim();
                var value = line.Substring(eq + 1).Trim().Trim('"');
                if (name.Length > 0) map[name] = value;
            }
        }

        _fileCache = map;
        return map;
    }

    /// <summary>强制重读配置文件（保存设置后要立刻生效）。</summary>
    public static void InvalidateFileCache() => _fileCache = null;

    public static ModelConfig FromEnvironment()
    {
        var baseUrl = Lookup("OFFICEAI_MODEL_BASE_URL") ?? "https://api.deepseek.com/v1";
        var key = Lookup("OFFICEAI_MODEL_KEY") ?? Lookup("DEEPSEEK_API_KEY") ?? string.Empty;
        var model = Lookup("OFFICEAI_MODEL_NAME") ?? "deepseek-chat";
        var offline = Lookup("OFFICEAI_OFFLINE") is "1" or "true";

        var maxTokens = 8192;
        if (int.TryParse(Lookup("OFFICEAI_MODEL_MAX_TOKENS"), out var parsed) && parsed > 0) maxTokens = parsed;

        var trimmed = baseUrl.TrimEnd('/');

        return new ModelConfig
        {
            // 没写 supplier 行（旧配置）就按端点反推，别让界面显示"自定义"却配着 DeepSeek
            SupplierId = Lookup("OFFICEAI_CURRENT_SUPPLIER") ?? SupplierPresets.GuessId(trimmed),
            BaseUrl = trimmed,
            Model = model,
            ApiKey = key,
            MaxTokens = maxTokens,
            ExtraBody = Lookup("OFFICEAI_MODEL_EXTRA_BODY"),
            OfflineMode = offline,
        };
    }

    /// <summary>
    /// 启动时自检。返回 null = 可以用；返回文案 = 不能用，且要说清怎么修。
    /// 离线模式配了远程端点属于**配置矛盾**，必须拒绝启动 chat，而不是偷偷发出去。
    /// </summary>
    public string? Validate()
    {
        if (!Uri.TryCreate(BaseUrl, UriKind.Absolute, out var uri) || uri.Scheme is not ("http" or "https"))
        {
            return $"OFFICEAI_MODEL_BASE_URL 不是合法 URL：{BaseUrl}";
        }

        if (OfflineMode && !uri.IsLoopback)
        {
            return $"OFFICEAI_OFFLINE=1 但端点不是本机：{BaseUrl}。要么改成本地 vLLM，要么去掉 OFFICEAI_OFFLINE";
        }

        if (!HasKey && !uri.IsLoopback)
        {
            return "缺 API key。设 OFFICEAI_MODEL_KEY（或 DEEPSEEK_API_KEY）环境变量；本地端点不需要 key";
        }

        return ValidateExtraBody(ExtraBody);
    }

    /// <summary>
    /// extra_body 的格式校验。**保存前和运行时都用这一份**——
    /// 两处各写一遍，迟早出现"保存放过了、运行时拦下"的错位。
    /// </summary>
    public static string? ValidateExtraBody(string? extraBody)
    {
        if (string.IsNullOrWhiteSpace(extraBody)) return null;

        try
        {
            return System.Text.Json.Nodes.JsonNode.Parse(extraBody!) is System.Text.Json.Nodes.JsonObject
                ? null
                : "额外请求参数必须是 JSON 对象，如 {\"thinking\":{\"type\":\"enabled\"}}";
        }
        catch (System.Text.Json.JsonException ex)
        {
            return $"额外请求参数不是合法 JSON：{ex.Message}";
        }
    }

    /// <summary>给 /api/health 看的摘要。**绝不回显 key**，只回有没有。</summary>
    public object Describe() => new
    {
        supplier = SupplierId,
        supplier_name = SupplierPresets.NameOf(SupplierId),
        base_url = BaseUrl,
        model = Model,
        has_key = HasKey,
        offline_mode = OfflineMode,
        temperature = Temperature,
        max_tokens = MaxTokens,
        extra_body = ExtraBody,
    };

    /// <summary>进程环境变量优先，其次配置文件。公开是因为 ModelSettings 要用它读各家的存档。</summary>
    public static string? Lookup(string name)
    {
        var value = Environment.GetEnvironmentVariable(name);
        if (!string.IsNullOrWhiteSpace(value)) return value.Trim();

        return ReadEnvFile().TryGetValue(name, out var fromFile) && !string.IsNullOrWhiteSpace(fromFile)
            ? fromFile
            : null;
    }
}
