namespace OfficeAI.Core.Model;

/// <summary>
/// 可变的模型配置。启动时从环境变量/配置文件读一次；窗格里保存设置后
/// **重写配置文件并热加载**，不需要重启桥——否则改个模型名也要重启，太笨。
///
/// 线程安全：桥是并发的，DeepSeekClient 每次调用都读 Current，所以用 Volatile。
/// </summary>
public sealed class ModelSettings
{
    private readonly CoreLog log;
    private ModelConfig _current;

    public ModelSettings(CoreLog log) : this(log, ModelConfig.FromEnvironment())
    {
    }

    /// <summary>测试用：从给定配置起，不读环境变量也不读文件。</summary>
    public ModelSettings(CoreLog log, ModelConfig initial)
    {
        this.log = log;
        _current = initial;
    }

    public ModelConfig Current => Volatile.Read(ref _current);

    /// <summary>算出"如果保存会变成什么"，**不落盘**。测试连接用它试跑。</summary>
    public ModelConfig Preview(ModelPatch patch)
    {
        var current = Current;
        return current with
        {
            Model = Blank(patch.Model) ? current.Model : patch.Model!.Trim(),
            BaseUrl = Blank(patch.BaseUrl) ? current.BaseUrl : patch.BaseUrl!.Trim().TrimEnd('/'),
            ApiKey = Blank(patch.ApiKey) ? current.ApiKey : patch.ApiKey!.Trim(),
            MaxTokens = patch.MaxTokens is > 0 ? patch.MaxTokens.Value : current.MaxTokens,
            // 空串 = 清空（这是"关掉私有参数"的唯一方式），所以这里不能用"空=不改"
            ExtraBody = patch.ClearExtraBody ? null
                : patch.ExtraBody is null ? current.ExtraBody
                : patch.ExtraBody.Trim() is { Length: 0 } ? null
                : patch.ExtraBody.Trim(),
        };
    }

    /// <summary>保存一条修改。空值的字段保持原样；**api_key 为空表示"不改"**，不是"清空"。</summary>
    public ModelConfig Save(ModelPatch patch)
    {
        // 带了 supplier 且不是当前这家 → 先切过去（把它的存档投影出来），再走正常保存流程。
        // 这样"切到千问并填 Key"是一次请求，前端不用先切再存。
        if (!Blank(patch.Supplier) &&
            !string.Equals(patch.Supplier!.Trim(), Current.SupplierId, StringComparison.OrdinalIgnoreCase))
        {
            Select(patch.Supplier!.Trim());
        }

        var effective = Preview(patch);

        // 坏 JSON 在写盘之前就拦住：落进配置文件的坏值会让 chat_ready 一直是 false，很难查
        var extraProblem = ModelConfig.ValidateExtraBody(effective.ExtraBody);
        if (extraProblem is not null) throw new ArgumentException(extraProblem);

        ModelConfig.InvalidateFileCache();

        var model = effective.Model;
        var baseUrl = effective.BaseUrl;
        // key 留空 → 保持文件里原有的那一行不动（返回 KeepExisting 交给 WriteEnvFile 判断）
        var key = Blank(patch.ApiKey) ? KeepExisting : effective.ApiKey;
        var maxTokens = effective.MaxTokens;

        var supplierId = effective.SupplierId;
        var updates = new Dictionary<string, string?>
        {
            ["OFFICEAI_CURRENT_SUPPLIER"] = supplierId,
            ["OFFICEAI_MODEL_EXTRA_BODY"] = Blank(effective.ExtraBody) ? string.Empty : effective.ExtraBody,
            ["OFFICEAI_MODEL_BASE_URL"] = baseUrl,
            ["OFFICEAI_MODEL_NAME"] = model,
            ["OFFICEAI_MODEL_MAX_TOKENS"] = maxTokens.ToString(),
            // key 为空时**不写这一行**，保留文件里原有的值
            ["OFFICEAI_MODEL_KEY"] = key,
            // 这家自己的存档：下次切回来直接还原，不用重填
            [Saved(supplierId, "BASE_URL")] = baseUrl,
            [Saved(supplierId, "MODEL")] = model,
            [Saved(supplierId, "MAX_TOKENS")] = maxTokens.ToString(),
        };

        /* 存档里的 key：只要这家**现在真的有 key** 就落盘，不管这次有没有重新填。
         * 原来只在"填了新值"时写，结果是：用户只改一下 max_tokens（key 留空）之后切到别家，
         * 这把 key 就永久没了——切回来界面显示"还没填 Key"，看着像配置页把 key 弄丢了。
         * 空 key 时仍然不写，避免把存档里已有的值抹成空。 */
        if (effective.HasKey) updates[Saved(supplierId, "KEY")] = effective.ApiKey;

        WriteEnvFile(updates);

        ModelConfig.InvalidateFileCache();
        _current = ModelConfig.FromEnvironment();

        log.Info("模型设置已更新（{Supplier}）：{Model} @ {Base}（key {KeyState}，max_tokens={MaxTokens}）",
            _current.SupplierId, _current.Model, _current.BaseUrl,
            _current.HasKey ? "已配置" : "未配置", _current.MaxTokens);

        return _current;
    }

    private const string KeepExisting = "\u0000keep";

    /* ── 多供应商：每家存一份，切换时投影成运行时配置 ─────────────
     *
     * 存储仍然是**同一个 model.env**，不引入第二个配置文件：
     *   OFFICEAI_CURRENT_SUPPLIER=deepseek        ← 当前是谁
     *   OFFICEAI_MODEL_BASE_URL / _NAME / _KEY    ← 当前这家的投影，运行时只读这几行
     *   OFFICEAI_SAVED_<id>_BASE_URL / _KEY / ... ← 各家存档，切过去时投影出来
     *
     * 为什么保留"投影"而不是只存各家：运行时（DeepSeekClient / 健康检查 / 验收脚本）
     * 全都读 OFFICEAI_MODEL_*，让它们不必知道"供应商"这个概念。
     * 代价是投影和存档可能被手改弄得不一致——切一次供应商就重新投影，自然对齐。
     */

    private static string Saved(string supplierId, string field) => $"OFFICEAI_SAVED_{supplierId}_{field}";

    /// <summary>各家现状。**不回显 key**，只说有没有——窗格靠 has_key 决定要不要提示"还没填 Key"。</summary>
    public IReadOnlyList<SupplierState> Suppliers()
    {
        var cur = Current;
        var list = new List<SupplierState>(SupplierPresets.All.Length);

        foreach (var preset in SupplierPresets.All)
        {
            var isCurrent = string.Equals(cur.SupplierId, preset.Id, StringComparison.OrdinalIgnoreCase);
            var savedKey = ModelConfig.Lookup(Saved(preset.Id, "KEY"));
            var savedModel = ModelConfig.Lookup(Saved(preset.Id, "MODEL"));
            var savedBase = ModelConfig.Lookup(Saved(preset.Id, "BASE_URL"));

            // 当前这家的实际值以运行时配置为准：手改过 env 时存档可能是旧的
            list.Add(new SupplierState
            {
                Id = preset.Id,
                Name = preset.Name,
                BaseUrl = isCurrent ? cur.BaseUrl : (savedBase?.TrimEnd('/') ?? preset.BaseUrl),
                Model = isCurrent ? cur.Model : (savedModel ?? preset.Models.FirstOrDefault() ?? string.Empty),
                HasKey = isCurrent ? cur.HasKey : !string.IsNullOrWhiteSpace(savedKey),
                HasSaved = !string.IsNullOrWhiteSpace(savedKey),
                IsCurrent = isCurrent,
                Models = preset.Models,
                Note = preset.Note,
            });
        }

        return list;
    }

    /// <summary>
    /// 切到某一家：把它的存档投影成运行时配置。
    /// 没存过就落回预设默认（base_url + 第一个模型），key 留空——
    /// **绝不借用别家的 key**：那会让"切换失败"表现得像"key 错了"。
    /// </summary>
    public ModelConfig Select(string supplierId)
    {
        var preset = SupplierPresets.Find(supplierId)
            ?? throw new ArgumentException($"未知供应商：{supplierId}");

        /* 切走之前，先把**当前这家**回存进它的存档。
         *
         * 老配置里 key 只在投影（OFFICEAI_MODEL_KEY）里、存档（OFFICEAI_SAVED_*_KEY）是空的——
         * 那是多供应商改造之前留下的形态。不回存就切走，投影会被目标家覆盖，这把 key 永久丢失，
         * 切回来只会显示"还没填 Key"。这是实测踩到的：切到通义再切回，DeepSeek 的 key 就没了。 */
        if (!string.Equals(Current.SupplierId, preset.Id, StringComparison.OrdinalIgnoreCase))
        {
            PersistCurrent();
        }

        var baseUrl = ModelConfig.Lookup(Saved(preset.Id, "BASE_URL"))?.TrimEnd('/');
        var model = ModelConfig.Lookup(Saved(preset.Id, "MODEL"));
        var key = ModelConfig.Lookup(Saved(preset.Id, "KEY"));
        var maxRaw = ModelConfig.Lookup(Saved(preset.Id, "MAX_TOKENS"));

        // 自定义没有预设地址，切过去等于把端点清空——那会让 chat_ready 变 false 且看不出原因
        if (string.IsNullOrWhiteSpace(baseUrl)) baseUrl = preset.BaseUrl;
        if (string.IsNullOrWhiteSpace(baseUrl))
        {
            throw new ArgumentException("「自定义」没有默认端点：先填好 Base URL 再切过去");
        }

        if (string.IsNullOrWhiteSpace(model)) model = preset.Models.FirstOrDefault() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(model))
        {
            throw new ArgumentException($"「{preset.Name}」没有可用模型：先填模型名再切过去");
        }

        var maxTokens = int.TryParse(maxRaw, out var parsed) && parsed > 0 ? parsed : Current.MaxTokens;

        WriteProjection(preset.Id, baseUrl!, model!, key ?? string.Empty, maxTokens, Current.ExtraBody);
        _current = ModelConfig.FromEnvironment();

        log.Info("切到供应商 {Supplier}：{Model} @ {Base}（key {KeyState}）",
            preset.Name, _current.Model, _current.BaseUrl, _current.HasKey ? "已配置" : "未配置");

        return _current;
    }

    /// <summary>
    /// 把当前生效的配置回存到它自己那家的存档里。**切换前必须先做**，理由见 <see cref="Select"/>。
    /// 只写有值的字段：不拿空值去覆盖存档里可能还存在的旧值。
    /// </summary>
    private void PersistCurrent()
    {
        var cur = Current;
        var id = string.IsNullOrWhiteSpace(cur.SupplierId)
            ? SupplierPresets.GuessId(cur.BaseUrl)
            : cur.SupplierId;

        var updates = new Dictionary<string, string?>
        {
            [Saved(id, "BASE_URL")] = cur.BaseUrl,
            [Saved(id, "MODEL")] = cur.Model,
            [Saved(id, "MAX_TOKENS")] = cur.MaxTokens.ToString(),
        };

        if (cur.HasKey) updates[Saved(id, "KEY")] = cur.ApiKey;
        if (!string.IsNullOrWhiteSpace(cur.ExtraBody)) updates[Saved(id, "EXTRA_BODY")] = cur.ExtraBody;

        ModelConfig.InvalidateFileCache();
        WriteEnvFile(updates);
        ModelConfig.InvalidateFileCache();

        log.Info("回存当前供应商 {Supplier} 的配置（key {KeyState}）", id, cur.HasKey ? "有" : "无");
    }

    private static void WriteProjection(
        string supplierId, string baseUrl, string model, string apiKey, int maxTokens, string? extraBody)
    {
        ModelConfig.InvalidateFileCache();
        WriteEnvFile(new Dictionary<string, string?>
        {
            ["OFFICEAI_CURRENT_SUPPLIER"] = supplierId,
            ["OFFICEAI_MODEL_BASE_URL"] = baseUrl,
            ["OFFICEAI_MODEL_NAME"] = model,
            // 切换时**照实写空**：切到没配过 Key 的家就该显示"未配置"，
            // 沿用上一家的 Key 只会让人以为连上了、然后 401
            ["OFFICEAI_MODEL_KEY"] = apiKey,
            ["OFFICEAI_MODEL_MAX_TOKENS"] = maxTokens.ToString(),
            ["OFFICEAI_MODEL_EXTRA_BODY"] = string.IsNullOrWhiteSpace(extraBody) ? string.Empty : extraBody,
        });
        ModelConfig.InvalidateFileCache();
    }


    private static bool Blank(string? value) => string.IsNullOrWhiteSpace(value);

    /// <summary>
    /// 读改写，**不认识的键原样保留**——用户可能自己加了 OFFICEAI_OFFLINE=1 之类，
    /// 我们保存一次就把它删掉是不可接受的。
    /// </summary>
    private static void WriteEnvFile(Dictionary<string, string?> updates)
    {
        var path = ModelConfig.PreferredEnvFile;
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);

        var lines = File.Exists(path) ? File.ReadAllLines(path).ToList() : new List<string>();
        var handled = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        for (var i = 0; i < lines.Count; i++)
        {
            var raw = lines[i];
            var trimmed = raw.Trim();

            // 自己写过的说明如果过时了，顺手改掉——留着"改完要重启"是错的
            if (trimmed.Contains("改完要重启桥才生效"))
            {
                lines[i] = "# 窗格里保存即时生效；手改本文件后需要重启桥";
                continue;
            }

            if (trimmed.Length == 0 || trimmed.StartsWith("#")) continue;

            var eq = trimmed.IndexOf('=');
            if (eq <= 0) continue;

            var name = trimmed.Substring(0, eq).Trim();
            if (!updates.TryGetValue(name, out var value)) continue;

            handled.Add(name);
            if (value == KeepExisting) continue;          // 保持原行
            lines[i] = $"{name}={value}";
        }

        foreach (var pair in updates)
        {
            var name = pair.Key;
            var value = pair.Value;
            if (handled.Contains(name) || value == KeepExisting) continue;
            lines.Add($"{name}={value}");
        }

        if (lines.Count == 0 || !lines.Any(l => l.Contains("OFFICEAI_MODEL_BASE_URL")))
        {
            lines.Insert(0, "# OfficeAI 模型端点配置（本文件由窗格的「模型设置」维护，也可手改）");
        }

        File.WriteAllLines(path, lines);
    }
}

/// <summary>窗格提交的修改。字段为 null/空 = 该项不改。</summary>
public sealed record ModelPatch
{
    /// <summary>要操作哪一家（<see cref="SupplierPresets"/> 的 id）。空 = 当前这家。</summary>
    public string? Supplier { get; init; }

    public string? Model { get; init; }
    public string? BaseUrl { get; init; }
    public string? ApiKey { get; init; }
    public int? MaxTokens { get; init; }

    /// <summary>厂商私有请求参数（JSON 对象字符串）。传空串表示清空。</summary>
    public string? ExtraBody { get; init; }

    /// <summary>显式清空 extra_body（因为 null 表示"不改"，需要另一条路表达清空）。</summary>
    public bool ClearExtraBody { get; init; }
}

/// <summary>一家的现状，给窗格的供应商下拉用。**永远不含 key 本身**。</summary>
public sealed record SupplierState
{
    public required string Id { get; init; }

    public required string Name { get; init; }

    public required string BaseUrl { get; init; }

    public required string Model { get; init; }

    /// <summary>这家有没有可用的 key（当前这家的看运行时配置，其余看存档）。</summary>
    public required bool HasKey { get; init; }

    /// <summary>存档里有没有这把 key。用来区分"预设但没配过"和"配过又被清空"。</summary>
    public required bool HasSaved { get; init; }

    public required bool IsCurrent { get; init; }

    /// <summary>预设给的下拉候选。真名以厂商 /models 返回的为准。</summary>
    public required string[] Models { get; init; }

    public string Note { get; init; } = string.Empty;
}
