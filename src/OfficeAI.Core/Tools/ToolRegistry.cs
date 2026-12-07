using System.ComponentModel;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Guides;

namespace OfficeAI.Core.Tools;

public sealed record ToolDescriptor(string Name, string Description, Type ArgsType, bool Mutating, string Host)
{
    /// <summary>
    /// 由加载项进程本地执行、不派给页面。附件读取就是这一类：文件在加载项的盘上，
    /// 页面（WebView2）拿不到可交给宿主的本地路径。
    /// </summary>
    public bool Local => ToolRegistry.LocalToolNames.Contains(Name);
}

/// <summary>
/// 工具注册表。一条铁律在这里落地：**schema 只从 record 生成一次**，
/// 模型用的 function schema、桥侧入参校验、窗格收到的参数三者同源。
///
/// 反射只负责"有哪些字段、什么类型、是否必填、说明是什么"；
/// 范围校验和默认值走 <see cref="IToolArgs"/>——那两件事反射猜不出来。
/// </summary>
public sealed class ToolRegistry
{
    private static readonly JsonNamingPolicy Snake = JsonNamingPolicy.SnakeCaseLower;
    /// <summary>本地工具名单。加新的一定要同时说清为什么它不能走窗格。</summary>
    public static readonly HashSet<string> LocalToolNames = new(StringComparer.Ordinal)
    {
        "read_attachment",
    };

    // net472 没有 NullabilityInfoContext（.NET 6+）。改为直接读编译器写下的元数据：
    // required 修饰符 + [Nullable] 特性，见 IsRequired()。反射元数据是只读的，不需要加锁。

    private readonly Dictionary<string, ToolDescriptor> _tools = new(StringComparer.Ordinal);

    public static ToolRegistry CreateDefault()
    {
        var registry = new ToolRegistry();
        registry.Register(typeof(ReadRangeArgs));
        registry.Register(typeof(ListSheetsArgs));
        registry.Register(typeof(ReadUsedRangeArgs));
        registry.Register(typeof(GetCellMetaArgs));
        registry.Register(typeof(ReadSelectionArgs));
        registry.Register(typeof(GetLayoutArgs));
        registry.Register(typeof(ReadAttachmentArgs));
        registry.Register(typeof(SelectRangeArgs));
        registry.Register(typeof(GetWorkbookContextArgs));
        registry.Register(typeof(FindCellsArgs));
        registry.Register(typeof(ReadSheetFeaturesArgs));
        registry.Register(typeof(AggregateRangeArgs));
        registry.Register(typeof(ReadFormatsArgs));
        registry.Register(typeof(TracePrecedentsArgs));
        registry.Register(typeof(TraceDependentsArgs));
        registry.Register(typeof(LoadGuideArgs));
        registry.Register(typeof(ExportSheetArgs));

        // Word 侧（Host = word）。Excel 会话看不到它们，反之亦然。
        registry.Register(typeof(ReadDocumentArgs));
        registry.Register(typeof(ReadBlocksArgs));
        registry.Register(typeof(WordProbeArgs));
        registry.Register(typeof(CheckDocumentArgs));
        registry.Register(typeof(ListCommentsArgs));
        registry.Register(typeof(WordApplyOpsArgs));

        // 撤销不分宿主：用户在哪个窗口里说"撤回"，都该能用
        registry.Register(typeof(UndoArgs));
        registry.Register(typeof(ExportPdfArgs));
        registry.Register(typeof(CheckWorkbookArgs));
        registry.Register(typeof(ApplyOpsArgs));
        registry.Register(typeof(WriteRangeArgs));
        registry.Register(typeof(SetFormulaArgs));
        registry.Register(typeof(ClearRangeArgs));
        registry.Register(typeof(ReadLinksArgs));
        registry.Register(typeof(UpdateLinksArgs));
        registry.Register(typeof(BreakLinksArgs));

        // load_guide 的 description 里带"当前有哪些指南"的清单，而清单按宿主分发、
        // 又只该在 OpCatalog 定义一次。attribute 只能写常量，注册完覆盖成生成版。
        registry.Describe("load_guide", GuideCatalog.ToolDescription());

        // 同样地，check 的规则清单、find_cells 的 where 值域都只该在 Contracts 定义一次；
        // attribute 里写自然语言说明，机器清单在注册时追加（ADR-035 / ADR-043）。
        registry.Describe("check_workbook",
            registry.Find("check_workbook")!.Description
            + " 当前" + CheckRules.Describe(ToolHosts.Excel) + "，完整清单见 detail.rules。");
        registry.Describe("find_cells",
            registry.Find("find_cells")!.Description
            + " where 的可选值：" + FindCellsWhere.Description + "。");
        // read_document 的 section 值域同样只从 Contracts 出（ADR-046）；
        // PAGE 域 result 的宿主分页边界也追加同一份真源话术（ADR-047 AA 收口），
        // 模型每次带 schema 都看得见，不必先 load_guide 才知道 0 不是写坏了。
        registry.Describe("read_document",
            registry.Find("read_document")!.Description
            + " " + WordReadSections.PromptLine()
            + " " + WordHostBoundaries.PageFieldLine());
        return registry;
    }

    /// <summary>
    /// 覆盖运行时 description。**只给"目录类"工具用**：名字清单必须来自
    /// OpCatalog / ForHost，写死在 attribute 里就是第二份定义（ADR-034）。
    /// </summary>
    public void Describe(string name, string description)
    {
        if (!_tools.TryGetValue(name, out var current))
        {
            throw new ArgumentException("工具不存在：" + name, nameof(name));
        }

        _tools[name] = current with { Description = description };
    }

    public IReadOnlyList<ToolDescriptor> All => _tools.Values.ToList();

    /// <summary>某个宿主的工具（null = 全部）。</summary>
    public IReadOnlyList<ToolDescriptor> ForHost(string? host)
    {
        if (host is null) return All;

        // `any` 只对**已知宿主**生效。不然 ForHost("powerpoint") 也会拿到 undo，
        // 而"未知宿主必须零工具"这条是防止把 A1 寻址带进 PPT 的保护，不能被绕过。
        var known = string.Equals(host, ToolHosts.Excel, StringComparison.OrdinalIgnoreCase)
                 || string.Equals(host, ToolHosts.Word, StringComparison.OrdinalIgnoreCase);

        return _tools.Values
            .Where(d => string.Equals(d.Host, host, StringComparison.OrdinalIgnoreCase)
                     || (known && string.Equals(d.Host, ToolHosts.Any, StringComparison.OrdinalIgnoreCase)))
            .ToList();
    }

    /// <summary>
    /// 未知工具的统一失败信封。**清单只从 <see cref="ForHost"/> 生成**，调用方不许再手写一份：
    /// 手写清单曾漏掉后加的 <c>undo</c>，模型的报错提示里就永远看不到它，
    /// 会误以为是自己把名字拼错了，反复重试到预算耗尽。
    /// </summary>
    public ToolEnvelope UnknownTool(string host, string name)
    {
        var names = ForHost(host).Select(d => d.Name).ToArray();
        return ToolEnvelope.Failure(
            ErrorCodes.InvalidArgs,
            "这个宿主还没实现工具：" + name,
            "当前只有 " + string.Join(" / ", names),
            new JsonObject
            {
                ["available"] = new JsonObject { ["tools"] = FailureHints.Strings(names) },
                ["did_you_mean"] = FailureHints.Strings(FailureHints.Closest(name, names)),
            });
    }

    public void Register(Type argsType)
    {
        var attr = argsType.GetCustomAttribute<ToolAttribute>()
            ?? throw new ArgumentException($"{argsType.Name} 缺 [Tool] 特性", nameof(argsType));

        if (!typeof(IToolArgs).IsAssignableFrom(argsType))
        {
            throw new ArgumentException($"{argsType.Name} 必须实现 IToolArgs", nameof(argsType));
        }

        if (_tools.ContainsKey(attr.Name))
        {
            throw new ArgumentException($"工具名重复：{attr.Name}", nameof(argsType));
        }

        // net472 的 Dictionary 没有 TryAdd，用 ContainsKey + 索引器表达同一语义。
        _tools[attr.Name] = new ToolDescriptor(attr.Name, attr.Description, argsType, attr.Mutating, attr.Host);
    }

    public ToolDescriptor? Find(string name)
    {
        // net472 的 Dictionary 没有 GetValueOrDefault。
        return _tools.TryGetValue(name, out var found) ? found : null;
    }

    /// <summary>
    /// 校验并绑定入参。成功返回 null 并把实例写到 <paramref name="bound"/>；
    /// 失败返回 <c>invalid_args</c> 信封（可直接回给模型或作为 400 的 body）。
    ///
    /// 除了类型检查，还拒收**未知字段**：模型最常见的错误不是类型错，是字段名拼错
    /// （`max_row` / `maxRows`），静默忽略会让它以为没生效而反复重试。
    /// </summary>
    public ToolEnvelope? TryBind(string name, JsonNode? rawArgs, out IToolArgs? bound)
    {
        bound = null;

        var descriptor = Find(name);
        if (descriptor is null)
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"未知工具：{name}",
                $"可用工具：{string.Join(", ", _tools.Keys)}",
                new JsonObject
                {
                    ["did_you_mean"] = FailureHints.Strings(FailureHints.Closest(name, _tools.Keys)),
                });
        }

        var json = rawArgs as JsonObject ?? new JsonObject();
        if (rawArgs is not null and not JsonObject)
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                "args 必须是 JSON 对象",
                "把参数放进 {\"...\"} 里");
        }

        var schemaProps = Properties(descriptor.ArgsType);
        var unknown = UnknownKeys(json, BuildParametersSchema(descriptor.ArgsType));
        if (unknown.Count > 0)
        {
            /* 只列合法字段全集还不够：`ops[0].addres` 这种拼错，模型要从 30 个名字里
             * 自己找出 address。给每个未知键算一个最接近的名字，一轮就能改对（P0-4）。 */
            var candidates = schemaProps.Keys.Concat(NestedFieldCandidates(descriptor.ArgsType))
                .Distinct(StringComparer.Ordinal).ToArray();
            var guesses = new JsonObject();

            foreach (var key in unknown)
            {
                var leaf = key.Substring(key.LastIndexOf('.') + 1);
                var near = FailureHints.Closest(leaf, candidates, 1);
                if (near.Length > 0) guesses[key] = near[0];
            }

            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"{name} 不认识这些字段：{string.Join(", ", unknown)}",
                $"合法字段：{string.Join(", ", schemaProps.Keys)}"
                    + (guesses.Count > 0 ? "；照 detail.hints.did_you_mean_fields 改" : string.Empty),
                new JsonObject
                {
                    ["hints"] = new JsonObject { ["did_you_mean_fields"] = guesses },
                });
        }

        IToolArgs? instance;
        try
        {
            instance = (IToolArgs?)json.Deserialize(descriptor.ArgsType, JsonConfig.Options);
        }
        catch (JsonException ex)
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                $"{name} 参数类型不对：{ex.Message}",
                "对照 schema 检查字段类型（字符串要带引号，数字不要加引号）");
        }

        if (instance is null)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{name} 参数绑定失败", null);
        }

        var semantic = instance.Validate();
        if (semantic is not null)
        {
            return ToolEnvelope.Failure(ErrorCodes.InvalidArgs, $"{name}：{semantic}", "按 message 修正后重提");
        }

        // 需要区分错误码的校验（黑名单 op 要 op_rejected，不是 invalid_args）
        if (instance is IPreflightArgs preflight)
        {
            var detailed = preflight.Preflight();
            if (detailed is not null) return detailed;
        }

        bound = instance;
        return null;
    }

    /// <summary>
    /// 逐层找出 schema 不认识的键（含数组元素里的）。
    /// 只查顶层是不够的：`ops[0].addres` 这种拼错会被 STJ 静默丢掉，
    /// 然后报"op 缺 address"——模型会以为字段名对、只是值有问题，于是反复重试。
    /// </summary>
    private static List<string> UnknownKeys(JsonObject json, JsonObject schema, string prefix = "")
    {
        var unknown = new List<string>();
        if (schema["properties"] is not JsonObject props) return unknown;

        foreach (var pair in json)
        {
            var key = pair.Key;
            var value = pair.Value;
            if (props[key] is not JsonObject propSchema)
            {
                unknown.Add(prefix + key);
                continue;
            }

            var items = propSchema["type"]?.GetValue<string>() == "array"
                ? propSchema["items"] as JsonObject
                : null;
            if (items is null) continue;
            if (items["type"]?.GetValue<string>() != "object") continue;
            if (items["additionalProperties"]?.GetValue<bool>() != false) continue;
            if (value is not JsonArray array) continue;

            for (var i = 0; i < array.Count; i++)
            {
                if (array[i] is JsonObject item)
                {
                    unknown.AddRange(UnknownKeys(item, items, $"{prefix}{key}[{i}]."));
                }
            }
        }

        return unknown;
    }

    /// <summary>
    /// 数组元素里的合法字段名（如 <c>ops[]</c> 的 <c>address</c>）。
    /// 顶层 schema 只有 <c>ops</c> 这一个键，不给它，拼错 op 字段时就没得猜。
    /// </summary>
    private static IEnumerable<string> NestedFieldCandidates(Type argsType)
    {
        foreach (var prop in argsType.GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            var type = prop.PropertyType;
            if (!type.IsGenericType || type.GetGenericTypeDefinition() != typeof(List<>)) continue;

            foreach (var name in Properties(type.GetGenericArguments()[0]).Keys) yield return name;
        }
    }

    // ── schema 生成 ──────────────────────────────────────────

    /// <summary>OpenAI / function-calling 的 tools 数组。T7 直接用它的输出。</summary>
    /// <summary>
    /// 生成给模型的 function schema。<paramref name="host"/> 非空时只给这个宿主的工具——
    /// **这不是可选优化**：Excel 里出现 read_document、Word 里出现 read_range，
    /// 模型就会拿错寻址方式（A1 vs 段落索引），错得很安静。
    /// </summary>
    public JsonArray BuildFunctionSchemas(IEnumerable<string>? only = null, string? host = null)
    {
        var names = only?.ToHashSet(StringComparer.Ordinal);

        /* 宿主过滤**必须走 ForHost**，不能自己比 Host == host。
         * `undo` 的 Host 是 `any`（两个宿主都有），自己比就会把它筛掉——
         * 于是提示词教模型"撤回用 undo"，模型手里的工具清单里却没有它。
         * 这个坑真实存在过：单测用 ForHost 断言 24 个（全绿），
         * 而线上发 schema 走这里、只有 23 个（`officeai tools` 印出来的就是 23）。
         * 一处判据，两个调用方。
         */
        var allowed = host is null
            ? null
            : ForHost(host).Select(d => d.Name).ToHashSet(StringComparer.Ordinal);

        var result = new JsonArray();

        foreach (var descriptor in _tools.Values.OrderBy(d => d.Name, StringComparer.Ordinal))
        {
            if (names is not null && !names.Contains(descriptor.Name)) continue;
            if (allowed is not null && !allowed.Contains(descriptor.Name)) continue;

            result.Add(new JsonObject
            {
                ["type"] = "function",
                ["function"] = new JsonObject
                {
                    ["name"] = descriptor.Name,
                    ["description"] = descriptor.Description,
                    ["parameters"] = BuildParametersSchema(descriptor.ArgsType),
                },
            });
        }

        return result;
    }

    public static JsonObject BuildParametersSchema(Type argsType)
    {
        var props = new JsonObject();
        var required = new JsonArray();

        foreach (var pair in Properties(argsType))
        {
            var jsonName = pair.Key;
            var prop = pair.Value;
            props[jsonName] = PropertySchema(prop);

            if (IsRequired(prop))
            {
                required.Add(jsonName);
            }
        }

        var schema = new JsonObject
        {
            ["type"] = "object",
            ["properties"] = props,
            // 与 TryBind 的"拒收未知字段"对齐：schema 说不许加，实现也确实不许加
            ["additionalProperties"] = false,
        };

        if (required.Count > 0) schema["required"] = required;
        return schema;
    }

    private static JsonObject PropertySchema(PropertyInfo prop)
    {
        var schema = TypeSchema(prop.PropertyType);

        var desc = prop.GetCustomAttribute<DescriptionAttribute>()?.Description;
        if (!string.IsNullOrWhiteSpace(desc))
        {
            // description 放最前面，模型读 schema 时先看到人话
            var withDesc = new JsonObject { ["description"] = desc };
            foreach (var pair in schema.ToList())
            {
                var k = pair.Key;
                var v = pair.Value;
                schema.Remove(k);
                withDesc[k] = v?.DeepClone();
            }
            return withDesc;
        }

        return schema;
    }

    private static JsonObject TypeSchema(Type type, int depth = 0)
    {
        type = Nullable.GetUnderlyingType(type) ?? type;

        if (type == typeof(string)) return new JsonObject { ["type"] = "string" };
        if (type == typeof(bool)) return new JsonObject { ["type"] = "boolean" };
        if (type == typeof(int) || type == typeof(long) || type == typeof(short))
        {
            return new JsonObject { ["type"] = "integer" };
        }

        if (type == typeof(double) || type == typeof(float) || type == typeof(decimal))
        {
            return new JsonObject { ["type"] = "number" };
        }

        if (type.IsEnum)
        {
            var values = new JsonArray();
            foreach (var name in Enum.GetNames(type)) values.Add(Snake.ConvertName(name));
            return new JsonObject { ["type"] = "string", ["enum"] = values };
        }

        // 自由形状：values[][] 这类二维表交给工具自己解释，schema 只说"数组的数组"
        if (type == typeof(JsonNode) || type == typeof(JsonObject) || type == typeof(JsonArray)
            || type == typeof(JsonElement))
        {
            return [];
        }

        if (type.IsArray)
        {
            return new JsonObject
            {
                ["type"] = "array",
                ["items"] = TypeSchema(type.GetElementType()!, depth),
            };
        }

        if (type.IsGenericType)
        {
            var def = type.GetGenericTypeDefinition();
            if (def == typeof(List<>) || def == typeof(IReadOnlyList<>) || def == typeof(IList<>))
            {
                return new JsonObject
                {
                    ["type"] = "array",
                    ["items"] = TypeSchema(
                        type.GetGenericArguments()[0],
                        depth),
                };
            }
        }

        // 嵌套 record 展开成子 schema：不展开的话模型看不到 ops 里有哪些字段，
        // 只能靠猜，而 additionalProperties:false 在嵌套层也拦不住拼错的键
        if (depth < 2 && type.IsClass && type != typeof(string))
        {
            var props = Properties(type);
            if (props.Count > 0)
            {
                var nested = new JsonObject();
                var required = new JsonArray();

                foreach (var pair in props)
                {
                    var jsonName = pair.Key;
                    var prop = pair.Value;
                    nested[jsonName] = PropertySchema(prop);
                    if (IsRequired(prop)) required.Add(jsonName);
                }

                var schema = new JsonObject
                {
                    ["type"] = "object",
                    ["properties"] = nested,
                    ["additionalProperties"] = false,
                };
                if (required.Count > 0) schema["required"] = required;
                return schema;
            }
        }

        return new JsonObject { ["type"] = "object" };
    }

    /// <summary>
    /// 这个入参是不是必填。
    ///
    /// net472 没有 NullabilityInfoContext，所以直接读编译器产物：
    /// 1. Nullable&lt;T&gt; → 可空，非必填；
    /// 2. 值类型 → 必填（没写 ? 就是必填）；
    /// 3. 引用类型 → 先看 C# 11 的 required 修饰符，再看编译器生成的
    ///    [Nullable] 特性（1 = 非空，2 = 可空）。
    ///
    /// 契约层现在所有必填的引用/集合入参都用 required 标注，两条路都覆盖到，
    /// 不需要为了 net472 去契约层加注解。
    /// </summary>
    private static bool IsRequired(PropertyInfo prop)
    {
        if (Nullable.GetUnderlyingType(prop.PropertyType) is not null) return false;
        if (prop.PropertyType.IsValueType) return true;

        var attrs = prop.GetCustomAttributesData();
        foreach (var data in attrs)
        {
            if (data.AttributeType.FullName == "System.Runtime.CompilerServices.RequiredMemberAttribute")
            {
                return true;
            }
        }

        foreach (var data in attrs)
        {
            if (data.AttributeType.FullName != "System.Runtime.CompilerServices.NullableAttribute") continue;

            return IsNonNullable(data);
        }

        return false;
    }

    /// <summary>
    /// 读 [Nullable] 的第一个字节：1 = 非空，2 = 可空。
    /// 构造参数可能是 byte（单层），也可能是 byte 数组（嵌套类型，首元素是本层）。
    /// </summary>
    private static bool IsNonNullable(CustomAttributeData data)
    {
        if (data.ConstructorArguments.Count != 1) return false;

        var arg = data.ConstructorArguments[0];
        if (arg.ArgumentType == typeof(byte))
        {
            return arg.Value is byte b && b == 1;
        }

        if (arg.Value is System.Collections.Generic.IReadOnlyCollection<CustomAttributeTypedArgument> items
            && items.Count > 0)
        {
            var first = items.First();
            return first.ArgumentType == typeof(byte) && first.Value is byte fb && fb == 1;
        }

        return false;
    }

    private static readonly Dictionary<Type, Dictionary<string, PropertyInfo>> PropsCache = [];

    private static Dictionary<string, PropertyInfo> Properties(Type argsType)
    {
        lock (PropsCache)
        {
            if (PropsCache.TryGetValue(argsType, out var cached)) return cached;

            var map = new Dictionary<string, PropertyInfo>(StringComparer.Ordinal);
            foreach (var prop in argsType.GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                // 只要可写的（set / init）。计算属性（EffectiveMaxRows 之类）不是入参，
                // 漏了这条模型会收到一个 effective_max_rows 参数并试着传它
                if (!prop.CanWrite) continue;

                map[Snake.ConvertName(prop.Name)] = prop;
            }

            PropsCache[argsType] = map;
            return map;
        }
    }
}
