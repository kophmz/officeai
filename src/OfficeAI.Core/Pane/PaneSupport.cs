using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Core.Chat;
using OfficeAI.Core.Model;
using OfficeAI.Core.Skills;

namespace OfficeAI.Core.Pane;

/// <summary>
/// 窗格里**与宿主无关**的那部分：模型设置、技能清单、对话历史、页面目录。
///
/// 为什么抽出来：Excel 和 Word 各有一块 CTP + WebView2 面板，除了"怎么执行工具""现场信息是什么"，
/// 其余（模型 chip / 供应商切换 / 技能列表 / 历史 / 页面路径）**逐字相同**。
/// 复制一份的代价不是多写几百行，而是以后改一处永远漏一处——
/// 2026-11-09 刚在 Bridge/Core 两份提示词上吃过这个亏（漂移 178 行）。
///
/// 放在 Core 而不是各宿主：Core 两个目标（net472 / net10.0）都能编译，
/// 而这里只依赖 System.Text.Json 与文件 IO，不碰 WinForms / WebView2。
/// </summary>
public static class PaneSupport
{
    /// <summary>
    /// 模型设置。窗格的「模型与接口」面板读写它；保存后立即生效——
    /// 每次 chat 都新建 ModelSettings 从同一个文件重读，不需要重启。
    /// </summary>
    public static readonly ModelSettings Models = new ModelSettings(new CoreLog(AppPaths.LogDir));

    /// <summary>
    /// 对话记忆（ADR-048）。**按文档存**，不再按宿主存：一个工作簿/文档一条会话，
    /// 路径 → chatId 的映射在 <c>users/chat-index.json</c>。
    ///
    /// 老版本的 `chat-history.json` / `chat-history-word.json` 在首次访问时迁到
    /// <c>unbound-excel</c> / <c>unbound-word</c> 两条会话，原文件改名 <c>.migrated</c>——
    /// 数据不丢，但**不会再自动显示在任何文档上**（"换个工作簿还看到上次对话"就是它造成的）。
    /// </summary>
    private static ConversationStore? _conversations;

    /// <summary>
    /// 回退点（ADR-054）：每轮 AI 改动落完之后，把「怎么退回去」的凭据按会话存一份。
    /// 和对话分开存——对话被清空/裁剪不该连累回退点，反过来也一样。
    ///
    /// 只在内存里持有一个实例，但**数据在盘上**：面板关掉再打开、加载项重启，
    /// 只要凭据还有效（Word 侧靠全文指纹判），按钮就还能按。
    /// </summary>
    private static RollbackStore? _rollbacks;

    public static RollbackStore Rollbacks
    {
        get
        {
            lock (typeof(PaneSupport))
            {
                return _rollbacks ??= new RollbackStore(AppPaths.DataDir);
            }
        }
    }

    /// <summary>
    /// 历史回包里的回退点索引：<c>{"0": {turn, host}, "3": {...}}</c>。
    /// 页面按「第几个 assistant」取，用来给历史气泡挂回滚按钮——
    /// 这正是以前缺的那一块（撤销按钮只在当轮有效，面板一重开就没了）。
    /// </summary>
    public static JsonObject RollbacksForHistory(string? documentKey)
    {
        var map = new JsonObject();

        foreach (var point in Rollbacks.List(ChatIdFor(documentKey)))
        {
            if (!point.Reversible) continue;

            map[point.Turn.ToString(CultureInfo.InvariantCulture)] = new JsonObject
            {
                ["turn"] = point.Turn,
                ["host"] = point.Host,
            };
        }

        return map;
    }

    /// <summary>当前文档这一轮的 assistant 序号（0 起）——回退点靠它挂到对的气泡上。</summary>
    public static int NextAssistantIndex(string? documentKey) =>
        Conversations.Load(ChatIdFor(documentKey), ConversationStore.DisplayTurns)
            .Count(t => t.FromAssistant);

    /// <summary>
    /// 记一个回退点，返回给页面的凭据（没有可退的东西就返回 null）。两个宿主共用这一份。
    ///
    /// 两条纪律：
    /// <list type="number">
    /// <item><b>Word 必须有指纹</b>：它的退法是 <c>Undo(n)</c>，没有指纹就等于盲退，
    ///   而盲退会退掉用户自己的编辑（探针实证）。宁可没有按钮。</item>
    /// <item><b>没有凭据不落点</b>：落一个点不动的按钮比不挂按钮更糟。</item>
    /// </list>
    /// </summary>
    public static JsonObject? RememberRollback(
        string? documentKey, int turn, string host, JsonArray ids, int units, JsonObject snapshot)
    {
        var list = new List<string>();
        if (ids is not null)
        {
            foreach (var id in ids)
            {
                var value = id?.GetValue<string>();
                if (!string.IsNullOrWhiteSpace(value)) list.Add(value!);
            }
        }

        if (list.Count == 0 && units <= 0) return null;

        var digest = snapshot?["digest"]?.GetValue<string>();
        if (string.Equals(host, "word", StringComparison.Ordinal) && string.IsNullOrEmpty(digest)) return null;

        var point = new RollbackPoint
        {
            Turn = turn,
            Host = host,
            Ids = list,
            Units = units,
            Digest = digest,
            Chars = snapshot?["chars"]?.GetValue<int>() ?? 0,
            Paragraphs = snapshot?["paragraphs"]?.GetValue<int>() ?? 0,
            Ts = DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture),
        };

        Rollbacks.Append(ChatIdFor(documentKey), point);

        var wire = new JsonObject
        {
            ["turn"] = turn,
            ["host"] = host,
            ["units"] = units,
            ["chars"] = point.Chars,
            ["paragraphs"] = point.Paragraphs,
        };

        if (!string.IsNullOrEmpty(point.Digest)) wire["digest"] = point.Digest;

        var array = new JsonArray();
        foreach (var id in list) array.Add(id);
        wire["ids"] = array;

        return wire;
    }


    public static ConversationStore Conversations
    {
        get
        {
            lock (typeof(PaneSupport))
            {
                if (_conversations is not null) return _conversations;

                var store = new ConversationStore(AppPaths.DataDir);
                store.MigrateLegacy(Path.Combine(AppPaths.DataDir, "chat-history.json"), "excel");
                store.MigrateLegacy(Path.Combine(AppPaths.DataDir, "chat-history-word.json"), "word");
                _conversations = store;
                return store;
            }
        }
    }

    /// <summary>当前文档 → 会话 id。传 <c>null</c> / 空串时落到 <c>unbound</c> 桶。</summary>
    public static string ChatIdFor(string? documentKey) => Conversations.ResolveChatId(documentKey);

    /// <summary>读历史。默认给 UI 全部（200 条）；喂模型用 <see cref="ConversationStore.PromptTurns"/>。</summary>
    public static List<ChatTurn> LoadHistory(string? documentKey, int limit = ConversationStore.DisplayTurns) =>
        Conversations.Load(ChatIdFor(documentKey), limit);

    /// <summary>
    /// 历史回包里的一条，两个宿主共用同一份形状（ADR-054）。
    /// <c>meta</c> 是发出那一刻的选区/附件/队列只读快照，只给页面回显；
    /// 解析不了就当没有——旧 jsonl 没有这个键，不该让整个面板读不出来。
    /// </summary>
    public static JsonObject HistoryTurnJson(ChatTurn turn)
    {
        var item = new JsonObject { ["role"] = turn.Role, ["content"] = turn.Content };
        item["seq"] = turn.Seq;
        if (!string.IsNullOrEmpty(turn.Ts)) item["ts"] = turn.Ts;

        if (!string.IsNullOrWhiteSpace(turn.Meta))
        {
            try
            {
                if (JsonNode.Parse(turn.Meta!) is JsonObject meta) item["meta"] = meta.DeepClone();
            }
            catch (JsonException)
            {
                // 坏快照只影响这一块回显，别把整条历史丢掉
            }
        }

        return item;
    }

    /// <summary>
    /// <paramref name="userMeta"/> 是发出那一刻的选区/附件/队列快照（ADR-054）。
    /// 只在历史里留一份只读副本给气泡回显；喂模型的历史仍只有 Role/Content。
    /// </summary>
    public static void AppendHistory(string? documentKey, string user, string assistant, string? userMeta = null) =>
        Conversations.Append(ChatIdFor(documentKey), user, assistant, userMeta);

    /// <summary>
    /// 「重新生成」前把上一对问答删掉（ADR-054）：同一个问题再答一次，不是再问一遍。
    /// 返回是否真的删了——没有 assistant 的失败轮删不掉，页面据此决定要不要补一条用户气泡。
    /// </summary>
    public static bool DropLastTurn(string? documentKey) =>
        Conversations.DropLastTurn(ChatIdFor(documentKey));

    public static void ClearHistory(string? documentKey) => Conversations.Clear(ChatIdFor(documentKey));

    /// <summary>未保存文档落盘后，把临时会话搬到真实路径的会话下（目标已有则合并）。</summary>
    public static void RebindHistory(string? fromDocumentKey, string? toDocumentKey) =>
        Conversations.Rebind(ChatIdFor(fromDocumentKey), toDocumentKey);

    /// <summary>
    /// 新对话：给当前文档换一条新会话（旧会话留在盘上，不删）。
    /// 界面上的「新对话」按钮走它——它和「清空对话」是两件事：
    /// 清空是销毁，新对话只是"从现在起另起一条"。
    /// </summary>
    public static string NewChat(string? documentKey) => Conversations.Rotate(documentKey);

    /// <summary>
    /// 步骤 → 页面 JSON。**只在这里序列化一次**：两侧面板、探针、日志共用同一形状，
    /// 免得页面上出现 "Index" 和 "index" 混着读的情况。
    /// </summary>
    public static JsonObject StepJson(AgentStep step) =>
        (JsonObject)System.Text.Json.JsonSerializer.SerializeToNode(step, CoreJson.Options)!;

    /// <summary>整份轨迹 → JSON 数组。空轨迹给空数组（页面按长度判断，不给 null）。</summary>
    public static JsonArray TraceJson(IReadOnlyList<AgentStep>? trace)
    {
        var list = new JsonArray();
        if (trace == null) return list;

        foreach (var step in trace) list.Add(StepJson(step));
        return list;
    }

    /// <summary>
    /// 本轮落盘的写批 task_id 列表（<c>undo</c> 的入参）。
    /// 一轮里可能改了 3 批，界面要能按顺序从后往前退——只给最近一条会让人以为全退了。
    /// </summary>
    public static JsonArray BatchJson(IReadOnlyList<string>? batches)
    {
        var list = new JsonArray();
        if (batches == null) return list;

        foreach (var batch in batches) list.Add(JsonValue.Create(batch));
        return list;
    }

    /// <summary>
    /// 面板布局偏好：停靠哪一侧 + 打开 Office 时要不要自动弹面板。
    /// 存 <c>users/pane-layout.json</c>。**两个键同住一个文件，写一个必须保留另一个**——
    /// 早先 <c>SavePaneSide</c> 是整份重写，加了第二个键之后那样写会把对方的设置抹掉（ADR-064）。
    /// </summary>
    public readonly record struct PaneLayout(string Side, bool AutoOpen);

    private static string LayoutPath => Path.Combine(AppPaths.DataDir, "pane-layout.json");

    /// <summary>默认值：右侧停靠、启动不弹面板。</summary>
    public static PaneLayout ParseLayout(JsonObject? root)
    {
        var side = "right";
        if (root?["side"] is JsonValue sideValue && sideValue.TryGetValue<string>(out var saved) &&
            string.Equals(saved, "left", StringComparison.OrdinalIgnoreCase))
        {
            side = "left";
        }

        var autoOpen = root?["auto_open"] is JsonValue autoValue && autoValue.TryGetValue<bool>(out var on) && on;

        return new PaneLayout(side, autoOpen);
    }

    /// <summary>
    /// 把这次要改的键合进已有 JSON。<paramref name="side"/> / <paramref name="autoOpen"/> 为
    /// <c>null</c> 表示"这次不改"，另一个键原样留着。
    /// </summary>
    public static JsonObject MergeLayout(JsonObject? root, string? side = null, bool? autoOpen = null)
    {
        var merged = root?.DeepClone() as JsonObject ?? new JsonObject();

        if (side is not null) merged["side"] = string.Equals(side, "left", StringComparison.OrdinalIgnoreCase) ? "left" : "right";
        if (autoOpen is not null) merged["auto_open"] = autoOpen.Value;

        return merged;
    }

    private static JsonObject ReadLayout()
    {
        try
        {
            if (!File.Exists(LayoutPath)) return new JsonObject();

            return JsonNode.Parse(File.ReadAllText(LayoutPath, System.Text.Encoding.UTF8)) as JsonObject
                   ?? new JsonObject();
        }
        catch (Exception)
        {
            // 坏文件当没有：偏好不是数据，读不出来就用默认值
            return new JsonObject();
        }
    }

    private static CoreLog? _layoutLog;

    private static void WriteLayout(string? side, bool? autoOpen)
    {
        try
        {
            Directory.CreateDirectory(AppPaths.DataDir);

            var merged = MergeLayout(ReadLayout(), side, autoOpen);

            File.WriteAllText(LayoutPath, merged.ToJsonString(CoreJson.Options), new System.Text.UTF8Encoding(false));
        }
        catch (Exception ex)
        {
            /* 偏好写不进去不影响使用（下次按默认值来），但**不许静默**：
             * 界面会按读回值显示，用户看到"开关没变化"时必须能在日志里找到为什么。 */
            _layoutLog ??= new CoreLog(AppPaths.LogDir);
            _layoutLog.Error("写 pane-layout.json 失败：{path} {message}", LayoutPath, ex.Message);
        }
    }

    /// <summary>盘上的真实布局（缺文件/坏文件按默认值）。</summary>
    public static PaneLayout ReadPaneLayout() => ParseLayout(ReadLayout());

    /// <summary>上次面板停在哪一侧（<c>right</c> / <c>left</c>）。</summary>
    public static string SavedPaneSide() => ReadPaneLayout().Side;

    public static void SavePaneSide(string? side) => WriteLayout(side, null);

    /// <summary>
    /// 打开 Office 时是否自动弹出面板。**默认不弹**（用户 2026-11-27 的要求：
    /// 打开文档先看内容，要用时点 Ribbon「打开面板」）。
    /// 只有显式写了 <c>{"auto_open": true}</c> 才在启动时显示——缺键 = 关，
    /// 这样老配置（只有 side）升级后自动落到新行为，不需要迁移代码。
    /// </summary>
    public static bool AutoOpenOnStart() => ReadPaneLayout().AutoOpen;

    public static void SaveAutoOpenOnStart(bool on) => WriteLayout(null, on);

    /// <summary>内置技能：名字 + 一句话说明 + 填进输入框的提示词。</summary>
    public sealed record BuiltinSkill(string Id, string Name, string Prompt);

    /// <summary>
    /// 找页面目录。先看程序集旁的 <c>web</c>（发布态），再回落仓库里的源码目录（开发态，
    /// 改完不用重新构建就能看到效果）。
    ///
    /// <paramref name="projectFolder"/> 是宿主项目名（如 <c>OfficeAI.ExcelAddIn</c>）——
    /// 两个宿主的页面资源目前只有 Excel 那一份，Word 也指向它：一份 UI，两个宿主。
    /// </summary>
    public static string FindWebDir(string projectFolder = "OfficeAI.ExcelAddIn")
    {
        var candidates = new[]
        {
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "web"),
            Path.Combine(AppPaths.Root, "src", projectFolder, "web"),
        };

        foreach (var dir in candidates)
        {
            if (File.Exists(Path.Combine(dir, "index.html"))) return dir;
        }

        return candidates[0];
    }

    /// <summary>
    /// 技能 = 预置的任务模板。选中后填进输入框（**不直接发送**），
    /// 用户还要补上具体对象，否则技能只是个空壳。
    ///
    /// 内置的由宿主给（Excel 讲表、Word 讲文档），文件技能两边共用 <c>users/skills/</c>。
    /// </summary>
    public static JsonArray BuildSkills(IEnumerable<BuiltinSkill> builtins)
    {
        var array = new JsonArray();

        foreach (var skill in builtins)
        {
            AddSkill(array, skill.Id, skill.Name, skill.Prompt);
        }

        var dir = Path.Combine(AppPaths.DataDir, "skills");
        if (!Directory.Exists(dir)) return array;

        foreach (var file in SkillFiles(dir))
        {
            try
            {
                var parsed = SkillParser.Parse(File.ReadAllText(file));

                // 解析不出来（空的 / front matter 没闭合）就整份跳过：
                // 装上一个"看着能用、实际少了约束"的技能比没装更糟
                if (parsed is null) continue;

                var relative = file.Substring(dir.Length).TrimStart(Path.DirectorySeparatorChar, '/');
                var name = parsed.Name.Length > 0 ? parsed.Name : SkillFallbackName(file);

                AddSkill(array, "file:" + relative, name, parsed.Prompt, parsed.Description);
            }
            catch (Exception)
            {
                // 单个坏文件不该让整个技能列表消失
            }
        }

        return array;
    }

    /// <summary>
    /// 技能文件：`users/skills/*.md`，以及 `users/skills/&lt;名字&gt;/SKILL.md`。
    ///
    /// 为什么两种都收：前者是我们自己的土规矩（用户已经写好的文件），
    /// 后者是技能包的标准结构——从网上拿一个下来，解压就是一个目录扔进 skills。
    /// </summary>
    private static IEnumerable<string> SkillFiles(string dir)
    {
        foreach (var file in Directory.GetFiles(dir, "*.md")) yield return file;

        foreach (var sub in Directory.GetDirectories(dir))
        {
            var skill = Path.Combine(sub, "SKILL.md");
            if (File.Exists(skill)) yield return skill;
        }
    }

    /// <summary>`users/skills/月度对账/SKILL.md` 的文件名叫 SKILL，拿它当名字毫无意义，用目录名。</summary>
    private static string SkillFallbackName(string file)
    {
        var stem = Path.GetFileNameWithoutExtension(file);

        if (string.Equals(stem, "SKILL", StringComparison.OrdinalIgnoreCase))
        {
            var parent = Path.GetDirectoryName(file);
            if (!string.IsNullOrEmpty(parent)) return Path.GetFileName(parent);
        }

        return stem;
    }

    private static void AddSkill(JsonArray array, string id, string name, string prompt, string? description = null)
    {
        var item = new JsonObject
        {
            ["id"] = id,
            ["name"] = name,
            ["prompt"] = prompt,
        };

        if (!string.IsNullOrWhiteSpace(description)) item["description"] = description!.Trim();

        array.Add(item);
    }

    /// <summary>
    /// 模型目录：给窗格渲染模型 chip、供应商下拉和配置表单。
    ///
    /// **key 只给长度和后四位**，永不回传明文 —— 它已经在配置页填过一次，
    /// 没有理由在 JSON 里再走一趟（窗格日志、开发者工具都能看到）。
    /// </summary>
    public static JsonObject BuildModelPayload()
    {
        var cfg = Models.Current;
        var preset = SupplierPresets.Find(cfg.SupplierId);

        var suppliers = new JsonArray();
        foreach (var state in Models.Suppliers())
        {
            var models = new JsonArray();
            foreach (var name in state.Models) models.Add(JsonValue.Create(name));

            suppliers.Add(new JsonObject
            {
                ["id"] = state.Id,
                ["name"] = state.Name,
                ["base_url"] = state.BaseUrl,
                ["model"] = state.Model,
                ["has_key"] = state.HasKey,
                ["has_saved"] = state.HasSaved,
                ["is_current"] = state.IsCurrent,
                ["note"] = state.Note,
                ["models"] = models,
            });
        }

        var problem = cfg.Validate();

        return new JsonObject
        {
            ["type"] = "model",
            ["ok"] = true,
            ["supplier"] = cfg.SupplierId,
            ["supplier_name"] = preset?.Name ?? "自定义",
            ["base_url"] = cfg.BaseUrl,
            ["model"] = cfg.Model,
            ["max_tokens"] = cfg.MaxTokens,
            ["extra_body"] = cfg.ExtraBody,
            ["has_key"] = cfg.HasKey,
            ["key_length"] = cfg.HasKey ? cfg.ApiKey.Length : 0,
            ["key_tail"] = cfg.HasKey && cfg.ApiKey.Length > 4
                ? cfg.ApiKey.Substring(cfg.ApiKey.Length - 4)
                : string.Empty,
            ["config_file"] = AppPaths.EnvFile,
            ["chat_ready"] = problem is null,
            ["problem"] = problem,
            ["suppliers"] = suppliers,
        };
    }

    /// <summary>窗格提交的模型改动。<c>null</c> 的字段表示"这次没改"，不是"清空"。</summary>
    public static ModelPatch ParseModelPatch(JsonObject msg) => new ModelPatch
    {
        Supplier = msg["supplier"]?.GetValue<string>(),
        Model = msg["model"]?.GetValue<string>(),
        BaseUrl = msg["base_url"]?.GetValue<string>(),
        ApiKey = msg["api_key"]?.GetValue<string>(),
        MaxTokens = msg["max_tokens"] is JsonValue maxValue && maxValue.TryGetValue<int>(out var maxTokens)
            ? maxTokens
            : null,
        ExtraBody = msg["extra_body"]?.GetValue<string>(),
        ClearExtraBody = msg["clear_extra_body"]?.GetValue<bool>() == true,
    };

    /// <summary>
    /// 解析窗格带上来的对话历史。**只收文字**：tool_calls / tool 消息必须严格配对，
    /// 裁到半路会 400，所以窗格那边也从不发它们上来。
    /// 上限 8 条（约 3 轮 + 余量），多了只烧 token 不增加理解。
    /// </summary>
    public static List<ChatTurn> ParseHistory(JsonNode? history)
    {
        var turns = new List<ChatTurn>();
        if (history is not JsonArray array) return turns;

        foreach (var node in array)
        {
            if (turns.Count >= 8) break;

            var content = node?["content"]?.GetValue<string>();
            if (string.IsNullOrWhiteSpace(content)) continue;

            turns.Add(new ChatTurn
            {
                Role = node?["role"]?.GetValue<string>() ?? "user",
                Content = content!,
            });
        }

        return turns;
    }
}
