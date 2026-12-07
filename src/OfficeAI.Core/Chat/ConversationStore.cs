using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;

namespace OfficeAI.Core.Chat;

/// <summary>
/// 按**文档**存的对话记忆（ADR-048）。形态：
/// `packages/project-store/src/store.ts` 实现，语义逐条对齐：
///
/// 1. 一条会话一个 JSONL：`users/chats/&lt;chatId&gt;.jsonl`，每行
///    <c>{"seq":0,"ts":"2026-11-10T12:30:05.795Z","role":"user","text":"…"}</c>。
///    `seq` 单调递增、`ts` 是 UTC ISO——UI 靠它显示"今天 14:32 / 昨天"。
/// 2. 文件路径 → chatId 的映射落在 `users/chat-index.json` 的
///    <c>chat_id_by_path</c>。**首次解析时注册，之后改名/移动只改键**，
///    chatId 不变，历史永远跟着文件走（原版注释：history always follows the file）。
/// 3. 没有映射时用 <c>sha256(canonicalKey)[:16]</c> 兜底，并回看旧键，
///    避免早先版本写下的会话找不回来。
/// 4. 未保存文档用 <c>temp-*</c> 会话；首次落盘时 <see cref="Rebind"/> 搬到真实
///    路径的会话下，目标已存在则按 seq 续号合并（原版 rebindChat / renameOrMergeChat）。
///
/// **不存 tool_calls**：与 <see cref="ChatHistoryStore"/> 同一条理由——tool 消息必须
/// 严格配对，裁到半路会把下一次请求打成 400。<c>tools</c> 是模型自己的
/// 独立字段（不是 OpenAI messages），我们不需要。
/// </summary>
public sealed class ConversationStore
{
    /// <summary>给模型的上限。原来是 6 条（约 3 轮），超过只烧 token 不长理解。</summary>
    public const int PromptTurns = 6;

    /// <summary>给 UI 的上限（DEFAULT_CHAT_LIMIT）。</summary>
    public const int DisplayTurns = 200;

    private const int MaxTextChars = 32000;

    private readonly string _dataDir;
    private readonly string _indexPath;
    private readonly string _chatsDir;
    private readonly object _gate = new object();
    private readonly Dictionary<string, int> _seqCounters = new Dictionary<string, int>(StringComparer.Ordinal);

    public ConversationStore(string dataDir)
    {
        _dataDir = dataDir;
        _indexPath = Path.Combine(dataDir, "chat-index.json");
        _chatsDir = Path.Combine(dataDir, "chats");
    }

    public string ChatsDir => _chatsDir;

    /// <summary>
    /// 路径键：先按盘符路径规范化，再统一小写 + NFC 归一。
    /// Windows 大小写不敏感，同一个文件的 `C:\A.xlsx` 与 `c:\a.XLSX` 必须落到同一个会话。
    /// 未保存文档（`Book1`）不是合法路径，原样当键用——它就是那个文档的身份。
    /// </summary>
    public static string CanonicalKey(string? pathOrName)
    {
        var s = (pathOrName ?? string.Empty).Trim();
        if (s.Length == 0) return "unbound";

        try
        {
            if (Path.IsPathRooted(s)) s = Path.GetFullPath(s);
        }
        catch (Exception)
        {
            // 非法路径按原样处理：宁可多一个桶，也不要抛异常把面板打挂
        }

        s = s.Replace('/', '\\').Normalize(NormalizationForm.FormC);
        return s.ToLowerInvariant();
    }

    /// <summary>chatId = sha256(路径键) 前 16 位。</summary>
    public static string HashKey(string key)
    {
        using var sha = SHA256.Create();
        var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(key));
        var sb = new StringBuilder(16);
        for (var i = 0; i < 8; i++) sb.Append(bytes[i].ToString("x2", CultureInfo.InvariantCulture));
        return sb.ToString();
    }

    /// <summary>未保存文档的临时会话 id。宿主在落盘后调 <see cref="Rebind"/> 迁移。</summary>
    public static string NewTempChatId() => "temp-" + Guid.NewGuid().ToString("N").Substring(0, 12);

    public string ChatPath(string chatId) => Path.Combine(_chatsDir, chatId + ".jsonl");

    /// <summary>
    /// 解析文件的会话 id：有映射用映射（顺手把旧键迁到规范键）；
    /// 没有就按 hash 兜底并注册。**注册是幂等的**。
    /// </summary>
    public string ResolveChatId(string? pathOrName)
    {
        var key = CanonicalKey(pathOrName);

        lock (_gate)
        {
            var index = ReadIndex();
            var map = index["chat_id_by_path"] as JsonObject ?? new JsonObject();
            index["chat_id_by_path"] = map;

            if (map[key]?.GetValue<string>() is { Length: > 0 } mapped) return mapped;

            // 旧键回看：早先版本可能用未规范化的原串注册过
            foreach (var alt in LegacyKeys(pathOrName))
            {
                if (alt == key) continue;
                if (map[alt]?.GetValue<string>() is { Length: > 0 } legacy)
                {
                    map.Remove(alt);
                    map[key] = legacy;
                    WriteIndex(index);
                    return legacy;
                }
            }

            var chatId = HashKey(key);
            map[key] = chatId;
            WriteIndex(index);
            return chatId;
        }
    }

    /// <summary>
    /// 给这个文档**另起一条会话**（界面上的「新对话」）：把 路径→chatId 的映射换成新 id，
    /// 旧会话文件原样留在 <c>users/chats/</c> 下，不删也不改。
    ///
    /// <para>
    /// 新 id 由 <c>key + tick</c> 派生，并**保证落不到已有的会话上**：tick 在 Windows 上的
    /// 粒度约 1ms，连点两次很可能拿到同一个值，于是"新对话"里出现了上一轮的内容。
    /// 所以生成后逐个比对——只要撞上当前映射或已有文件，就加序号重来。
    /// 顺带把早先未规范化的旧键清掉——不清的话下一次解析会先从旧键回看到**旧会话**，
    /// 「新对话」看起来就像没生效。
    /// </para>
    /// </summary>
    public string Rotate(string? pathOrName)
    {
        var key = CanonicalKey(pathOrName);

        lock (_gate)
        {
            var index = ReadIndex();
            var map = index["chat_id_by_path"] as JsonObject ?? new JsonObject();
            index["chat_id_by_path"] = map;

            var current = map[key]?.GetValue<string>();
            var stamp = DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture);

            var chatId = HashKey(key + "#" + stamp);
            for (var attempt = 1; attempt < 100
                && (string.Equals(chatId, current, StringComparison.Ordinal) || File.Exists(ChatPath(chatId)));
                attempt++)
            {
                chatId = HashKey(key + "#" + stamp + "#" + attempt.ToString(CultureInfo.InvariantCulture));
            }

            map[key] = chatId;

            foreach (var alt in LegacyKeys(pathOrName))
            {
                if (alt != key) map.Remove(alt);
            }

            WriteIndex(index);
            return chatId;
        }
    }

    /// <summary>只读解析：不注册、不写盘。用于"打开面板先看一眼有没有历史"。</summary>
    public string PeekChatId(string? pathOrName)
    {
        var key = CanonicalKey(pathOrName);

        lock (_gate)
        {
            var map = ReadIndex()["chat_id_by_path"] as JsonObject;
            if (map?[key]?.GetValue<string>() is { Length: > 0 } mapped) return mapped;

            foreach (var alt in LegacyKeys(pathOrName))
            {
                if (alt == key) continue;
                if (map?[alt]?.GetValue<string>() is { Length: > 0 } legacy) return legacy;
            }

            return HashKey(key);
        }
    }

    /// <summary>读最近 <paramref name="limit"/> 条（按 seq 升序）。坏行跳过，不炸面板。</summary>
    public List<ChatTurn> Load(string chatId, int limit = DisplayTurns)
    {
        var turns = new List<ChatTurn>();
        var path = ChatPath(chatId);
        if (limit <= 0) limit = DisplayTurns;

        lock (_gate)
        {
            if (!File.Exists(path)) return turns;

            try
            {
                foreach (var line in File.ReadAllLines(path, Encoding.UTF8))
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;

                    JsonNode? node;
                    try { node = JsonNode.Parse(line); }
                    catch (Exception) { continue; }

                    var text = node?["text"]?.GetValue<string>();
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    turns.Add(new ChatTurn
                    {
                        Role = node?["role"]?.GetValue<string>() ?? "user",
                        Content = text!,
                        Seq = node?["seq"] is JsonValue seqValue && seqValue.TryGetValue<int>(out var seq) ? seq : 0,
                        Ts = node?["ts"]?.GetValue<string>(),
                        // 历史气泡的只读快照（ADR-054）。只挂在 user 行上，
                        // 解析不了就当没有——旧 jsonl 没有这个键，不该让整个面板读不出来。
                        Meta = node?["meta"] is JsonObject meta ? meta.ToJsonString() : null,
                    });
                }
            }
            catch (Exception)
            {
                // 读不出来就当没有：宁可少一轮上下文，也不要在启动时炸
                return new List<ChatTurn>();
            }
        }

        turns.Sort((a, b) => a.Seq.CompareTo(b.Seq));
        if (turns.Count > limit) turns = turns.GetRange(turns.Count - limit, limit);
        return turns;
    }

    /// <summary>
    /// 追加一轮（用户 + 助手）。seq 由存储层分配，ts 用当前 UTC。
    /// <paramref name="userMeta"/> 是发出那一刻的选区/附件/队列快照（ADR-054），
    /// 只给历史气泡回显，**不进模型消息**。
    /// </summary>
    public void Append(string chatId, string user, string assistant, string? userMeta = null)
    {
        if (!string.IsNullOrWhiteSpace(user)) AppendOne(chatId, "user", user, userMeta);
        if (!string.IsNullOrWhiteSpace(assistant)) AppendOne(chatId, "assistant", assistant);
    }

    public void AppendOne(string chatId, string role, string text, string? meta = null)
    {
        if (string.IsNullOrWhiteSpace(text)) return;

        var body = text.Length > MaxTextChars ? text.Substring(0, MaxTextChars) + "…" : text;

        lock (_gate)
        {
            Directory.CreateDirectory(_chatsDir);
            var seq = NextSeq(chatId);
            var record = new JsonObject
            {
                ["seq"] = seq,
                ["ts"] = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture),
                ["role"] = role,
                ["text"] = body,
            };

            /* 只收 JSON 对象、只挂在 user 行上。页面发来的快照是不可信输入：
               坏值/数组/字符串一律丢掉，别把一行 jsonl 写坏（坏行会被 Load 跳过）。 */
            if (!string.IsNullOrWhiteSpace(meta) && string.Equals(role, "user", StringComparison.Ordinal))
            {
                try
                {
                    if (JsonNode.Parse(meta!) is JsonObject obj) record["meta"] = obj.DeepClone();
                }
                catch (JsonException)
                {
                    // 静默丢掉：气泡少一块回显，比整条历史读不出来轻得多
                }
            }

            File.AppendAllText(ChatPath(chatId), record.ToJsonString(CoreJson.Options) + "\n", new UTF8Encoding(false));
        }
    }

    /// <summary>
    /// 删掉最后一对 user + assistant（ADR-054 的「重新生成」）。
    ///
    /// 为什么要删：重新生成是**同一个问题再回答一次**，不是再问一遍。
    /// 只追加会在历史里留下两条一模一样的提问，喂给模型时又变成「刚才问过的问题」，
    /// 下一轮它还会照着那个重复结构去理解。
    ///
    /// 返回是否真的删了（没有 assistant 的失败轮返回 false，页面据此决定是否追加）。
    /// 删完把 seq 计数清掉，让下一次 Append 重新按文件里的最大 seq 续号。
    /// </summary>
    public bool DropLastTurn(string chatId)
    {
        lock (_gate)
        {
            var path = ChatPath(chatId);
            if (!File.Exists(path)) return false;

            List<string> lines;
            try
            {
                lines = File.ReadAllLines(path, Encoding.UTF8)
                    .Where(l => !string.IsNullOrWhiteSpace(l))
                    .ToList();
            }
            catch (Exception)
            {
                return false;
            }

            var lastAssistant = -1;
            for (var i = lines.Count - 1; i >= 0; i--)
            {
                if (string.Equals(RoleOf(lines[i]), "assistant", StringComparison.OrdinalIgnoreCase))
                {
                    lastAssistant = i;
                    break;
                }
            }

            if (lastAssistant < 0) return false;

            // 先删索引大的，再删它前面那条 user
            lines.RemoveAt(lastAssistant);
            if (lastAssistant - 1 >= 0
                && string.Equals(RoleOf(lines[lastAssistant - 1]), "user", StringComparison.OrdinalIgnoreCase))
            {
                lines.RemoveAt(lastAssistant - 1);
            }

            try
            {
                var temp = path + ".tmp";
                File.WriteAllText(temp, string.Join("\n", lines) + (lines.Count > 0 ? "\n" : string.Empty),
                    new UTF8Encoding(false));

                if (File.Exists(path)) File.Delete(path);
                File.Move(temp, path);
            }
            catch (Exception)
            {
                return false;
            }

            _seqCounters.Remove(chatId);
            return true;
        }
    }

    private static string? RoleOf(string line)
    {
        try
        {
            return (JsonNode.Parse(line) as JsonObject)?["role"]?.GetValue<string>();
        }
        catch (JsonException)
        {
            return null;
        }
    }

    /// <summary>清空一条会话（面板「清空对话」）。同时摘掉指向它的映射，避免下次又找回来。</summary>
    public void Clear(string chatId)
    {
        lock (_gate)
        {
            try
            {
                var path = ChatPath(chatId);
                if (File.Exists(path)) File.Delete(path);
            }
            catch (Exception)
            {
                // 删不掉就算了，下次 Append 会续写
            }

            _seqCounters.Remove(chatId);

            var index = ReadIndex();
            if (index["chat_id_by_path"] is JsonObject map)
            {
                var drop = new List<string>();
                foreach (var pair in map)
                {
                    if (string.Equals(pair.Value?.GetValue<string>(), chatId, StringComparison.Ordinal)) drop.Add(pair.Key);
                }

                foreach (var key in drop) map.Remove(key);
                if (drop.Count > 0) WriteIndex(index);
            }
        }
    }

    /// <summary>
    /// 未保存文档第一次落盘：把临时会话搬到真实路径对应的会话下。
    /// 目标已有内容就按 seq 续号合并（对齐原版 renameOrMergeChat），不覆盖旧对话。
    /// </summary>
    public void Rebind(string tempChatId, string? savedPathOrName)
    {
        var targetId = ResolveChatId(savedPathOrName);
        if (string.Equals(targetId, tempChatId, StringComparison.Ordinal)) return;

        lock (_gate)
        {
            var source = ChatPath(tempChatId);
            if (!File.Exists(source)) return;

            Directory.CreateDirectory(_chatsDir);
            var target = ChatPath(targetId);

            try
            {
                if (!File.Exists(target))
                {
                    File.Move(source, target);
                }
                else
                {
                    AppendReSeq(source, target);
                }
            }
            catch (Exception)
            {
                return; // 搬不动就留着临时会话，至少不丢
            }

            _seqCounters.Remove(tempChatId);
            _seqCounters.Remove(targetId);

            var index = ReadIndex();
            if (index["chat_id_by_path"] is JsonObject map)
            {
                var drop = new List<string>();
                foreach (var pair in map)
                {
                    if (string.Equals(pair.Value?.GetValue<string>(), tempChatId, StringComparison.Ordinal)) drop.Add(pair.Key);
                }

                foreach (var key in drop) map.Remove(key);
                if (drop.Count > 0) WriteIndex(index);
            }
        }
    }

    /// <summary>会话清单（给 UI 用；当前面板还没做列表，先留能力）。</summary>
    public List<ChatMeta> ListChats()
    {
        var list = new List<ChatMeta>();
        if (!Directory.Exists(_chatsDir)) return list;

        foreach (var file in Directory.GetFiles(_chatsDir, "*.jsonl"))
        {
            try
            {
                var info = new FileInfo(file);
                var turns = Load(Path.GetFileNameWithoutExtension(file), 1);
                list.Add(new ChatMeta(
                    Path.GetFileNameWithoutExtension(file),
                    info.LastWriteTimeUtc.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture),
                    turns.Count > 0 ? turns[0].Content : null));
            }
            catch (Exception)
            {
                // 单个坏文件不影响整张清单
            }
        }

        return list;
    }

    /// <summary>
    /// 旧版 `chat-history*.json` 的一次性迁移：搬到 `unbound` 会话（不绑任何文档），
    /// 原文件改名 `.migrated`。**旧历史不会再自动显示在任何文档上**——
    /// 这正是这次要解决的问题；数据留着，随时能看回来。
    /// </summary>
    public bool MigrateLegacy(string legacyFile, string legacyTag)
    {
        if (!File.Exists(legacyFile)) return false;

        lock (_gate)
        {
            var chatId = "unbound-" + (string.IsNullOrEmpty(legacyTag) ? "excel" : legacyTag);
            var dest = ChatPath(chatId);

            try
            {
                if (!File.Exists(dest))
                {
                    var raw = File.ReadAllText(legacyFile, Encoding.UTF8);
                    if (JsonNode.Parse(raw) is JsonArray array && array.Count > 0)
                    {
                        Directory.CreateDirectory(_chatsDir);
                        var ts = File.GetLastWriteTimeUtc(legacyFile)
                            .ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture);

                        var sb = new StringBuilder();
                        var seq = 0;
                        foreach (var node in array)
                        {
                            var text = node?["content"]?.GetValue<string>();
                            if (string.IsNullOrWhiteSpace(text)) continue;

                            sb.Append(new JsonObject
                            {
                                ["seq"] = seq++,
                                ["ts"] = ts,
                                ["role"] = node?["role"]?.GetValue<string>() ?? "user",
                                ["text"] = text,
                            }.ToJsonString(CoreJson.Options)).Append('\n');
                        }

                        if (seq > 0) File.WriteAllText(dest, sb.ToString(), new UTF8Encoding(false));
                    }
                }

                File.Move(legacyFile, legacyFile + ".migrated");
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
    }

    /// <summary>按文件名列出所有会话文件（真机验收用：数文件、看内容）。</summary>
    public string[] ChatFiles() =>
        Directory.Exists(_chatsDir) ? Directory.GetFiles(_chatsDir, "*.jsonl") : Array.Empty<string>();

    private int NextSeq(string chatId)
    {
        if (_seqCounters.TryGetValue(chatId, out var cur))
        {
            var next = cur + 1;
            _seqCounters[chatId] = next;
            return next;
        }

        var max = -1;
        foreach (var turn in Load(chatId, DisplayTurns)) if (turn.Seq > max) max = turn.Seq;
        var start = max + 1;
        _seqCounters[chatId] = start;
        return start;
    }

    private static void AppendReSeq(string source, string target)
    {
        var max = -1;
        foreach (var line in File.ReadAllLines(target, Encoding.UTF8))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            try
            {
                if (JsonNode.Parse(line)?["seq"] is JsonValue v && v.TryGetValue<int>(out var seq) && seq > max) max = seq;
            }
            catch (Exception)
            {
                // 坏行跳过
            }
        }

        var sb = new StringBuilder();
        var next = max + 1;
        foreach (var line in File.ReadAllLines(source, Encoding.UTF8))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            try
            {
                if (JsonNode.Parse(line) is not JsonObject record) continue;
                record["seq"] = next++;
                sb.Append(record.ToJsonString(CoreJson.Options)).Append('\n');
            }
            catch (Exception)
            {
                // 坏行跳过
            }
        }

        if (sb.Length > 0)
        {
            var text = File.ReadAllText(target, Encoding.UTF8);
            var prefix = text.Length > 0 && !text.EndsWith("\n", StringComparison.Ordinal) ? "\n" : string.Empty;
            File.AppendAllText(target, prefix + sb, new UTF8Encoding(false));
        }

        File.Delete(source);
    }

    private static IEnumerable<string> LegacyKeys(string? pathOrName)
    {
        var raw = (pathOrName ?? string.Empty).Trim();
        if (raw.Length == 0) yield break;

        yield return raw;
        yield return raw.Normalize(NormalizationForm.FormC);
    }

    private JsonObject ReadIndex()
    {
        try
        {
            if (!File.Exists(_indexPath)) return new JsonObject { ["version"] = 1, ["chat_id_by_path"] = new JsonObject() };
            if (JsonNode.Parse(File.ReadAllText(_indexPath, Encoding.UTF8)) is JsonObject obj) return obj;
        }
        catch (Exception)
        {
            // 索引坏了就当空的：会话文件还在，hash 兜底还能找回来
        }

        return new JsonObject { ["version"] = 1, ["chat_id_by_path"] = new JsonObject() };
    }

    private void WriteIndex(JsonObject index)
    {
        try
        {
            Directory.CreateDirectory(_dataDir);
            var temp = _indexPath + ".tmp";
            File.WriteAllText(temp, index.ToJsonString(CoreJson.Options), new UTF8Encoding(false));
            if (File.Exists(_indexPath)) File.Delete(_indexPath);
            File.Move(temp, _indexPath);
        }
        catch (Exception)
        {
            // 写不进索引不影响当前会话（文件按 hash 命名，用不到索引也能读）
        }
    }
}

/// <summary>会话清单条目。</summary>
public sealed record ChatMeta(string ChatId, string UpdatedAt, string? FirstQuestion);
