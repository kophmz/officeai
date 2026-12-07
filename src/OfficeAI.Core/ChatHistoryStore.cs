using System.Text;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;

namespace OfficeAI.Core;

/// <summary>
/// 对话记忆落盘（<c>users/chat-history.json</c>）。
///
/// **只存文字**：<c>tool_calls</c> 必须与 <c>tool</c> 消息严格配对，裁到半路会让模型 400。
/// 存一份"半截工具链"不但没用，还会在下次启动时把请求打成畸形。
///
/// 保留最近 <see cref="MaxTurns"/> 条：再长的历史只烧 token，不会让模型更懂"刚才那个格子"。
/// </summary>
public sealed class ChatHistoryStore
{
    public const int MaxTurns = 6;

    private readonly string _path;
    private readonly object _gate = new object();

    public ChatHistoryStore(string dataDir) : this(dataDir, "chat-history.json")
    {
    }

    /// <summary>
    /// 按文件名分开存：Excel 和 Word 的对话不该混在一起——
    /// 打开 Word 面板看到"上次我让你改的那张表"，只会让人以为它记错了宿主。
    /// </summary>
    public ChatHistoryStore(string dataDir, string fileName)
    {
        Directory.CreateDirectory(dataDir);
        _path = Path.Combine(dataDir, fileName);
    }

    public string FilePath => _path;

    public List<ChatTurn> Load()
    {
        lock (_gate)
        {
            var turns = new List<ChatTurn>();

            try
            {
                if (!File.Exists(_path)) return turns;
                if (JsonNode.Parse(File.ReadAllText(_path)) is not JsonArray array) return turns;

                foreach (var node in array)
                {
                    var content = node?["content"]?.GetValue<string>();
                    if (string.IsNullOrWhiteSpace(content)) continue;

                    turns.Add(new ChatTurn
                    {
                        // net472 引用程序集缺 [NotNullWhen]，?? 之后编译器仍认为可能为 null
                        Role = (node?["role"]?.GetValue<string>() ?? "user")!,
                        Content = content!,
                    });
                }
            }
            catch (Exception)
            {
                // 历史文件坏了就当没有：宁可少一轮上下文，也不要在启动时就炸
                return new List<ChatTurn>();
            }

            return turns;
        }
    }

    /// <summary>追加一轮（用户 + 助手），并裁到上限。</summary>
    public void Append(string user, string assistant)
    {
        var turns = Load();

        if (!string.IsNullOrWhiteSpace(user)) turns.Add(new ChatTurn { Role = "user", Content = user });
        if (!string.IsNullOrWhiteSpace(assistant)) turns.Add(new ChatTurn { Role = "assistant", Content = assistant });

        if (turns.Count > MaxTurns) turns = turns.GetRange(turns.Count - MaxTurns, MaxTurns);

        Save(turns);
    }

    public void Clear()
    {
        lock (_gate)
        {
            try
            {
                if (File.Exists(_path)) File.Delete(_path);
            }
            catch (Exception)
            {
                // 删不掉就算了，下次 Append 会覆盖
            }
        }
    }

    private void Save(List<ChatTurn> turns)
    {
        lock (_gate)
        {
            var array = new JsonArray();
            foreach (var turn in turns)
            {
                array.Add(new JsonObject { ["role"] = turn.Role, ["content"] = turn.Content });
            }

            // 先写临时文件再替换：中途断电不会留下半个 JSON，下次 Load 才不会把历史全丢
            var temp = _path + ".tmp";
            File.WriteAllText(temp, array.ToJsonString(CoreJson.Options), new UTF8Encoding(false));

            if (File.Exists(_path)) File.Delete(_path);
            File.Move(temp, _path);
        }
    }
}
