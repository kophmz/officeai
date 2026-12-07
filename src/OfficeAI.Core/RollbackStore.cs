using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;

namespace OfficeAI.Core;

/// <summary>
/// 一个**回退点**：这一轮 AI 改动落完之后，把「怎么退回去」的凭据记下来（ADR-054）。
///
/// 为什么不是整篇快照：Word COM 拿不到等价于 <c>getJSON()</c> 的东西（
/// ProseMirror，可以整篇替换）。硬抓「正文 + 每段格式」会漏掉表格、图片、域、页眉页脚，
/// 回写就是毁文档。所以这里只存**凭据**，退回动作交给宿主自己的能力：
/// <list type="bullet">
/// <item>Excel：journal 的 task_id，倒序快照回写（内容级，能退更早的轮次）；</item>
/// <item>Word：撤销单元数 + 全文指纹，<c>Document.Undo(n)</c> 一次退整轮。</item>
/// </list>
///
/// 只存凭据的代价是**必须有护栏**：凭据会过期。Word 侧的护栏是 <see cref="Digest"/>，
/// 见 <c>WordOps.HostRollback</c>。
/// </summary>
public sealed record RollbackPoint
{
    /// <summary>会话里第几个 assistant 消息（0 起）。面板靠它把按钮挂到对的气泡上。</summary>
    public required int Turn { get; init; }

    /// <summary>excel / word。两个宿主的退法完全不同，不许混用。</summary>
    public required string Host { get; init; }

    /// <summary>
    /// 可以交给 <c>undo</c> 工具的批号，按**写入顺序**排（退的时候倒着来）。
    /// Excel 是 journal 的 task_id；Word 是宿主撤销批号 <c>hu-…</c>。
    /// </summary>
    public List<string> Ids { get; init; } = [];

    /// <summary>Word 专用：这一轮一共落了几个撤销单元（= 要 <c>Undo(n)</c> 的 n）。</summary>
    public int Units { get; init; }

    /// <summary>
    /// Word 专用：这一轮结束时全文的指纹。退之前比对，**不一致就拒绝**——
    /// 中间混进用户的手工编辑时，按步数盲退会退掉用户的改动（探针实证），
    /// 而 <c>Undo(n)</c> 的 n 给多了会把文档清空（探针：<c>Undo(20)</c> 只剩一个空段）。
    /// </summary>
    public string? Digest { get; init; }

    public int Chars { get; init; }

    public int Paragraphs { get; init; }

    public string? Ts { get; init; }

    /// <summary>有没有东西可退。什么都没有的点不该挂按钮。</summary>
    public bool Reversible => Ids.Count > 0 || Units > 0;
}

/// <summary>
/// 回退点存储：<c>users/rollbacks/&lt;chatId&gt;.json</c>，一个会话一份，只留最近
/// <see cref="MaxPoints"/> 个。
///
/// 与 <see cref="ChatHistoryStore"/> 的区别：那份是给模型看的对话，这份是给**按钮**用的凭据，
/// 所以分开放——对话被清空/裁剪不该连累回退点，反过来也一样。
/// </summary>
public sealed class RollbackStore
{
    /// <summary>只留最近几个。凭据比快照轻得多，留 5 个足够，没有理由留更多。</summary>
    public const int MaxPoints = 5;

    private readonly string _dir;
    private readonly object _gate = new();

    public RollbackStore(string dataDir)
    {
        _dir = Path.Combine(dataDir, "rollbacks");
        Directory.CreateDirectory(_dir);
    }

    public string Dir => _dir;

    public string PathFor(string chatId) => Path.Combine(_dir, SafeId(chatId) + ".json");

    /// <summary>按会话读回退点，顺序是**由早到晚**（与对话顺序一致）。</summary>
    public List<RollbackPoint> List(string chatId)
    {
        lock (_gate)
        {
            return Load(chatId);
        }
    }

    /// <summary>某一条 assistant 消息对应的回退点；没有就 null。</summary>
    public RollbackPoint? For(string chatId, int turn)
    {
        lock (_gate)
        {
            foreach (var point in Load(chatId))
            {
                if (point.Turn == turn) return point;
            }

            return null;
        }
    }

    /// <summary>
    /// 记一个回退点。同一 turn 重复记就覆盖（重新生成会重跑同一轮）；
    /// 超出 <see cref="MaxPoints"/> 丢最早的。
    /// </summary>
    public void Append(string chatId, RollbackPoint point)
    {
        if (!point.Reversible) return;

        lock (_gate)
        {
            var points = Load(chatId);

            for (var i = points.Count - 1; i >= 0; i--)
            {
                if (points[i].Turn != point.Turn) continue;
                points.RemoveAt(i);
            }

            points.Add(point);

            while (points.Count > MaxPoints) points.RemoveAt(0);

            Save(chatId, points);
        }
    }

    /// <summary>
    /// 回滚之后调用：**这个点及之后全部作废**（回退点之后的未来分支作废）。
    /// 不退这一步的后果是再点一次会重复退，把文档退过头。
    /// </summary>
    public int DropFrom(string chatId, int turn)
    {
        lock (_gate)
        {
            var points = Load(chatId);
            var removed = points.RemoveAll(p => p.Turn >= turn);
            if (removed > 0) Save(chatId, points);
            return removed;
        }
    }

    public void Clear(string chatId)
    {
        lock (_gate)
        {
            try
            {
                var path = PathFor(chatId);
                if (File.Exists(path)) File.Delete(path);
            }
            catch (Exception)
            {
                // 删不掉不影响使用：下次 Append 会覆盖写
            }
        }
    }

    private List<RollbackPoint> Load(string chatId)
    {
        var path = PathFor(chatId);
        var points = new List<RollbackPoint>();

        if (!File.Exists(path)) return points;

        try
        {
            var text = File.ReadAllText(path, Encoding.UTF8);
            if (text.Length == 0) return points;

            if (JsonNode.Parse(text) is not JsonArray array) return points;

            foreach (var node in array)
            {
                if (node is not JsonObject row) continue;

                var ids = new List<string>();
                if (row["ids"] is JsonArray given)
                {
                    foreach (var id in given)
                    {
                        var value = id?.GetValue<string>();
                        if (!string.IsNullOrWhiteSpace(value)) ids.Add(value!);
                    }
                }

                points.Add(new RollbackPoint
                {
                    Turn = row["turn"]?.GetValue<int>() ?? 0,
                    Host = row["host"]?.GetValue<string>() ?? string.Empty,
                    Ids = ids,
                    Units = row["units"]?.GetValue<int>() ?? 0,
                    Digest = row["digest"]?.GetValue<string>(),
                    Chars = row["chars"]?.GetValue<int>() ?? 0,
                    Paragraphs = row["paragraphs"]?.GetValue<int>() ?? 0,
                    Ts = row["ts"]?.GetValue<string>(),
                });
            }
        }
        catch (Exception)
        {
            // 坏文件当空：按钮不显示，比按一个坏凭据乱退安全
        }

        points.Sort((a, b) => a.Turn.CompareTo(b.Turn));
        return points;
    }

    private void Save(string chatId, List<RollbackPoint> points)
    {
        var array = new JsonArray();
        foreach (var point in points)
        {
            var ids = new JsonArray();
            foreach (var id in point.Ids) ids.Add(id);

            array.Add(new JsonObject
            {
                ["turn"] = point.Turn,
                ["host"] = point.Host,
                ["ids"] = ids,
                ["units"] = point.Units,
                ["digest"] = point.Digest,
                ["chars"] = point.Chars,
                ["paragraphs"] = point.Paragraphs,
                ["ts"] = point.Ts,
            });
        }

        // 先写临时文件再替换：断电不会留下半个 JSON，下次读回来就不会把凭据全丢
        var path = PathFor(chatId);
        var temp = path + ".tmp";
        File.WriteAllText(temp, array.ToJsonString(CoreJson.Options), new UTF8Encoding(false));

        if (File.Exists(path)) File.Delete(path);
        File.Move(temp, path);
    }

    /// <summary>chatId 是哈希出来的十六进制，理论上安全；仍然挡一下路径分隔符。</summary>
    private static string SafeId(string chatId)
    {
        if (string.IsNullOrWhiteSpace(chatId)) return "unbound";

        var invalid = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(chatId.Length);
        foreach (var ch in chatId)
        {
            sb.Append(Array.IndexOf(invalid, ch) >= 0 ? '_' : ch);
        }

        return sb.ToString();
    }
}
