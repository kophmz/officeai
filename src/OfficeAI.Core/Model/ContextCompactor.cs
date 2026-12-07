using System.Text;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Core.Model;

/// <summary>
/// 历史压缩。存在的理由：会话按文档存（ADR-048），一篇文档的对话可以很长，
/// 而每次模型往返都要把整段历史重发一遍——不压缩就会在某个长度上突然变贵、变慢，
/// 或者干脆被端点 400（超出上下文窗口）。
///
/// 三条约束都是踩过的，别改：
/// 1. **只在 user 边界切**。assistant(tool_calls) 和它后面的 tool 结果必须成对出现，
///    从中间切开下一轮直接 400（所以要 restore() 补孤儿 tool_call）。
/// 2. **旧段换成一条摘要，不是逐条删**。逐条删会让模型失去「这件事已经确认过」的记忆，
///    然后回头把做过的事再做一遍——比不压更费钱。
/// 3. **摘要失败不影响主流程**。压缩是优化不是功能，摘要调用挂了就退回机械摘要。
/// </summary>
public static class ContextCompactor
{
    /// <summary>超过这个体积才压。128KB ≈ 4.3 万字中文，正常会话远到不了。</summary>
    public const int TriggerBytes = 128 * 1024;

    /// <summary>最近这段原样保留。留太少会把"刚才说过的话"也压掉，模型立刻答非所问。</summary>
    public const int KeepBytes = 40 * 1024;

    /// <summary>摘要自身的字符上限。太长等于换了个地方占空间。</summary>
    public const int SummaryMaxChars = 800;

    /// <summary>摘要消息的前缀。必须一眼看出这不是用户原话，否则模型会当成新指令执行。</summary>
    public const string SummaryPrefix = "[此前对话摘要｜系统压缩生成，不是用户原话]";

    /// <summary>机械摘要的前缀（摘要调用失败时用），和正常摘要区分开，便于排查。</summary>
    public const string MechanicalPrefix = "[此前对话摘要｜摘要生成失败，以下为机械压缩]";

    /// <summary>给摘要模型的指令。要求"只写事实"是因为模型很爱在这里写"用户希望…"的客套总结。</summary>
    public const string Instruction =
        "下面是一段 Office 助手与用户的对话记录。请用不超过 400 字的中文要点总结它，"
        + "只写事实、不要推测、不要客套。必须覆盖：\n"
        + "1) 用户最终要达成什么；\n"
        + "2) 已经确认过的事实与数据（保留具体数值、区域地址、段落号）；\n"
        + "3) 已经真正做过的改动；\n"
        + "4) 还没解决的问题。\n"
        + "不要复述对话过程，不要写「用户说」这类话。";

    /// <summary>压缩结果。调用方靠 <see cref="Compacted"/> 决定要不要打日志。</summary>
    public sealed record Result(
        IReadOnlyList<ChatMessage> Messages,
        bool Compacted,
        int FoldedCount,
        long BeforeBytes);

    /// <summary>一条消息在线上会占多少字节（UTF-8）。图按 data URL 长度算，与实际传输同量级。</summary>
    public static int ByteSize(ChatMessage message)
    {
        var total = 0;
        if (message.Content is { Length: > 0 } content) total += Encoding.UTF8.GetByteCount(content);
        if (message.Parts is { Count: > 0 } parts)
        {
            foreach (var part in parts)
            {
                if (part.Text is { Length: > 0 } text) total += Encoding.UTF8.GetByteCount(text);
                if (part.ImageUrl is { Length: > 0 } url) total += url.Length;
            }
        }
        if (message.ToolCalls is { Count: > 0 } calls)
        {
            foreach (var call in calls) total += Encoding.UTF8.GetByteCount(call.ArgumentsJson);
        }
        return total;
    }

    public static long TotalBytes(IReadOnlyList<ChatMessage> messages)
    {
        long total = 0;
        for (var i = 0; i < messages.Count; i++) total += ByteSize(messages[i]);
        return total;
    }

    /// <summary>
    /// 找切点：从末尾往前累加到 <paramref name="keepBytes"/>，再前推到最近的 user 边界。
    /// 返回 1 表示"没有可压的旧段"（system 之后紧挨着就是最近段）。
    /// </summary>
    public static int FindCut(IReadOnlyList<ChatMessage> messages, int keepBytes)
    {
        if (messages.Count <= 2) return 1;

        long accumulated = 0;
        var i = messages.Count - 1;
        for (; i > 1; i--)
        {
            accumulated += ByteSize(messages[i]);
            if (accumulated >= keepBytes) break;
        }

        // 切点必须是 user：这样 assistant(tool_calls) 与 tool 结果永远在同一侧。
        while (i > 1 && messages[i].Role != ChatMessage.User) i--;
        return i;
    }

    /// <summary>
    /// 按需压缩。不触发时原样返回（同一个列表引用，调用方可用 ReferenceEquals 判断）。
    /// </summary>
    /// <param name="summarize">把一段对话文本压成摘要；返回 null 表示失败（会退回机械摘要）。</param>
    public static async Task<Result> CompactAsync(
        IReadOnlyList<ChatMessage> messages,
        Func<string, CancellationToken, Task<string?>> summarize,
        CancellationToken ct)
    {
        var before = TotalBytes(messages);
        if (before < TriggerBytes || messages.Count <= 2) return new Result(messages, false, 0, before);

        var cut = FindCut(messages, KeepBytes);
        if (cut <= 1) return new Result(messages, false, 0, before);

        // messages[0] 是 system 提示词，永远保留：宿主差异全在它里面（A1 vs 段落索引）。
        var head = messages[0];
        var folded = new List<ChatMessage>(cut - 1);
        for (var i = 1; i < cut; i++) folded.Add(messages[i]);
        var tail = new List<ChatMessage>(messages.Count - cut);
        for (var i = cut; i < messages.Count; i++) tail.Add(messages[i]);

        var summary = "";
        try
        {
            summary = (await summarize(Digest(folded), ct))?.Trim() ?? "";
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            // 摘要失败是优化失败，不是任务失败——继续用机械摘要，主流程不能被打断。
            summary = "";
        }

        var mechanical = false;
        if (summary.Length == 0)
        {
            summary = Mechanical(folded);
            mechanical = true;
        }
        else if (summary.Length > SummaryMaxChars)
        {
            summary = summary.Substring(0, SummaryMaxChars) + "…";
        }

        var result = new List<ChatMessage>(tail.Count + 2) { head };
        // 前缀要如实反映来源：机械压缩的文本和模型摘要的可信度不一样，排查时得分得清。
        var summaryText = (mechanical ? MechanicalPrefix : SummaryPrefix) + "\n" + summary;

        // 避免连续两条 user：有的端点（Anthropic）要求角色交替。
        // 只在后一条是纯文本 user 时合并；带图的消息不动它，宁可留两条 user。
        if (tail.Count > 0 && tail[0].Role == ChatMessage.User
            && tail[0].Parts is null && !string.IsNullOrWhiteSpace(tail[0].Content))
        {
            result.Add(ChatMessage.UserSays(summaryText + "\n\n" + tail[0].Content));
            tail.RemoveAt(0);
        }
        else
        {
            result.Add(ChatMessage.UserSays(summaryText));
        }

        result.AddRange(tail);
        return new Result(result, true, folded.Count, before);
    }

    /// <summary>把旧段拍平成"角色：正文"，供摘要模型读。单条截 400 字，整段截 12000 字符。</summary>
    private static string Digest(IReadOnlyList<ChatMessage> slice)
    {
        var builder = new StringBuilder();
        foreach (var message in slice)
        {
            var text = Flatten(message);
            if (text.Length == 0) continue;
            if (text.Length > 400) text = text.Substring(0, 400) + "…";
            builder.Append(Who(message.Role)).Append('：').AppendLine(text);
            if (builder.Length >= 12000)
            {
                builder.AppendLine("…（更早的内容已省略）");
                break;
            }
        }
        return builder.ToString();
    }

    /// <summary>机械摘要：摘要调用不可用时的兜底。宁可粗糙，也不能让历史凭空消失。</summary>
    private static string Mechanical(IReadOnlyList<ChatMessage> slice)
    {
        var users = 0;
        var assistants = 0;
        var tools = 0;
        string? firstAsk = null;
        foreach (var message in slice)
        {
            switch (message.Role)
            {
                case ChatMessage.User:
                    users++;
                    if (firstAsk is null && !string.IsNullOrWhiteSpace(message.Content)) firstAsk = message.Content;
                    break;
                case ChatMessage.Assistant: assistants++; break;
                case ChatMessage.Tool: tools++; break;
            }
        }

        var builder = new StringBuilder();
        builder.Append("共 ").Append(slice.Count).Append(" 条：用户 ").Append(users)
               .Append(" / 助手 ").Append(assistants).Append(" / 工具结果 ").Append(tools).Append("。");
        if (firstAsk is not null)
        {
            var head = firstAsk.Length > 160 ? firstAsk.Substring(0, 160) + "…" : firstAsk;
            builder.Append("最早的用户要求：").Append(head.Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' '));
        }
        return builder.ToString();
    }

    private static string Flatten(ChatMessage message)
    {
        if (message.Parts is { Count: > 0 } parts)
        {
            var texts = parts.Where(p => p.Type == "text" && !string.IsNullOrEmpty(p.Text)).Select(p => p.Text!);
            var images = parts.Count(p => p.Type == "image_url");
            var joined = string.Join(" ", texts);
            return images > 0 ? joined + $"（含 {images} 张图片）" : joined;
        }
        if (!string.IsNullOrEmpty(message.Content)) return message.Content!;
        if (message.ToolCalls is { Count: > 0 } calls) return "调用工具 " + string.Join("、", calls.Select(c => c.Name));
        return "";
    }

    private static string Who(string role) => role switch
    {
        ChatMessage.User => "用户",
        ChatMessage.Assistant => "助手",
        ChatMessage.Tool => "工具结果",
        ChatMessage.System => "系统",
        _ => role,
    };
}
