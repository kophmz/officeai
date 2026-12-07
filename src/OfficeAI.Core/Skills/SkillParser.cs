using System.Text;

namespace OfficeAI.Core.Skills;

/// <summary>
/// 读 `SKILL.md`——和 Claude Code 同一套格式：
///
/// <code>
/// ---
/// name: 月度对账
/// description: 把两个月的台账按单号比对，列出差异
/// ---
/// 正文：给模型看的指令
/// </code>
///
/// **为什么要兼容两种格式**：现有 <c>users/skills/*.md</c> 是"第一行当标题、其余当指令"，
/// 那是我们自己定的土规矩。既要能收 SKILL.md（网上现成的技能包都是这个格式），
/// 又不能把用户已经写好的旧文件读坏——所以没有 front matter 就退回旧规矩。
///
/// **front matter 没闭合就整份拒绝**，不做"读一半"：半个技能看起来能用，实际少了约束，
/// 比读不出来更危险（用户以为装上了）。
/// </summary>
public static class SkillParser
{
    /// <summary>解析结果。<see cref="FromFrontmatter"/> 区分两种来源，便于日志里分辨。</summary>
    public sealed record Parsed(string Name, string Description, string Prompt, bool FromFrontmatter);

    /// <summary>
    /// 解析一份技能文件。返回 null 只表示"这份文件没法用"（空的、或者 front matter 没闭合）。
    /// </summary>
    public static Parsed? Parse(string? source)
    {
        if (source is null) return null;

        // BOM 会让第一行变成 "\uFEFF---"，正则锚点就对不上
        var text = source.TrimStart('\uFEFF').Replace("\r\n", "\n").Replace('\r', '\n');
        if (text.Trim().Length == 0) return null;

        if (text.StartsWith("---", StringComparison.Ordinal) && IsFenceLine(text, 0))
        {
            var close = FindClosingFence(text);

            // 有开头没结尾：整份拒绝，不猜正文从哪开始
            if (close < 0) return null;

            var yaml = text.Substring(text.IndexOf('\n') + 1, close - text.IndexOf('\n') - 1);
            var body = text.Substring(close);

            // 跳过闭合的 --- 那一行
            var bodyStart = body.IndexOf('\n');
            body = bodyStart < 0 ? string.Empty : body.Substring(bodyStart + 1);

            var name = ReadKey(yaml, "name");
            var description = ReadKey(yaml, "description");

            var cleanBody = body.Trim();

            // name 缺失就用正文第一行兜底：技能列表里总得有个东西显示
            if (string.IsNullOrWhiteSpace(name)) name = FirstLineAsTitle(cleanBody);

            return new Parsed(
                name!.Trim(),
                (description ?? string.Empty).Trim(),
                cleanBody,
                true);
        }

        return ParseLegacy(text);
    }

    /// <summary>旧格式：第一行（去掉 #）当名字，其余当指令。</summary>
    private static Parsed ParseLegacy(string text)
    {
        var trimmed = text.Trim();
        var newline = trimmed.IndexOf('\n');

        var head = newline < 0 ? trimmed : trimmed.Substring(0, newline);
        var body = newline < 0 ? string.Empty : trimmed.Substring(newline + 1).Trim();

        var title = head.Trim().TrimStart('#').Trim();

        // 第一行太长说明它不是标题而是正文（有人直接把一段话存成 md）——
        // 这时候整段都是指令，名字留给调用方用文件名兜底
        if (title.Length > 40)
        {
            return new Parsed(string.Empty, string.Empty, trimmed, false);
        }

        return new Parsed(title, string.Empty, body.Length > 0 ? body : title, false);
    }

    private static bool IsFenceLine(string text, int index)
    {
        if (index + 3 > text.Length) return false;

        // net472 没有 StartsWith(string, int, StringComparison)，用 Compare 定位比较
        if (string.Compare(text, index, "---", 0, 3, StringComparison.Ordinal) != 0) return false;

        // `---` 之后只能是空白，否则是 `--- 分隔线 ---` 那种正文
        for (var i = index + 3; i < text.Length; i++)
        {
            if (text[i] == '\n') return true;
            if (text[i] != ' ' && text[i] != '\t') return false;
        }

        return true;
    }

    /// <summary>找闭合的 <c>---</c> 行的位置（行首）。找不到返回 -1。</summary>
    private static int FindClosingFence(string text)
    {
        var index = text.IndexOf('\n');

        while (index >= 0 && index < text.Length - 1)
        {
            var lineStart = index + 1;

            if (IsFenceLine(text, lineStart)) return lineStart;

            index = text.IndexOf('\n', lineStart);
        }

        return -1;
    }

    /// <summary>
    /// 取一个顶层 key 的值。只认第一个冒号、值取到行尾——
    /// 手写 YAML 解析器不值得拥有，这里也只需要 name / description 两个键。
    /// </summary>
    private static string? ReadKey(string yaml, string key)
    {
        var lines = yaml.Split('\n');

        foreach (var line in lines)
        {
            // 缩进行是上一个键的续行，不是新的顶层键
            if (line.Length == 0 || line[0] == ' ' || line[0] == '\t') continue;

            var colon = line.IndexOf(':');
            if (colon <= 0) continue;

            if (!string.Equals(line.Substring(0, colon).Trim(), key, StringComparison.OrdinalIgnoreCase)) continue;

            var value = line.Substring(colon + 1).Trim();

            // 去掉成对的引号
            if (value.Length >= 2
                && ((value[0] == '"' && value[value.Length - 1] == '"')
                    || (value[0] == '\'' && value[value.Length - 1] == '\'')))
            {
                value = value.Substring(1, value.Length - 2);
            }

            return value;
        }

        return null;
    }

    private static string FirstLineAsTitle(string body)
    {
        if (string.IsNullOrWhiteSpace(body)) return string.Empty;

        var newline = body.IndexOf('\n');
        var head = newline < 0 ? body : body.Substring(0, newline);

        // 标题行本身可能带 #，也可能是一整句话，截断到能用为止
        var title = head.Trim().TrimStart('#').Trim();
        return title.Length > 40 ? title.Substring(0, 40) + "…" : title;
    }

    /// <summary>
    /// 文件名 → 落盘用的 id。只留字母数字和连字符，避免路径穿越和非法字符。
    /// </summary>
    public static string Slug(string? name, string fallback)
    {
        var source = string.IsNullOrWhiteSpace(name) ? fallback : name!;
        var builder = new StringBuilder(source.Length);

        foreach (var ch in source)
        {
            if (char.IsLetterOrDigit(ch)) builder.Append(ch);
            else if (ch is ' ' or '-' or '_') builder.Append('-');
        }

        var slug = builder.ToString().Trim('-');

        // 全中文的名字 slug 之后还在（IsLetterOrDigit 认中文），但可能过长
        if (slug.Length == 0) slug = "skill-" + DateTime.Now.ToString("yyyyMMddHHmmss");
        if (slug.Length > 40) slug = slug.Substring(0, 40);

        return slug;
    }
}
