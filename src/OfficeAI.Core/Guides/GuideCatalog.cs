using System.Reflection;
using System.Text;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Core.Guides;

/// <summary>
/// 操作指南目录与正文。**系统提示词里只放"有哪几份、各自管什么"，正文按需取。**
///
/// 为什么必须拆：op 词表已经 53+12，字段定义、取值规则、常见错误、以及"该选哪个 op"
/// 的判断全塞进提示词会到 15k token/轮；而且每条都被压缩到只剩字段名，模型反而更容易选错。
///
/// ADR-034 之后这份类只做三件事：**host 分发、读文件、渲染**。
/// 目录（名字/说明/归属宿主）、op 表、字段组全在 <see cref="OpCatalog"/> 一处定义；
/// 字段说明直接反射契约 record 的 [Description]，指南正文里的 <c>{{OPS}}</c> /
/// <c>{{FIELDS}}</c> 标记在 Load 时替换成生成的表——改一个字段名，指南正文与
/// function schema 同一次编译就一起变，不再有"手写第二份"。
///
/// 两个来源，用户优先：
/// 1. <c>users/guides/&lt;name&gt;.md</c> —— 想改哪条规矩直接改文件，不用重编译；
/// 2. 程序内嵌的默认版本（本目录下的 md，资源名 <c>OfficeAI.Core.Guides.&lt;name&gt;.md</c>）。
/// </summary>
public static class GuideCatalog
{
    private const string OpsMarker = "{{OPS}}";
    private const string FieldsMarker = "{{FIELDS}}";
    // 撤销话术（ADR-042）与文末插表落点话术（ADR-044）的唯一真源都在 Contracts；
    // 指南只留占位符，别在 md 里手写第二份
    private const string UndoMarker = WordUndoUnit.GuideSlot;
    private const string TableAnchorMarker = WordTableAnchor.GuideSlot;
    // AA 收口的两段边界话术（ADR-047）：只给各自那一份 Word 指南替换
    private const string PageFieldMarker = WordHostBoundaries.PageFieldSlot;
    private const string ReviewScopeMarker = WordHostBoundaries.ReviewScopeSlot;

    /// <summary>目录。**唯一来源**是 OpCatalog.Guides，这里不留第二份列表。</summary>
    public static IReadOnlyList<GuideSpec> Catalog => OpCatalog.Guides;

    public static IReadOnlyList<string> NamesFor(string host) =>
        OpCatalog.GuidesFor(host).Select(g => g.Name).ToArray();

    /// <summary>给工具描述用的一句话目录（名字 + 说明）。</summary>
    public static string Summary(string host) =>
        string.Join("；", OpCatalog.GuidesFor(host).Select(g => g.Name + " " + g.Summary));

    /// <summary>
    /// 给 <c>load_guide</c> 的 description 用：两个宿主的清单都按 host 标清楚，
    /// 但**名字只从 OpCatalog 取**——attribute 只能写常量，动态清单由注册表在运行时覆盖。
    /// </summary>
    public static string ToolDescription() =>
        "加载操作指南（guides 传名字数组，一次最多 6 份）。op 的字段定义、该选哪个、常见错误都在指南里；"
        + "动手前先按当前宿主的目录取相关那份，凭记忆写字段名会被当未知字段拒收。可用："
        + string.Join("；", ToolHosts.Word + " → "
            + string.Join(" / ", OpCatalog.GuidesFor(ToolHosts.Word).Select(g => g.Name)))
        + "；" + ToolHosts.Excel + " → "
        + string.Join(" / ", OpCatalog.GuidesFor(ToolHosts.Excel).Select(g => g.Name))
        + "。跨宿主的名字会回 missing，别猜。";

    /// <summary>
    /// 系统提示词里的「先查指南」整段。改一份指南的说明，Excel/Word 两份提示词同时变。
    /// </summary>
    public static string Directory(string host)
    {
        var guides = OpCatalog.GuidesFor(host);
        var builder = new StringBuilder();

        builder.Append("## 先查指南，再动手\n\n");
        builder.Append("op 的字段定义和「该选哪个」的判据不在这个提示词里，在 ")
               .Append(guides.Count)
               .Append(" 份指南里。要做下面这些事之前，先调 **load_guide** 把相关的取进来（一次最多 6 份）：\n\n");

        foreach (var guide in guides)
        {
            builder.Append("- `").Append(guide.Name).Append("` —— ").Append(guide.Summary).Append('\n');
        }

        builder.Append("\n只读、只回答问题、")
               .Append(host == ToolHosts.Word ? "不改文档" : "不动表")
               .Append("时**不用**加载。\n");
        builder.Append("凭记忆写 op 字段名是最常见的失败原因——字段名写错会当未知字段拒收，白花一轮。\n");
        builder.Append("指南里的 op 表与字段速查表由契约 record 生成，和工具 schema 同源。\n\n");

        return builder.ToString();
    }

    /// <summary>
    /// 取若干份指南，拼成一段可直接塞进上下文的文本。
    /// 名字不属于这个宿主、或认不出的，放进 <paramref name="missing"/>，不抛异常——
    /// 模型拼错一个名字不该整轮失败。
    /// </summary>
    public static string Load(IEnumerable<string> names, string host, out List<string> missing)
    {
        missing = new List<string>();
        var builder = new StringBuilder();

        foreach (var raw in names)
        {
            var name = (raw ?? string.Empty).Trim().ToLowerInvariant();
            if (name.Length == 0) continue;

            var spec = OpCatalog.FindGuide(name, host);
            var body = spec is null ? null : Read(name, host);
            if (spec is null || body is null)
            {
                missing.Add(name);
                continue;
            }

            if (builder.Length > 0) builder.Append("\n\n---\n\n");
            builder.Append("# 指南：").Append(name).Append('\n').Append(Render(body.Trim(), spec));
        }

        return builder.ToString();
    }

    /// <summary>
    /// <c>load_guide</c> 的执行体。**Excel / Word 两个宿主共用这一份**：
    /// 指南正文放进 plan（模型读 plan），detail 里只留"哪几份没找到"。
    /// 正文再往 detail 里抄一份纯属浪费上下文。
    /// </summary>
    public static ToolEnvelope LoadForTool(IEnumerable<string> names, string host)
    {
        var text = Load(names, host, out var missing);
        var lines = new List<string>();

        if (missing.Count > 0)
        {
            lines.Add("没有这几份指南：" + string.Join(" / ", missing)
                + "。这个宿主可用：" + string.Join(" / ", NamesFor(host)));
        }

        if (text.Length > 0) lines.Add(text);

        if (lines.Count == 0)
        {
            return ToolEnvelope.Failure(
                ErrorCodes.InvalidArgs,
                "load_guide 没取到任何内容",
                "guides 传指南名数组，这个宿主可用：" + string.Join(" / ", NamesFor(host)));
        }

        var array = new JsonArray();
        foreach (var name in missing) array.Add(name);

        return ToolEnvelope.Success("load_guide", lines, new JsonObject { ["missing"] = array });
    }

    /// <summary>读一份指南：用户目录优先，回落内嵌默认。跨宿主或两份都没有就返回 null。</summary>
    public static string? Read(string name, string host)
    {
        var safe = Sanitize(name);
        if (OpCatalog.FindGuide(safe, host) is null) return null;

        try
        {
            var userFile = Path.Combine(AppPaths.DataDir, "guides", safe + ".md");
            if (File.Exists(userFile)) return File.ReadAllText(userFile);
        }
        catch (IOException)
        {
            // 用户文件读不了就用内置的，不因为一个权限问题让整轮失败
        }

        var assembly = typeof(GuideCatalog).GetTypeInfo().Assembly;
        var resource = "OfficeAI.Core.Guides." + safe + ".md";

        using var stream = assembly.GetManifestResourceStream(resource);
        if (stream is null) return null;

        using var reader = new StreamReader(stream, Encoding.UTF8);
        return reader.ReadToEnd();
    }

    // ── 从契约渲染 ────────────────────────────────────────────

    private static string Render(string body, GuideSpec spec)
    {
        // net472 的 string 没有 Contains/Replace 的 StringComparison 重载，别用
        if (body.IndexOf(OpsMarker, StringComparison.Ordinal) >= 0)
        {
            body = body.Replace(OpsMarker, RenderOps(spec));
        }

        if (body.IndexOf(FieldsMarker, StringComparison.Ordinal) >= 0)
        {
            body = body.Replace(FieldsMarker, RenderFields(spec));
        }

        // 只有 Word 指南才有这些能力；Excel 侧误放占位符会被测试抓到
        if (spec.Host == ToolHosts.Word && body.IndexOf(UndoMarker, StringComparison.Ordinal) >= 0)
        {
            body = body.Replace(UndoMarker, WordUndoUnit.GuideLine());
        }

        if (spec.Host == ToolHosts.Word && body.IndexOf(TableAnchorMarker, StringComparison.Ordinal) >= 0)
        {
            body = body.Replace(TableAnchorMarker, WordTableAnchor.GuideLine());
        }

        // 按指南名限定，不放进别的 Word 指南；误放了占位符会被 WordHostBoundaryTests 抓到
        if (spec.Host == ToolHosts.Word && spec.Name == "word_page"
            && body.IndexOf(PageFieldMarker, StringComparison.Ordinal) >= 0)
        {
            body = body.Replace(PageFieldMarker, WordHostBoundaries.PageFieldLine());
        }

        if (spec.Host == ToolHosts.Word && spec.Name == "word_review"
            && body.IndexOf(ReviewScopeMarker, StringComparison.Ordinal) >= 0)
        {
            body = body.Replace(ReviewScopeMarker, WordHostBoundaries.ReviewScopeLine());
        }

        return body;
    }

    /// <summary>op 表：名字与说明只从 OpCatalog 来。</summary>
    private static string RenderOps(GuideSpec spec)
    {
        var ops = OpCatalog.ForGuide(spec.Host, spec.Name);
        var builder = new StringBuilder();

        builder.Append("## 这份指南的 op（从 OpCatalog 生成）\n\n");
        builder.Append("| op | 说明 |\n|---|---|\n");
        foreach (var op in ops)
        {
            builder.Append("| `").Append(op.Name).Append("` | ").Append(Cell(op.Note)).Append(" |\n");
        }

        return builder.ToString().TrimEnd();
    }

    /// <summary>
    /// 字段速查表：字段名由 <c>nameof(OpItem.Xxx)</c> 强绑定，说明反射 [Description]。
    /// 契约改了字段名，这里与 schema 同一次编译一起变。
    /// </summary>
    private static string RenderFields(GuideSpec spec)
    {
        var builder = new StringBuilder();
        builder.Append("## 字段速查（从契约 record 生成）\n\n");
        builder.Append("| 字段 | 类型 | 契约说明 |\n|---|---|---|\n");

        // 字段名/类型/说明只有一份来源：ContractFields（失败信封的 usage.fields 也用它）
        foreach (var doc in ContractFields.Docs(spec))
        {
            builder.Append("| `").Append(doc.Name).Append("` | ")
                   .Append(doc.Type).Append(" | ")
                   .Append(Cell(doc.Description)).Append(" |\n");
        }

        return builder.ToString().TrimEnd();
    }

    /// <summary>表格单元格：竖线会撑破 markdown，换行会让行断掉。</summary>
    private static string Cell(string text) => text
        .Replace("|", "\\|")
        .Replace("\r", " ")
        .Replace("\n", " ")
        .Trim();

    /// <summary>只允许字母数字下划线：指南名会拼进文件路径，不能让它带 <c>../</c>。</summary>
    private static string Sanitize(string name)
    {
        var builder = new StringBuilder(name.Length);

        foreach (var ch in name)
        {
            if (char.IsLetterOrDigit(ch) || ch == '_' || ch == '-') builder.Append(char.ToLowerInvariant(ch));
        }

        return builder.ToString();
    }
}
