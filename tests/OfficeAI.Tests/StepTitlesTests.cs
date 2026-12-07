using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// 步骤行的中文标题 / 参数摘要 / 结果预览。
///
/// <para>
/// 这里测的不是排版好不好看，而是**"界面不出现英文工具名"这个承诺有没有守住**：
/// 用户点开步骤看到的是「读取范围 · Sheet1!A1:B2」，不是 `read_range`。
/// 新增工具忘了加条目，下面的第一条就会红。
/// </para>
/// </summary>
public sealed class StepTitlesTests
{
    private static bool HasChinese(string? text) =>
        !string.IsNullOrEmpty(text) && Regex.IsMatch(text, "[\u4e00-\u9fff]");

    /* ── 覆盖度：每个已注册工具都得有中文标题 ───────────── */

    [Fact]
    public void 每个已注册工具都有中文标题()
    {
        var registry = ToolRegistry.CreateDefault();
        var missing = new List<string>();

        foreach (var descriptor in registry.All)
        {
            var (title, _) = StepTitles.Describe(descriptor.Name, "{}");

            // 兜底是「调用工具 xxx」——那说明这个工具漏加了条目
            if (!HasChinese(title) || title.StartsWith("调用工具", StringComparison.Ordinal))
            {
                missing.Add(descriptor.Name);
            }
        }

        Assert.True(missing.Count == 0, "这些工具还没中文标题：" + string.Join(" / ", missing));
    }

    [Fact]
    public void 两个宿主的工具都有中文标题且不串词()
    {
        var registry = ToolRegistry.CreateDefault();

        // Excel 侧不该出现 Word 的词，Word 侧不该出现 A1 寻址的词
        foreach (var descriptor in registry.ForHost(ToolHosts.Excel))
        {
            var (title, _) = StepTitles.Describe(descriptor.Name, "{}");
            Assert.DoesNotContain("文档", title);
            Assert.DoesNotContain("段落", title);
        }

        foreach (var descriptor in registry.ForHost(ToolHosts.Word))
        {
            var (title, _) = StepTitles.Describe(descriptor.Name, "{}");
            Assert.DoesNotContain("工作表", title);
            Assert.DoesNotContain("工作簿", title);
        }
    }

    /* ── 参数摘要 ─────────────────────────────────────── */

    [Fact]
    public void 读范围拼成sheet加地址()
    {
        var (title, args) = StepTitles.Describe("read_range", """{"sheet":"Sheet1","address":"A1:B2"}""");

        Assert.Equal("读取范围", title);
        Assert.Equal("Sheet1!A1:B2", args);
    }

    [Fact]
    public void 只有地址或只有表名时也能读人话()
    {
        Assert.Equal("A1:B2", StepTitles.Describe("read_range", """{"address":"A1:B2"}""").Args);
        Assert.Equal("Sheet1", StepTitles.Describe("read_used_range", """{"sheet":"Sheet1"}""").Args);

        // 什么都没给：摘要留空，界面只显示标题（不能显示一个孤零零的 "!"）
        Assert.Equal(string.Empty, StepTitles.Describe("read_range", "{}").Args);
    }

    [Fact]
    public void 预演和真改是两句话()
    {
        var dry = StepTitles.Describe("apply_ops", """{"ops":[{},{}],"dry_run":true}""");
        var real = StepTitles.Describe("apply_ops", """{"ops":[{},{}],"dry_run":false}""");

        Assert.Equal("预演改动", dry.Title);
        Assert.Equal("修改表格", real.Title);
        Assert.Equal("2 条操作", dry.Args);
    }

    [Fact]
    public void 查找带引号_指南用顿号连接()
    {
        Assert.Equal("「合计」", StepTitles.Describe("find_cells", """{"query":"合计"}""").Args);

        var guides = StepTitles.Describe("load_guide", """{"guides":["格式","公式"]}""").Args;
        Assert.Equal("格式、公式", guides);
    }

    [Fact]
    public void 坏参数不抛_标题照旧()
    {
        // 被截断的 JSON 是常态（断流重试那条链上刚见过），不该让整行步骤消失
        var (title, args) = StepTitles.Describe("read_range", """{"sheet":"Sheet1","addre""");

        Assert.Equal("读取范围", title);
        Assert.Equal(string.Empty, args);
    }

    [Fact]
    public void 认不出的工具给中文兜底不露英文名()
    {
        var (title, args) = StepTitles.Describe("no_such_tool", "{}");

        Assert.Equal("调用工具 no_such_tool", title);
        Assert.Equal(string.Empty, args);
    }

    /* ── 结果预览 ─────────────────────────────────────── */

    [Fact]
    public void 成功侧先给人话再给细节()
    {
        var envelope = ToolEnvelope.Success(
            "read_range",
            ["B2:D10 ← 9 个值"],
            new JsonObject { ["rows"] = 3 });

        var text = StepTitles.Output(envelope);

        Assert.StartsWith("B2:D10 ← 9 个值", text, StringComparison.Ordinal);
        Assert.Contains("\"rows\": 3", text, StringComparison.Ordinal);
    }

    [Fact]
    public void 失败侧先说失败了什么再说怎么办()
    {
        var envelope = ToolEnvelope.Failure(
            ErrorCodes.InvalidArgs,
            "read_range 不认识这些字段：shet",
            "合法字段：sheet, address");

        var text = StepTitles.Output(envelope);

        Assert.StartsWith("失败：read_range 不认识这些字段：shet", text, StringComparison.Ordinal);
        Assert.Contains("建议：合法字段：sheet, address", text, StringComparison.Ordinal);
    }

    [Fact]
    public void 既没message也没code时不显示空白()
    {
        var envelope = new ToolEnvelope { Ok = false };

        Assert.Equal("失败：未知错误", StepTitles.Output(envelope));
    }

    [Fact]
    public void 超长结果截断并说明总长()
    {
        var envelope = ToolEnvelope.Success(
            "read_range",
            null,
            new JsonObject { ["big"] = new string('x', 200) });

        var text = StepTitles.Output(envelope, maxChars: 50);

        // 缩进后的 JSON 用 Environment.NewLine，这里不认死 CRLF / LF
        Assert.StartsWith("{", text, StringComparison.Ordinal);
        Assert.Contains("\"big\"", text, StringComparison.Ordinal);
        Assert.Contains("已截断，共 ", text, StringComparison.Ordinal);

        // 正文被切在 50 个字，剩下的 x 不该还在
        Assert.DoesNotContain(new string('x', 100), text, StringComparison.Ordinal);
    }

    [Fact]
    public void 空detail不留下多余空行()
    {
        var envelope = ToolEnvelope.Success("list_sheets", null, new JsonObject());

        Assert.Equal(string.Empty, StepTitles.Output(envelope));
    }
}
