using System.ComponentModel;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-034 的防线：**目录、op 名、字段名只定义一次**。
///
/// 之前 `GuideCatalog.Catalog` / `load_guide` 的 description / Excel 提示词 8 个 bullet /
/// Word 提示词手写的 op 名单，四处各写一遍；op 名字更是在契约词表、ExcelOps.Implemented、
/// OpItem.Op 的 Description、8 份指南 md 里各写一遍。加一个 op 漏改一处就是
/// 「模型看得到、工具不认」——项目在这个模式上栽过三次（ADR-026 / 030 / 032）。
/// 这些断言保证违规必须是**显式改动**，不能是悄悄漏改。
/// </summary>
public sealed class GuideSourceTests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    /// <summary>与 GuideCatalog 渲染表格时同一套转义，用来核对契约说明确实进了正文。</summary>
    private static string Escaped(string text) => text
        .Replace("|", "\\|")
        .Replace("\r", " ")
        .Replace("\n", " ")
        .Trim();

    [Fact]
    public void 提示词目录就是GuideCatalog生成的那一份()
    {
        var excelDirectory = GuideCatalog.Directory(ToolHosts.Excel);
        var wordDirectory = GuideCatalog.Directory(ToolHosts.Word);

        Assert.Contains(excelDirectory, Prompts.SystemPrompt);
        Assert.Contains(wordDirectory, Prompts.SystemPromptWord);
        Assert.DoesNotContain("{{", Prompts.SystemPrompt);
        Assert.DoesNotContain("{{", Prompts.SystemPromptWord);

        foreach (var guide in OpCatalog.GuidesFor(ToolHosts.Excel))
        {
            Assert.Contains("`" + guide.Name + "`", excelDirectory);
            Assert.Contains(guide.Summary, excelDirectory);
            // Word 提示词里不该出现 Excel 的指南名（宿主隔离，反向同理）
            Assert.DoesNotContain("`" + guide.Name + "`", Prompts.SystemPromptWord);
        }

        foreach (var guide in OpCatalog.GuidesFor(ToolHosts.Word))
        {
            Assert.Contains("`" + guide.Name + "`", wordDirectory);
            Assert.Contains(guide.Summary, wordDirectory);
            Assert.DoesNotContain("`" + guide.Name + "`", Prompts.SystemPrompt);
        }
    }

    [Fact]
    public void load_guide的描述由目录生成且发给模型的schema也是它()
    {
        var expected = GuideCatalog.ToolDescription();
        var descriptor = Registry.Find("load_guide");

        Assert.NotNull(descriptor);
        Assert.Equal(expected, descriptor!.Description);
        Assert.Equal(ToolHosts.Any, descriptor.Host);

        foreach (var guide in OpCatalog.Guides) Assert.Contains(guide.Name, expected);

        // 单测走 Find 全绿、线上发 schema 走别的路径这种坑，ADR-030 后记撞过一次
        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            var schema = Registry.BuildFunctionSchemas(host: host);
            var function = schema.Single(n => n!["function"]!["name"]!.GetValue<string>() == "load_guide");
            Assert.Equal(expected, function!["function"]!["description"]!.GetValue<string>());
        }
    }

    [Fact]
    public void 每份指南都能渲染出契约生成的op表与字段表()
    {
        Assert.Equal(8, OpCatalog.GuidesFor(ToolHosts.Excel).Count);
        Assert.Equal(5, OpCatalog.GuidesFor(ToolHosts.Word).Count);

        foreach (var guide in OpCatalog.Guides)
        {
            var body = GuideCatalog.Load([guide.Name], guide.Host, out var missing);

            Assert.Empty(missing);
            Assert.True(body.Length > 300, guide.Name + " 正文太短");
            Assert.DoesNotContain("{{OPS}}", body);
            Assert.DoesNotContain("{{FIELDS}}", body);
            Assert.Contains("# 指南：" + guide.Name, body);

            foreach (var spec in OpCatalog.ForGuide(guide.Host, guide.Name))
            {
                Assert.Contains("`" + spec.Name + "`", body);
                Assert.Contains(spec.Note, body);
            }

            var schemaProps = (JsonObject)ToolRegistry.BuildParametersSchema(guide.OpRecord)["properties"]!;
            foreach (var field in guide.Fields)
            {
                // Fields 必须用 nameof(OpItem.Xxx) 填：写成 snake_case 字面量就是第二份字段名，
                // GetProperty 找不到，这条会红
                var prop = guide.OpRecord.GetProperty(field, BindingFlags.Public | BindingFlags.Instance);
                Assert.NotNull(prop);

                var snake = JsonNamingPolicy.SnakeCaseLower.ConvertName(field);
                Assert.True(schemaProps.ContainsKey(snake),
                    $"{guide.Name}: {snake} 不在 {guide.OpRecord.Name} 的 schema 里");
                Assert.Contains("`" + snake + "`", body);

                var description = prop!.GetCustomAttribute<DescriptionAttribute>()?.Description;
                if (!string.IsNullOrEmpty(description))
                {
                    // 说明也来自契约 [Description]，不是指南里另写一份。
                    // 镜像渲染时的表格转义（竖线会撑破 markdown）——这里只是验证口径，不是另一份定义
                    Assert.Contains(Escaped(description!.Split('。')[0]), body);
                }
            }
        }
    }

    [Fact]
    public void 改契约字段名时字段表会跟着变()
    {
        // 直接验证"生成"而不是"碰巧一致"：拿一条真实字段的 [Description] 改出探针文本，
        // 断言字段表里的那一行同时带 snake_case 名、类型和契约说明。
        var prop = typeof(WordOpItem).GetProperty(nameof(WordOpItem.StyleBuiltIn))!;
        var description = prop.GetCustomAttribute<DescriptionAttribute>()!.Description!;
        var body = GuideCatalog.Load(["word_formatting"], ToolHosts.Word, out var missing);

        Assert.Empty(missing);
        Assert.Contains("`style_built_in` | string | " + Escaped(description.Split('。')[0]), body);
        Assert.Contains("`font` | object |", body);
        Assert.Contains("`paragraphs` | array |", body);
    }

    [Fact]
    public void 跨宿主加载指南一律被拒()
    {
        var excel = GuideCatalog.Load(["word_writing"], ToolHosts.Excel, out var missingExcel);
        Assert.Empty(excel);
        Assert.Equal(new[] { "word_writing" }, missingExcel.ToArray());

        var word = GuideCatalog.Load(["writing"], ToolHosts.Word, out var missingWord);
        Assert.Empty(word);
        Assert.Equal(new[] { "writing" }, missingWord.ToArray());

        // 两个宿主都要能看见 load_guide，未知宿主仍然零工具
        Assert.Contains("load_guide", Registry.ForHost(ToolHosts.Excel).Select(d => d.Name));
        Assert.Contains("load_guide", Registry.ForHost(ToolHosts.Word).Select(d => d.Name));
        Assert.DoesNotContain("load_guide", Registry.ForHost("powerpoint").Select(d => d.Name));
    }

    [Fact]
    public void op名只从OpCatalog取_契约描述也不许漏()
    {
        // 数字是「防不小心删掉 op」的锚点，不是第二份清单：op 名本身只在 OpCatalog 定义。
        // 加 op 时这里会红，提醒同步 Description 里的名单（下面 foreach 会指出漏了哪个）。
        Assert.Equal(53, OpCatalog.Excel.Count);
        Assert.Equal(29, OpCatalog.Word.Count);
        Assert.Equal(27, OpCatalog.Visible(ToolHosts.Word).Count);

        var opDescription = typeof(OpItem).GetProperty(nameof(OpItem.Op))!
            .GetCustomAttribute<DescriptionAttribute>()!.Description!;
        foreach (var spec in OpCatalog.Excel) Assert.Contains(spec.Name, opDescription);

        var wordDescription = typeof(WordOpItem).GetProperty(nameof(WordOpItem.Op))!
            .GetCustomAttribute<DescriptionAttribute>()!.Description!;
        foreach (var spec in OpCatalog.Visible(ToolHosts.Word)) Assert.Contains(spec.Name, wordDescription);

        // 每个 op 的归属指南必须真实存在，且宿主一致
        foreach (var pair in new[] { (ToolHosts.Excel, OpCatalog.Excel), (ToolHosts.Word, OpCatalog.Word) })
        {
            foreach (var spec in pair.Item2)
            {
                var guide = OpCatalog.FindGuide(spec.Guide, pair.Item1);
                Assert.NotNull(guide);
                Assert.Equal(pair.Item1, guide!.Host);
            }
        }
    }

    [Fact]
    public void Word提示词的可用op来自契约词表()
    {
        var line = Prompts.WordOpsLine();
        Assert.Contains(line, Prompts.SystemPromptWord);

        foreach (var name in WordApplyOpsArgs.VisibleOps) Assert.Contains(name, line);
        foreach (var spec in OpCatalog.Word.Where(o => o.Internal))
        {
            Assert.DoesNotContain(spec.Name, line);
        }
    }
}
