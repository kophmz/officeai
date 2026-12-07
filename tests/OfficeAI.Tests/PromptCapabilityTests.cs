using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-037 的防线：**提示词和工具描述不许承诺不存在的能力**。
///
/// 提示词第 7 条曾写「如果某个工具返回了渲染图，图会作为图片消息附在对话里」，
/// 但 Bridge 退役时 PDF→PNG 渲染器一并删除，全项目没有任何工具会写 detail.images——
/// 模型永远等不到那张图，还可能反过来声称「看过图」。r2 P0-5 给的三个选择里，
/// 用户选了「改真话」：不补能力、也不硬删半句，明说没有并给出替代路径。
/// 这些断言保证孤儿能力描述不能被悄悄加回来。
/// </summary>
public sealed class PromptCapabilityTests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    [Fact]
    public void 两份提示词都不许承诺渲染图能力()
    {
        // 旧承诺的原文与常见变体。少一个都不算「别留半句」。
        string[] forbidden =
        [
            "有图就看图",
            "图会作为图片消息附在对话里",
            "如果某个工具返回了渲染图",
            "看这屏",
            "先看图再下结论",
        ];

        foreach (var phrase in forbidden)
        {
            Assert.DoesNotContain(phrase, Prompts.SystemPrompt);
            Assert.DoesNotContain(phrase, Prompts.SystemPromptWord);
        }
    }

    [Fact]
    public void Excel提示词把没有看图能力写成真话并给替代路径()
    {
        var prompt = Prompts.SystemPrompt;

        Assert.Contains("没有看图能力", prompt);
        Assert.Contains("别等图", prompt);
        Assert.Contains("别声称", prompt);
        Assert.Contains("get_layout", prompt);
        Assert.Contains("check_workbook", prompt);
        Assert.Contains("export_pdf", prompt);
        Assert.Contains("文件路径", prompt);

        // 线上真正发出去的是 SystemPromptWith（带当前上下文），模板替换不能把这段吃掉
        Assert.Contains("没有看图能力", Prompts.SystemPromptWith("当前表：Sheet1"));
        Assert.Contains("get_layout", Prompts.SystemPromptWith(null));
    }

    [Fact]
    public void export_pdf发给模型的描述只承诺路径不承诺图片()
    {
        var descriptor = Registry.Find("export_pdf");
        Assert.NotNull(descriptor);

        var expected = descriptor!.Description;
        Assert.Contains("不返回图片", expected);
        Assert.Contains("data/exports", expected);
        Assert.DoesNotContain("桥的", expected);
        Assert.DoesNotContain("模型自己看图", expected);
        Assert.DoesNotContain("核对排版时用它", expected);

        // 单测走 Find 全绿、线上发 schema 走别的路径这种坑，ADR-030 后记撞过一次
        var schema = Registry.BuildFunctionSchemas(host: ToolHosts.Excel);
        var function = schema.Single(n => n!["function"]!["name"]!.GetValue<string>() == "export_pdf");
        Assert.Equal(expected, function!["function"]!["description"]!.GetValue<string>());
    }

    [Fact]
    public void 注册表里没有出图工具_真话才有事实依据()
    {
        // 这是「改真话」的事实底座。哪天真补了产图能力，这条会红，
        // 提醒必须同时改提示词第 7 条、export_pdf 描述与 ADR-037，不能只加一半。
        string[] imagingTools = ["render", "render_document", "export_png", "screenshot", "screen", "看这屏"];

        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            var names = Registry.ForHost(host).Select(d => d.Name).ToArray();
            foreach (var tool in imagingTools) Assert.DoesNotContain(tool, names);
        }
    }
}
