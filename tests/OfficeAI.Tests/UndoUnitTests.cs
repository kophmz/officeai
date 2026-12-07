using System.Text.Json.Nodes;
using OfficeAI.Core;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// r2 §3 P1-附 / ADR-042 的防线：Word 宿主级撤销单元**只许有一份话术**。
///
/// 写批现在用 Application.UndoRecord 把整批包成一个自定义撤销单元，用户按一次
/// Ctrl+Z 就能连结构性改动一起退回。改的是宿主，journal / undo 工具 / op 契约都不动，
/// 但提示词、5 份 Word 指南、Journal.PlanWordUndo 的 skipped 原本各写了一份
/// 「只能用 Word 自己的 Ctrl+Z 逐动作退」——这正是「同一件事两处判据」的温床。
/// 全部收敛到 WordUndoUnit，这些断言保证旧口径不被悄悄加回来。
/// </summary>
public sealed class UndoUnitTests
{
    [Fact]
    public void Word提示词的撤销段来自真源且占位符已渲染()
    {
        var prompt = Prompts.SystemPromptWord;

        Assert.Contains(WordUndoUnit.PromptLine(), prompt);
        Assert.Contains(WordUndoUnit.DetailKey, prompt);
        Assert.Contains("Ctrl+Z", prompt);
        // 占位符没渲染 = 模型看到的是 {{WORD_UNDO}} 这种字面量
        Assert.DoesNotContain("{{WORD_UNDO}}", prompt);
    }

    [Fact]
    public void 旧口径不许回来_不再说只能用Word自己的CtrlZ逐动作退()
    {
        string[] forbidden =
        [
            "请用 Word 自己的 Ctrl+Z 退回去",
            "只能请用户用 Word 自己的 Ctrl+Z",
            "用 Word 自己的撤销（Ctrl+Z）退回去",
            "我们从不碰它的撤销栈",
        ];

        foreach (var phrase in forbidden)
        {
            Assert.DoesNotContain(phrase, Prompts.SystemPromptWord);
        }
    }

    [Fact]
    public void Word指南的撤销段都从真源渲染_格式指南不必带但也不许有旧口径()
    {
        var names = GuideCatalog.NamesFor(ToolHosts.Word);
        Assert.Equal(5, names.Count);

        // word_formatting 讲的是样式/字体/段落格式，这些 journal 本来就能撤，
        // 不需要撤销边界段；其余 4 份都涉及「撤不了」的改动，必须带真源话术。
        var withUndo = names.Where(n =>
            GuideCatalog.Load(new[] { n }, ToolHosts.Word, out _).Contains(WordUndoUnit.Message)).ToArray();
        Assert.Equal(4, withUndo.Length);

        foreach (var name in names)
        {
            var body = GuideCatalog.Load(new[] { name }, ToolHosts.Word, out var missing);
            Assert.Empty(missing);

            Assert.DoesNotContain(WordUndoUnit.GuideSlot, body);
            Assert.DoesNotContain("要退回去用 Word 自己的 Ctrl+Z", body);
            Assert.DoesNotContain("请用户用 Word 自己的 Ctrl+Z", body);
            if (withUndo.Contains(name)) Assert.Contains(WordUndoUnit.DetailKey, body);
        }
    }

    [Fact]
    public void Excel侧不许出现Word的撤销单元话术_宿主隔离()
    {
        Assert.DoesNotContain("Ctrl+Z", Prompts.SystemPrompt);
        Assert.DoesNotContain(WordUndoUnit.DetailKey, Prompts.SystemPrompt);
        Assert.DoesNotContain(WordUndoUnit.Message, Prompts.SystemPrompt);

        // Excel 指南里若误放 {{UNDO}}，Render 不会替换，模型会看到裸占位符
        foreach (var name in GuideCatalog.NamesFor(ToolHosts.Excel))
        {
            var body = GuideCatalog.Load(new[] { name }, ToolHosts.Excel, out _);
            Assert.DoesNotContain(WordUndoUnit.GuideSlot, body);
            Assert.DoesNotContain(WordUndoUnit.Message, body);
        }
    }

    [Fact]
    public void 线上真正发出的SystemPromptWordWith也带撤销真话()
    {
        Assert.Contains(WordUndoUnit.PromptLine(), Prompts.SystemPromptWordWith("当前文档：测试.docx"));
        Assert.Contains(WordUndoUnit.PromptLine(), Prompts.SystemPromptWordWith(null));
    }

    [Fact]
    public void Journal的结构性skipped从真源出_不再手写第二份()
    {
        var dir = Path.Combine(Path.GetTempPath(), "officeai-undo-unit-" + Guid.NewGuid().ToString("N"));
        try
        {
            var journal = new Journal(dir);
            var detail = new JsonObject
            {
                ["undo_records"] = new JsonArray
                {
                    new JsonObject
                    {
                        ["op"] = "insert_paragraph",
                        ["address"] = "p2",
                        ["before"] = new JsonObject(),
                    },
                },
            };

            Assert.Equal(1, journal.Append("task-undo-unit", "word_apply_ops", detail));

            var plan = journal.PlanUndo("task-undo-unit");
            Assert.Empty(plan.Ops);
            Assert.Contains(plan.Skipped, s => s.Contains(WordUndoUnit.SkippedHint()));
        }
        finally
        {
            if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void 真源常量自洽_名字字段名话术都非空且互相引用()
    {
        Assert.False(string.IsNullOrWhiteSpace(WordUndoUnit.RecordName));
        Assert.Equal("undo_unit", WordUndoUnit.DetailKey);
        Assert.Contains(WordUndoUnit.DetailKey, WordUndoUnit.PromptLine());
        Assert.Contains(WordUndoUnit.Message, WordUndoUnit.GuideLine());
        Assert.Contains("Ctrl+Z", WordUndoUnit.SkippedHint());

        // 宿主撤销批号（ADR-050）：字段名要出现在模型看到的话里，否则模型不知道该把它传回 undo
        Assert.Contains(WordUndoUnit.HostIdKey, WordUndoUnit.Message);
        Assert.Contains(WordUndoUnit.HostIdKey, WordUndoUnit.SkippedHint());
        Assert.True(WordUndoUnit.IsHostId(WordUndoUnit.NewHostId()));
        Assert.False(WordUndoUnit.IsHostId("word-20261111-120000:1"));
        Assert.False(WordUndoUnit.IsHostId(null));
        // 批号必须唯一：撞号会让面板的撤销按钮退错批
        Assert.NotEqual(WordUndoUnit.NewHostId(), WordUndoUnit.NewHostId());
    }
}
