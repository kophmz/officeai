using System.Linq;
using System.Text.Json.Nodes;
using OfficeAI.Core.Model;

namespace OfficeAI.Tests;

/// <summary>
/// 编辑队列（ADR-052）的护栏。测的是 **Core** 那一份——加载项跑的就是它。
/// 这里不碰 COM：书签的增删与失效判定在 WordEditQueue，由真机脚本用 COM 读回对账。
/// </summary>
public class EditQueueTests
{
    private static EditQueue Filled()
    {
        var queue = new EditQueue();
        Assert.Null(queue.Add("__aiq_1", "改成过去时", "2024 年营收稳步增长", 3, "2024 年营收稳步增长"));
        Assert.Null(queue.Add("__aiq_2", "扩写到 200 字", "第二章讲方法", 12, "第二章讲方法"));
        Assert.Null(queue.Add("__aiq_3", "表头加粗", "项目 数量 单位", 7, "项目 数量 单位"));
        return queue;
    }

    [Fact]
    public void 合并指令按段落号倒序()
    {
        var batch = Filled().Compose();
        Assert.Equal(3, batch.Count);
        Assert.Contains("第 12 段", batch.Prompt);
        Assert.True(batch.Prompt.IndexOf("第 12 段", System.StringComparison.Ordinal)
                    < batch.Prompt.IndexOf("第 7 段", System.StringComparison.Ordinal));
        Assert.True(batch.Prompt.IndexOf("第 7 段", System.StringComparison.Ordinal)
                    < batch.Prompt.IndexOf("第 3 段", System.StringComparison.Ordinal));
    }

    [Fact]
    public void 三条纪律都写进合并指令()
    {
        var prompt = Filled().Compose().Prompt;
        Assert.Contains("只改列出的目标", prompt);
        Assert.Contains("按段落号倒序落笔", prompt);
        Assert.Contains("改完简述", prompt);
        Assert.Contains("read_blocks", prompt);   // 落笔前重新读、核对摘录
        Assert.Contains("只有这一轮对话", prompt);
    }

    [Fact]
    public void 失效项不进指令但仍在队列里()
    {
        var queue = Filled();
        var middle = queue.Items.Single(i => i.Paragraph == 7);
        middle.Alive = false;
        middle.Text = middle.CapturedText;

        var batch = queue.Compose();
        Assert.Equal(2, batch.Count);
        Assert.Equal(2, queue.SendableCount);
        Assert.Equal(3, queue.Count);             // 不能静默丢，用户要看得见并自己删
        Assert.DoesNotContain("表头加粗", batch.Prompt);
        // 失效项照样回页面（alive=false），「原文已被删除」这句中文由页面 T 表出
        Assert.False(queue.ToJson()["items"]![2]!["alive"]!.GetValue<bool>());
        Assert.Equal("项目 数量 单位", queue.ToJson()["items"]![2]!["captured_text"]!.GetValue<string>());
    }

    [Fact]
    public void 锚点文字被删空也算失效()
    {
        var queue = Filled();
        var item = queue.Items.First();
        item.Text = "   ";
        Assert.False(item.Sendable);
        Assert.Equal(2, queue.Compose().Count);
    }

    [Fact]
    public void 原文摘录不超过160字()
    {
        var queue = new EditQueue();
        var longText = new string('甲', 400);
        Assert.Null(queue.Add("__aiq_1", "润色", longText, 1, longText));

        var prompt = queue.Compose().Prompt;
        // 纪律段里也有「核对原文摘录」几个字，必须锁定带引号的摘录行
        var line = prompt.Split('\n').First(l => l.Contains("原文摘录：\""));
        var quote = line.Split("原文摘录：\"")[1].Split("\"")[0];
        Assert.Equal(EditQueue.MaxQuoteChars + 1, quote.Length);   // 160 字 + 省略号
        Assert.EndsWith("…", quote);
    }

    [Fact]
    public void 上限10条且第十一条给理由不静默丢()
    {
        var queue = new EditQueue();
        for (var i = 0; i < EditQueue.MaxItems; i++)
            Assert.Null(queue.Add("__aiq_" + i, "改第 " + i + " 处", "原文 " + i, i + 1, "原文 " + i));

        var refused = queue.Add("__aiq_10", "再来一条", "原文", 11, "原文");
        Assert.NotNull(refused);
        Assert.Contains("最多攒 10 条", refused!);
        Assert.Equal(EditQueue.MaxItems, queue.Count);
    }

    [Fact]
    public void 指令超过500字要报错()
    {
        var queue = new EditQueue();
        var tooLong = new string('改', EditQueue.MaxInstructionChars + 1);
        var refused = queue.Add("__aiq_1", tooLong, "原文", 1, "原文");
        Assert.NotNull(refused);
        Assert.Contains("最多 500 字", refused!);
        Assert.Equal(0, queue.Count);
        Assert.NotNull(queue.Update(1, tooLong));   // 编辑已有条目也走同一条上限
    }

    [Fact]
    public void 空指令与空选区都不能入队()
    {
        var queue = new EditQueue();
        Assert.Contains("先写一句", queue.Add("__aiq_1", "   ", "原文", 1, "原文")!);
        Assert.Contains("还没选中文字", queue.Add("__aiq_1", "润色", "", 1, "")!);
        Assert.Equal(0, queue.Count);
    }

    [Fact]
    public void 单删不连坐且删错id不动队列()
    {
        var queue = Filled();
        Assert.False(queue.Remove(999));
        Assert.Equal(3, queue.Count);
        Assert.True(queue.Remove(2));
        Assert.Equal(2, queue.Count);
        Assert.DoesNotContain("扩写到 200 字", queue.Compose().Prompt);
    }

    [Fact]
    public void 改要求走同一份校验且能进合并指令()
    {
        var queue = Filled();
        Assert.Null(queue.Update(2, "改成主动语态"));
        Assert.Contains("改成主动语态", queue.Compose().Prompt);
        Assert.DoesNotContain("扩写到 200 字", queue.Compose().Prompt);
        Assert.Contains("这一条已经不在队列里了", queue.Update(99, "随便")!);
    }

    [Fact]
    public void 同段落按加入先后稳定排序()
    {
        var queue = new EditQueue();
        queue.Add("__aiq_1", "先加的", "原文", 5, "原文");
        queue.Add("__aiq_2", "后加的", "原文", 5, "原文");
        var prompt = queue.Compose().Prompt;
        Assert.True(prompt.IndexOf("先加的", System.StringComparison.Ordinal)
                    < prompt.IndexOf("后加的", System.StringComparison.Ordinal));
    }

    [Fact]
    public void 清空之后合成不了也发不出去()
    {
        var queue = Filled();
        queue.Clear();
        Assert.Equal(0, queue.Count);
        Assert.Equal(0, queue.Compose().Count);
        Assert.Equal(0, queue.SendableCount);
    }

    [Fact]
    public void 页面卡片与合并指令用同一份字段形状()
    {
        var queue = Filled();
        var state = (JsonObject)queue.ToJson();
        var first = (JsonObject)state["items"]![0]!;

        foreach (var key in new[] { "qid", "bookmark", "instruction", "captured_text", "text", "paragraph", "alive", "sendable" })
            Assert.True(first.ContainsKey(key), "缺字段 " + key);

        // 合并指令是**倒序**的，第一项未必是卡片第一项；按 qid 找同一条再比字段
        var sent = queue.Compose().Items
            .Select(node => (JsonObject)node!)
            .Single(node => node["qid"]!.GetValue<int>() == first["qid"]!.GetValue<int>());
        foreach (var key in new[] { "qid", "bookmark", "instruction", "paragraph", "alive", "sendable" })
            Assert.Equal(first[key]!.ToJsonString(), sent[key]!.ToJsonString());

        Assert.Equal(EditQueue.MaxItems, state["max"]!.GetValue<int>());
        Assert.Equal(3, state["sendable"]!.GetValue<int>());
    }
}
