using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Tools;
using Xunit;

namespace OfficeAI.Tests;

/// <summary>
/// ADR-051：附件管道两个宿主共用 Core/Attachments 这一份。
///
/// 最要紧的一条是「chip 上的 × 必须真删」：页面把 chip 摘掉、模型还能从
/// 系统提示的附件清单里读到它，等于界面在骗人。所以 Remove / Context / 分页读
/// 都测**同一份落盘状态**，不测某个方法自称成功。
/// </summary>
public class AttachmentPipelineTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(), "officeai-attach-tests-" + Guid.NewGuid().ToString("N"));

    private Attachments NewStore() => new(_root);

    public void Dispose()
    {
        try { Directory.Delete(_root, true); }
        catch (Exception) { }
    }

    [Fact]
    public void 摘掉chip之后模型清单里也不许再有它()
    {
        var store = NewStore();
        var first = store.Save("季度数据.csv", "甲,乙,丙");
        var second = store.Save("说明.md", "这是一段说明");

        var before = store.Context();
        Assert.NotNull(before);
        Assert.Contains("季度数据.csv", before);
        Assert.Contains("说明.md", before);
        Assert.Contains("read_attachment", before);

        Assert.True(store.Remove(first.Id));
        var after = store.Context()!;
        Assert.DoesNotContain("季度数据.csv", after);
        Assert.Contains("说明.md", after);

        // 删的是落盘文件，不是只从内存清单里划掉：重新造一个 store 也不该看到它
        Assert.DoesNotContain(NewStore().Context()!, "季度数据.csv");
        Assert.Single(NewStore().List());
        Assert.Equal(second.Id, NewStore().List()[0].Id);

        store.Clear();
        Assert.Null(NewStore().Context());
    }

    [Fact]
    public void 单删不存在的id不能连坐删掉别的附件()
    {
        var store = NewStore();
        store.Save("留着.txt", "别删我");

        Assert.False(store.Remove("没有这个 id"));
        Assert.Single(store.List());
        Assert.Equal("留着.txt", store.List()[0].Name);
    }

    [Fact]
    public void 分页读的口径与回包plan一致()
    {
        var store = NewStore();
        var saved = store.Save("长文.txt", new string('甲', 30));

        var page1 = store.ReadForTool(new ReadAttachmentArgs
        {
            Attachment = saved.Id,
            Offset = 0,
            MaxChars = 12,
        });

        Assert.True(page1.Ok);
        Assert.Equal(12, page1.Detail!["returned_chars"]!.GetValue<int>());
        Assert.Equal(12, page1.Detail["next_offset"]!.GetValue<int>());
        Assert.True(page1.Detail["truncated"]!.GetValue<bool>());
        Assert.Contains("后面还有", string.Join("\n", page1.Plan ?? []));

        var page2 = store.ReadForTool(new ReadAttachmentArgs
        {
            Attachment = saved.Name, // 模型常直接抄文件名
            Offset = 12,
            MaxChars = 12,
        });
        Assert.True(page2.Ok);
        Assert.Equal(12, page2.Detail!["returned_chars"]!.GetValue<int>());

        var page3 = store.ReadForTool(new ReadAttachmentArgs
        {
            Attachment = saved.Id,
            Offset = 30,
        });
        Assert.True(page3.Ok);
        Assert.Contains("已到结尾", string.Join("\n", page3.Plan ?? []));

        var missing = store.ReadForTool(new ReadAttachmentArgs { Attachment = "不存在.csv" });
        Assert.False(missing.Ok);
        Assert.Contains("找不到附件", missing.Message);
    }

    [Fact]
    public void 页面chip与清单用同一份字段形状()
    {
        var store = NewStore();
        var saved = store.Save("a.txt", "abc");

        var array = store.ToJsonArray();
        Assert.Single(array);
        Assert.Equal(saved.Id, array[0]!["id"]!.GetValue<string>());
        Assert.Equal("a.txt", array[0]!["name"]!.GetValue<string>());
        Assert.Equal(3, array[0]!["chars"]!.GetValue<int>());
        Assert.Equal(saved.ToJson().ToJsonString(), array[0]!.ToJsonString());
    }

    [Fact]
    public void read_attachment两个宿主都看得见且工具清单只注册一次()
    {
        var registry = ToolRegistry.CreateDefault();

        Assert.Contains("read_attachment",
            registry.ForHost(ToolHosts.Excel).Select(d => d.Name));
        Assert.Contains("read_attachment",
            registry.ForHost(ToolHosts.Word).Select(d => d.Name));
        Assert.Equal(ToolHosts.Any, registry.Find("read_attachment")!.Host);
    }
}
