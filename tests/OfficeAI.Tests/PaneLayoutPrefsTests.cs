using System.Text.Json.Nodes;
using OfficeAI.Core.Pane;

namespace OfficeAI.Tests;

/// <summary>
/// 面板布局偏好（ADR-064）：<c>users/pane-layout.json</c> 的两个键
/// —— 停靠侧 <c>side</c> 与启动行为 <c>auto_open</c> —— 的解析与合并。
///
/// **为什么钉这段**：两个键住在同一个文件里，而写侧是"读-改-写"。
/// 整份重写（旧实现）会在加第二个键之后把对方的设置悄悄抹掉：
/// 表现是"我把面板拖到左边，重启又回右边"或者"我开了自动打开，重启还是不弹"，
/// 两种都不报错、只能靠人反复试。合并规则必须由测试挡住。
///
/// 只测纯函数，不碰真实 <c>users/</c>：路径来自 <see cref="AppPaths.DataDir"/>，
/// 在测试进程里会指向仓库的真实目录，写一下就是污染用户配置。
/// </summary>
public sealed class PaneLayoutPrefsTests
{
    [Fact]
    public void 没有配置文件时_右侧且启动不弹()
    {
        var layout = PaneSupport.ParseLayout(null);

        Assert.Equal("right", layout.Side);
        Assert.False(layout.AutoOpen);
    }

    [Fact]
    public void 老配置只有side时_升级后落到不弹()
    {
        // 这是升级前用户盘上的真实形状：只有 side 一个键
        var layout = PaneSupport.ParseLayout(new JsonObject { ["side"] = "left" });

        Assert.Equal("left", layout.Side);
        Assert.False(layout.AutoOpen);
    }

    [Fact]
    public void 显式开了才弹()
    {
        var layout = PaneSupport.ParseLayout(new JsonObject
        {
            ["side"] = "right",
            ["auto_open"] = true,
        });

        Assert.True(layout.AutoOpen);
    }

    [Fact]
    public void 改启动行为时保留停靠侧()
    {
        var before = new JsonObject { ["side"] = "left" };

        var after = PaneSupport.MergeLayout(before, autoOpen: true);

        Assert.True(after["auto_open"]!.GetValue<bool>());
        Assert.Equal("left", after["side"]!.GetValue<string>());
        // 不能就地改：调用方可能还拿着旧对象做对比
        Assert.Null(before["auto_open"]);
    }

    [Fact]
    public void 改停靠侧时保留启动行为()
    {
        var before = new JsonObject { ["auto_open"] = true };

        var after = PaneSupport.MergeLayout(before, side: "left");

        Assert.Equal("left", after["side"]!.GetValue<string>());
        Assert.True(after["auto_open"]!.GetValue<bool>());
    }

    [Fact]
    public void 两个键都不传时原样返回副本()
    {
        var before = new JsonObject { ["side"] = "left", ["auto_open"] = true, ["other"] = 1 };

        var after = PaneSupport.MergeLayout(before);

        Assert.Equal("left", after["side"]!.GetValue<string>());
        Assert.True(after["auto_open"]!.GetValue<bool>());
        Assert.Equal(1, after["other"]!.GetValue<int>());
        Assert.NotSame(before, after);
    }

    [Fact]
    public void 类型写错时退回默认值不抛()
    {
        // 手改 JSON 写成数字/字符串是常事：读不出来就用默认，别让面板起不来
        var layout = PaneSupport.ParseLayout(new JsonObject
        {
            ["side"] = 3,
            ["auto_open"] = "yes",
        });

        Assert.Equal("right", layout.Side);
        Assert.False(layout.AutoOpen);
    }
}
