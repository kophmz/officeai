using System;

namespace OfficeAI.Core.Pane;

/// <summary>
/// 面板左右停靠的读写。界面右上角那颗「移到左侧 / 移到右侧」按钮走它。
///
/// <para>
/// **为什么让宿主传强类型读写、这里不自己反射**：两个宿主的 CTP 类型不是同一个——
/// Excel 侧是 Excel-DNA 的 <c>ICustomTaskPane</c>，Word 侧是 PIA 的
/// <c>Microsoft.Office.Core.CustomTaskPane</c>，属性虽然都叫 <c>DockPosition</c>，
/// 但它们是**各自的枚举**，Core 里没有也不该有这两个引用。
/// </para>
/// <para>
/// 曾经这里用 <c>pane.GetType().GetProperty("DockPosition")</c> 反射：**永远拿不到**。
/// COM 对象（RCW）的 <c>GetType()</c> 是 <c>System.__ComObject</c>，属性一个也不在，
/// 于是每次都走「没有这个属性 → unsupported」的分支，**根本没有尝试过设置**。
/// 症状就是用户点「移到左侧」只看到"不支持"，而宿主其实支持（ADR-061）。
/// </para>
/// <para>
/// **返回的是读回来的值**，不是"我以为设成了什么"：宿主不支持的停靠会静默忽略 set，
/// 只有再读一次才看得出来（和生成 CTP 时"Visible=true 但不显示"是同一类坑）。
/// </para>
/// </summary>
public static class PaneDock
{
    /// <summary>Office 的 MsoCTPDockPosition：0 = 左，2 = 右（两宿主的枚举值一致）。</summary>
    public const int Left = 0;

    public const int Right = 2;

    /// <summary>把停靠码写进 pane。由宿主用自己那份强类型 API 实现。</summary>
    public delegate void SetCode(object pane, int code);

    /// <summary>读 pane 当前的停靠码。</summary>
    public delegate int GetCode(object pane);

    /// <summary>
    /// 移到某一侧。返回 <c>left</c> / <c>right</c> / <c>unsupported</c> / <c>failed</c> / <c>none</c>。
    /// </summary>
    /// <param name="set">写停靠码；为 null 表示这个宿主没有这条能力。</param>
    /// <param name="get">读停靠码；用于**判成败**，不能省。</param>
    public static string Move(object? pane, bool toRight, SetCode? set, GetCode? get)
    {
        if (pane == null) return "none";
        if (set == null || get == null) return "unsupported";

        var want = toRight ? Right : Left;

        try
        {
            set(pane, want);

            // 宿主可能静默忽略：设完必须再读一遍，读回来才是真的
            return get(pane) == want ? (toRight ? "right" : "left") : "unsupported";
        }
        catch (Exception)
        {
            return "failed";
        }
    }

    /// <summary>当前停在哪一侧。读不出来就给 <c>unknown</c>，界面据此不显示按钮提示。</summary>
    public static string Side(object? pane, GetCode? get)
    {
        if (pane == null) return "none";
        if (get == null) return "unknown";

        try
        {
            var code = get(pane);
            if (code == Left) return "left";
            if (code == Right) return "right";
            return "other";
        }
        catch (Exception)
        {
            return "unknown";
        }
    }
}
