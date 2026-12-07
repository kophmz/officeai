using System;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeAI.Core.Pane;

/// <summary>
/// 把 Office 自带的那行 CTP 标题栏（「OfficeAI　⌄　✕」）收起来，让面板顶部只剩页面自己的那一行。
///
/// <para>
/// **Office 没有"隐藏标题栏"的 API**：<c>CustomTaskPane</c> 只给 Title/Width/DockPosition/Visible，
/// 把 Title 设成空串照样留一条 28px 的空白条（那正是用户抱怨的「重复」）。
/// </para>
/// <para>
/// 但标题栏是**独立的子窗口**，这一步是两个宿主里真量出来的（不是猜的）：
/// </para>
/// <code>
/// MsoCommandBar  'OfficeAI'            ← CTP 帧
///   NetUINativeHWNDHost 'OfficeAI'     28px  ← 标题栏（⌄ 和 ✕ 都画在这里）
///   MsoWorkPane                          ← 工作区，我们的控件挂在它下面
///     …NUIPane / NetUIHWND / CMMOcxHost / WindowsForms 控件
/// </code>
/// <para>
/// 所以做法是：**先让工作区上提 28px 补掉空白，再把这层标题栏窗口藏掉**。
/// 顺序不能反——先藏的话，工作区不动，顶上会留一条空白（就是用户说的"空白区域"）；
/// 而"先挪后藏"万一挪失败，还能把标题栏放回来，退化成今天的双行，不会留半拉子。
/// </para>
/// <para>
/// **为什么要有 <see cref="Already"/> 和看门狗**：Office 在换侧、改宽度、DPI 变化、
/// 面板重建时都会重排自己的窗口（标题栏会重新冒出来）。界面那边每 700ms 问一次，
/// 只有状态变了才落日志——不然日志会被刷成噪音。
/// </para>
/// </summary>
public static class PaneChrome
{
    /// <summary>刚藏好（这一次真的动了窗口）。</summary>
    public const string Covered = "covered";

    /// <summary>已经是目标状态，这一轮什么也没做。</summary>
    public const string Already = "already";

    /// <summary>找不到 CTP 帧/标题栏——不在 CTP 里，或者 Office 换了结构。界面照旧显示双行。</summary>
    public const string NoPane = "no_ctp";

    /// <summary>动过但读回来不对：已经还原，界面照旧显示双行。</summary>
    public const string Failed = "failed";

    private const string HeaderClass = "NetUINativeHWNDHost";
    private const string WorkClass = "MsoWorkPane";

    private const uint SwpNoZOrder = 0x0004;
    private const uint SwpNoActivate = 0x0010;
    private const int SwHide = 0;
    private const int SwShow = 5;

    private const int GwlStyle = -16;
    private const int WsVisible = 0x10000000;

    /// <summary>往上找几层。真机实测最远 7 层（控件 → … → MsoWorkPane → MsoCommandBar）。</summary>
    private const int MaxParents = 12;

    /// <summary>窗口矩形（屏幕坐标）。Core 里不带 Office 的类型，宿主只给整数。</summary>
    public readonly struct PaneRect
    {
        public PaneRect(int left, int top, int right, int bottom)
        {
            Left = left;
            Top = top;
            Right = right;
            Bottom = bottom;
        }

        public int Left { get; }

        public int Top { get; }

        public int Right { get; }

        public int Bottom { get; }

        public int Width => Right - Left;

        public int Height => Bottom - Top;
    }

    /// <summary>工作区应该被挪到的位置：<b>帧窗口客户区坐标</b>（子窗口 SetWindowPos 要的就是这个）。</summary>
    public readonly struct ChromePlan
    {
        public ChromePlan(int x, int y, int width, int height, int headerHeight)
        {
            X = x;
            Y = y;
            Width = width;
            Height = height;
            HeaderHeight = headerHeight;
        }

        public int X { get; }

        public int Y { get; }

        public int Width { get; }

        public int Height { get; }

        public int HeaderHeight { get; }
    }

    /// <summary>
    /// 纯算术：标题栏多高，工作区就该往上挪多少、长高多少。**没有窗口也能测**。
    /// </summary>
    /// <param name="frameOriginX">CTP 帧窗口客户区原点（屏幕坐标）。</param>
    /// <param name="frameOriginY">同上，y。</param>
    /// <param name="header">标题栏窗口的屏幕矩形。</param>
    /// <param name="work">工作区窗口的屏幕矩形。</param>
    public static bool TryPlan(int frameOriginX, int frameOriginY, PaneRect header, PaneRect work,
        out ChromePlan plan)
    {
        plan = default;

        var headerHeight = header.Height;

        // 标题栏没有高度 = 这个宿主压根没画标题栏（或者结构变了），什么都不该做
        if (headerHeight <= 0) return false;

        // 工作区尺寸拿不到时不猜：挪一个 0×0 的窗口只会把面板弄坏
        if (work.Width <= 0 || work.Height <= 0) return false;

        plan = new ChromePlan(
            work.Left - frameOriginX,
            work.Top - headerHeight - frameOriginY,
            work.Width,
            work.Height + headerHeight,
            headerHeight);
        return true;
    }

    /// <summary>
    /// 还需不需要动。**这是看门狗不抖的条件**：已经"标题栏自己不可见、工作区顶到标题栏顶"
    /// 就不用再设一遍窗口（每 700ms 设一次会让面板闪）。
    /// <para>
    /// 注意别用 <c>IsWindowVisible</c> 判"标题栏可见"：父窗口（整块面板）收起时它恒为 false，
    /// 那样面板一收起就会被判成"已经藏好"，再展开时标题栏又冒出来却没人管。
    /// </para>
    /// </summary>
    public static bool NeedsWork(PaneRect header, PaneRect work, bool headerVisible) =>
        headerVisible || work.Top != header.Top;

    /// <summary>
    /// 藏标题栏 + 上提工作区。返回 <see cref="Covered"/> / <see cref="Already"/> /
    /// <see cref="NoPane"/> / <see cref="Failed"/>；<paramref name="detail"/> 给日志用（真值，不是预期值）。
    /// </summary>
    /// <param name="control">面板控件的窗口句柄（<c>UserControl.Handle</c>）。</param>
    public static string Apply(IntPtr control, out string? detail)
    {
        detail = null;
        if (control == IntPtr.Zero) return NoPane;

        var frame = FindFrame(control);
        if (frame == IntPtr.Zero) return NoPane;

        var header = FindWindowEx(frame, IntPtr.Zero, HeaderClass, null);
        var work = FindWindowEx(frame, IntPtr.Zero, WorkClass, null);
        if (header == IntPtr.Zero || work == IntPtr.Zero) return NoPane;

        if (!TryGetRect(header, out var headerRect) || !TryGetRect(work, out var workRect)) return NoPane;

        // 已经是"工作区顶到标题栏顶、标题栏看不见"就不用再动：每 700ms 都设一遍窗口会闪
        if (!NeedsWork(headerRect, workRect, SelfVisible(header))) return Already;

        var origin = new POINT();
        if (!ClientToScreen(frame, ref origin)) return NoPane;

        if (!TryPlan(origin.X, origin.Y, headerRect, workRect, out var plan)) return NoPane;

        // 1) 先上提工作区：失败就什么都不藏，界面退回双行（不会留一条空白）
        if (!SetWindowPos(work, IntPtr.Zero, plan.X, plan.Y, plan.Width, plan.Height,
                SwpNoZOrder | SwpNoActivate))
        {
            return Failed;
        }

        // 2) 再藏标题栏（✕ 和 ⌄ 一起走）
        ShowWindow(header, SwHide);

        // 3) 读回来对账：设了不算数，读回才算数（同一课在 PaneDock 上吃过）
        var wanted = new PaneRect(origin.X + plan.X, origin.Y + plan.Y,
            origin.X + plan.X + plan.Width, origin.Y + plan.Y + plan.Height);
        var ok = TryGetRect(work, out var now) && Same(now, wanted) && !SelfVisible(header);

        detail = string.Format(
            "frame={0} header={1}px work={2}x{3}->{4}x{5} at({6},{7}) visible={8} ok={9}",
            ClassOf(frame), plan.HeaderHeight, workRect.Width, workRect.Height, now.Width, now.Height,
            now.Left, now.Top, SelfVisible(header), ok);

        if (ok) return Covered;

        // 没成：把标题栏放回去，别留给用户一个没有 ✕ 也没有 ⌄ 又不重排的面板
        Restore(frame, header, work, headerRect);
        return Failed;
    }

    /// <summary>还原（面板销毁前调用）。成功返回 true。</summary>
    public static bool Restore(IntPtr control)
    {
        if (control == IntPtr.Zero) return false;

        var frame = FindFrame(control);
        if (frame == IntPtr.Zero) return false;

        var header = FindWindowEx(frame, IntPtr.Zero, HeaderClass, null);
        var work = FindWindowEx(frame, IntPtr.Zero, WorkClass, null);
        if (header == IntPtr.Zero || work == IntPtr.Zero) return false;

        if (!TryGetRect(header, out var headerRect) || !TryGetRect(work, out var workRect)) return false;

        return Restore(frame, header, work, headerRect, workRect);
    }

    private static bool Restore(IntPtr frame, IntPtr header, IntPtr work, PaneRect headerRect,
        PaneRect? workNow = null)
    {
        var current = workNow ?? (TryGetRect(work, out var rect) ? rect : default);

        // 标题栏高度在藏起来之后仍然读得到（窗口只是不显示），位置也没变过
        var height = headerRect.Height;
        if (height <= 0) return false;

        var origin = new POINT();
        if (!ClientToScreen(frame, ref origin)) return false;

        // 只有"被我们挪过"才需要挪回去：工作区顶 == 标题栏顶
        var moved = current.Top == headerRect.Top;
        var back = moved
            ? current.Top + height
            : current.Top;

        var ok = SetWindowPos(work, IntPtr.Zero, current.Left - origin.X, back - origin.Y,
            current.Width, Math.Max(1, current.Height - (moved ? height : 0)),
            SwpNoZOrder | SwpNoActivate);

        ShowWindow(header, SwShow);
        return ok;
    }

    private static bool Same(PaneRect a, PaneRect b) =>
        a.Left == b.Left && a.Top == b.Top && a.Right == b.Right && a.Bottom == b.Bottom;

    /// <summary>
    /// 窗口**自己**的可见位（WS_VISIBLE），不是 <c>IsWindowVisible</c>。
    /// 后者在父窗口被隐藏时也返回 false——面板收起时它永远 false，
    /// 那就分不清"我们藏了"和"整块面板都收起来了"，判据会自欺。
    /// </summary>
    private static bool SelfVisible(IntPtr hwnd)
    {
        var style = GetWindowLong(hwnd, GwlStyle);
        return (style & WsVisible) != 0;
    }

    /// <summary>从控件往上找 CTP 帧：**同时**有标题栏和工作区两个直接子窗口的那一层。</summary>
    private static IntPtr FindFrame(IntPtr control)
    {
        var parent = control;
        for (var i = 0; i < MaxParents; i++)
        {
            parent = GetParent(parent);
            if (parent == IntPtr.Zero) return IntPtr.Zero;

            if (FindWindowEx(parent, IntPtr.Zero, HeaderClass, null) != IntPtr.Zero &&
                FindWindowEx(parent, IntPtr.Zero, WorkClass, null) != IntPtr.Zero)
            {
                return parent;
            }
        }

        return IntPtr.Zero;
    }

    private static bool TryGetRect(IntPtr hwnd, out PaneRect rect)
    {
        rect = default;
        if (!GetWindowRect(hwnd, out var native)) return false;

        rect = new PaneRect(native.Left, native.Top, native.Right, native.Bottom);
        return true;
    }

    /// <summary>诊断用：窗口类名（不进判据，只在日志里看结构是否符合预期）。</summary>
    internal static string ClassOf(IntPtr hwnd)
    {
        var buffer = new StringBuilder(256);
        return GetClassName(hwnd, buffer, buffer.Capacity) > 0 ? buffer.ToString() : string.Empty;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct POINT
    {
        public int X;
        public int Y;
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetParent(IntPtr hWnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string? className, string? windowName);

    [DllImport("user32.dll")]
    private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

    [DllImport("user32.dll")]
    private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int width, int height,
        uint flags);

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int cmd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowLong(IntPtr hWnd, int index);

    [DllImport("user32.dll")]
    private static extern bool ClientToScreen(IntPtr hWnd, ref POINT point);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder name, int max);
}
