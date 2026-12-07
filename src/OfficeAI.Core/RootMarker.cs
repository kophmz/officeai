namespace OfficeAI.Core;

/// <summary>
/// 「这个目录是不是 OfficeAI 的根」的唯一判据。
///
/// 为什么要单独一个类型：<see cref="AppPaths"/> 的 <c>Root</c> 是 <c>static readonly</c>，
/// 第一次访问就固化。而 Word 是原生宿主，<c>AppContext.BaseDirectory</c> 指向 WINWORD.EXE 的目录，
/// 它必须**在任何人碰 AppPaths 之前**自己找到根并写 <c>OFFICEAI_ROOT</c>。
/// 两边各写一份判断逻辑，迟早会漂——漂了的后果是日志静默消失、users 目录换个地方重建
/// （2026-11-09 在 Word 上真撞过一次）。
///
/// 所以判据放这里，两个调用方都只调 <see cref="IsRoot"/>。
///
/// 注意本类**不能**读 <see cref="AppPaths"/>：那会触发它的静态构造，把错的值固化下来。
/// </summary>
public static class RootMarker
{
    /// <summary>绿色包标记文件（空文件即可）。整个文件夹搬走，配置与个人数据都跟着走。</summary>
    public const string Portable = "portable";

    /// <summary>开发树标记。ADR-032 之后 <c>addin\</c> 已退役，不能再用它认根。</summary>
    public const string Solution = "OfficeAI.slnx";

    /// <summary>
    /// 老布局标记。<c>addin\</c> 已经删了，但**留着这一条判据**：
    /// 已经发出去的绿色包（含 addin\ + 旧 exe）还要能找到自己的 users\，
    /// 而多加一个判断不花任何代价。
    /// </summary>
    public const string Legacy = "addin";

    public static bool IsRoot(string directory) =>
        File.Exists(Path.Combine(directory, Portable))
        || File.Exists(Path.Combine(directory, Solution))
        || Directory.Exists(Path.Combine(directory, Legacy));
}
