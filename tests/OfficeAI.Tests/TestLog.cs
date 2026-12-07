namespace OfficeAI.Tests;

/// <summary>
/// Core 的日志是落盘实现（<see cref="OfficeAI.Core.CoreLog"/>），没有 ILogger 那种 NullLogger。
/// 测试统一用临时目录下的一份：不为了一句日志往用户目录写文件，也不因为日志失败让测试失败。
///
/// 为什么不在测试里各写一份：Core 侧三个地方要日志（ChatRunner / ModelSettings / ChatClient），
/// 各写一份就会有人写成 Path.GetTempPath() 根目录，把文件撒得到处都是。
/// </summary>
internal static class TestLog
{
    internal static readonly OfficeAI.Core.CoreLog Instance =
        new(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "officeai-tests-log"));
}
