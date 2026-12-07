namespace OfficeAI.Core;

/// <summary>
/// 网络层的进程级设置。目前只有一件事：**显式打开 TLS 1.2**。
///
/// 为什么必须有这一步：.NET Framework 的默认安全协议取决于注册表
/// <c>SchUseStrongCrypto</c>，很多机器上仍是 TLS 1.0/1.1。连只接受 TLS 1.2+ 的端点时
/// 抛出的却是「未能创建 SSL/TLS 安全通道」——文案里一个字的线索都没有，
/// 而 <c>HttpRequestException.Message</c> 更只剩「发送请求时出错」。
/// 这个坑在真机上表现为"同一份代码昨天能连、今天连不上"，纯靠猜是猜不出来的。
/// </summary>
public static class CoreNet
{
    private static bool _applied;

    /// <summary>可以重复调用；只在第一次真正生效。</summary>
    public static void EnsureTls()
    {
        if (_applied) return;
        _applied = true;

#if NET472
        // Tls13 在 net472 的枚举里不存在，只能到 Tls12；保留原有的高位不变。
        System.Net.ServicePointManager.SecurityProtocol |= System.Net.SecurityProtocolType.Tls12;
#endif
    }
}
