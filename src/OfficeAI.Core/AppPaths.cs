using System.Text;

namespace OfficeAI.Core;

/// <summary>
/// 路径解析。绿色包的全部秘密：包根只要有一个空的 <c>portable</c> 标记，
/// 配置与个人数据就都留在包内，整个文件夹搬走也不丢。
///
/// 相比 Bridge 版：**证书那一套整块删掉**——ADR-024 之后页面走 WebView2 虚拟主机映射，
/// 没有 HTTPS 端口、没有自签证书，<c>X509CertificateLoader</c>（.NET 9 API）自然也不需要。
/// </summary>
public static class AppPaths
{
    /// <summary>标记文件名。空文件即可，内容不读。</summary>
    public const string PortableMarker = "portable";

    public static string Root { get; } = ResolveRoot();

    public static bool IsPortable => File.Exists(Path.Combine(Root, PortableMarker));

    /// <summary>个人数据全在这里：model.env、聊天记忆、附件、导出、journal。</summary>
    public static string DataDir => Path.Combine(Root, "users");

    public static string LogDir => Path.Combine(Root, "logs");

    public static string EnvFile => IsPortable
        ? Path.Combine(DataDir, "model.env")
        : Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".officeai", "model.env");

    private static string ResolveRoot()
    {
        var env = Environment.GetEnvironmentVariable("OFFICEAI_ROOT");
        if (!string.IsNullOrWhiteSpace(env)) return env;

        // 从加载项所在目录往上找根。判据在 RootMarker 里（开发树 / 绿色包 / 老布局），
        // Word 侧的静态构造也调它——两边各写一份迟早会漂。
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (RootMarker.IsRoot(dir.FullName)) return dir.FullName;

            dir = dir.Parent;
        }

        return Directory.GetCurrentDirectory();
    }

    /// <summary>建好数据/日志目录，并把首次运行时的用户目录配置搬进来。</summary>
    public static IReadOnlyList<string> EnsureLayout()
    {
        var notes = new List<string>();

        var legacyData = Path.Combine(Root, "data");
        if (!Directory.Exists(DataDir) && Directory.Exists(legacyData))
        {
            Directory.Move(legacyData, DataDir);
            notes.Add($"data\\ 已改名为 users\\：{legacyData} → {DataDir}");
        }
        else if (Directory.Exists(DataDir) && Directory.Exists(legacyData))
        {
            notes.Add("users\\ 与旧的 data\\ 同时存在，只用 users\\；data\\ 里的旧文件请手动合并或删除");
        }

        Directory.CreateDirectory(DataDir);
        Directory.CreateDirectory(LogDir);

        if (!IsPortable) return notes;

        var legacy = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".officeai", "model.env");

        if (!File.Exists(EnvFile) && File.Exists(legacy))
        {
            File.Copy(legacy, EnvFile);
            notes.Add($"已把原有配置搬进包内：{legacy} → {EnvFile}");
        }

        if (!File.Exists(UsersReadme)) File.WriteAllText(UsersReadme, UsersReadmeText, new UTF8Encoding(false));

        return notes;
    }

    public static string UsersReadme => Path.Combine(DataDir, "README.txt");

    private const string UsersReadmeText = """
        这个文件夹是你的个人数据，换机器时整个拷走就不用重配
        ============================================================

        model.env             模型配置。**里面有明文 API Key**，别把它发给别人
        chat-history.json     对话记忆（最近若干轮）。删掉等于清空对话
        journal-*.jsonl       每次改动的"改动前值"，撤销功能靠它
        attachments\          拖进窗格的附件原件 + 抽出的文本
        exports\              导出的 PDF、渲染出的图片

        换位置 / 换电脑：整个 OfficeAI 文件夹拷过去，双击 install.bat 一次即可。
        要发给别人：把这个 users 文件夹删掉再打包（里面有你自己的 Key）。
        """;

    public static string Describe() => IsPortable
        ? $"{Root}（绿色包：配置 {EnvFile}）"
        : $"{Root}（开发模式：配置 {EnvFile}）";
}
