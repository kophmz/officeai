using System.Text;

namespace OfficeAI.Core;

/// <summary>
/// 落盘日志：按天切、追加写、允许并发读（tail）。
/// 替代 Bridge 里的 <c>ILoggerProvider</c> / <c>ILogger&lt;T&gt;</c>——
/// 进程内加载项没有 ASP.NET 宿主，不需要拖进 Microsoft.Extensions.Logging。
/// </summary>
public sealed class CoreLog
{
    private readonly string _dir;
    private readonly object _gate = new();

    public CoreLog(string directory)
    {
        _dir = directory;
        Directory.CreateDirectory(_dir);
    }

    public void Info(string template, params object[] args) => Write("INF", template, args);

    public void Warn(string template, params object[] args) => Write("WRN", template, args);

    public void Error(string template, params object[] args) => Write("ERR", template, args);

    private void Write(string level, string template, object[] args)
    {
        var file = Path.Combine(_dir, $"core-{DateTime.Now:yyyyMMdd}.log");
        var line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff")
                   + $" [{level}] " + Render(template, args) + Environment.NewLine;

        lock (_gate)
        {
            File.AppendAllText(file, line, new UTF8Encoding(false));
        }
    }

    /// <summary>把 "{Name}" 占位符按出现顺序替换成参数，保持原来 ILogger 的调用形状。</summary>
    private static string Render(string template, object[] args)
    {
        var sb = new StringBuilder(template.Length + 32);
        var arg = 0;

        for (var i = 0; i < template.Length; i++)
        {
            if (template[i] != '{')
            {
                sb.Append(template[i]);
                continue;
            }

            var close = template.IndexOf('}', i + 1);
            if (close < 0 || arg >= args.Length)
            {
                sb.Append(template[i]);
                continue;
            }

            sb.Append(args[arg++]?.ToString() ?? string.Empty);
            i = close;
        }

        return sb.ToString();
    }
}
