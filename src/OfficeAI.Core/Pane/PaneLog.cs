using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.Json.Nodes;

namespace OfficeAI.Core.Pane;

/// <summary>
/// 证据通道：JSONL 追加写。**验收脚本读它，不读窗格界面**——
/// 没有落盘日志，"面板弹出来了没有""页面 ready 了没有"就只能靠人眼看。
///
/// 两个宿主共用一个实现、各自一个文件（<c>excel-addin-probe.jsonl</c> /
/// <c>word-addin-probe.jsonl</c>）：脚本按 host 过滤，互不干扰。
/// </summary>
public static class PaneLog
{
    private static readonly object Gate = new object();
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

    public static string PathFor(string fileName) => System.IO.Path.Combine(AppPaths.LogDir, fileName);

    public static void Write(string host, string fileName, string ev, Action<JsonObject>? fill)
    {
        try
        {
            var row = new JsonObject
            {
                ["ts"] = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ"),
                ["pid"] = Process.GetCurrentProcess().Id,
                ["host"] = host,
                ["tfm"] = "net472",
                ["event"] = ev,
            };

            fill?.Invoke(row);

            var line = row.ToJsonString(CoreJson.Options) + "\n";
            var path = PathFor(fileName);

            lock (Gate)
            {
                var dir = System.IO.Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir!);
                File.AppendAllText(path, line, Utf8NoBom);
            }
        }
        catch (Exception)
        {
            // 日志绝不能把 Office 带崩。
        }
    }

    public static void Error(string host, string fileName, string where, Exception ex)
    {
        Write(host, fileName, "internal_error", row =>
        {
            row["where"] = where;
            row["message"] = ex.Message;
            row["stack"] = ex.ToString();
        });
    }
}
