using System;
using System.Text.Json.Nodes;

namespace OfficeAI.ExcelAddIn
{
    /// <summary>
    /// Excel 侧的证据通道。<see cref="OfficeAI.Core.Pane.PaneLog"/> 是共用实现
    /// （Word 那份写的是另一个文件），这里只固定 host 与文件名，调用点不用改。
    /// </summary>
    internal static class Diag
    {
        private const string Host = "excel";
        private const string FileName = "excel-addin-probe.jsonl";

        public static string LogPath => OfficeAI.Core.Pane.PaneLog.PathFor(FileName);

        public static void Write(string ev, Action<JsonObject> fill) =>
            OfficeAI.Core.Pane.PaneLog.Write(Host, FileName, ev, fill);

        public static void Error(string where, Exception ex) =>
            OfficeAI.Core.Pane.PaneLog.Error(Host, FileName, where, ex);
    }
}
