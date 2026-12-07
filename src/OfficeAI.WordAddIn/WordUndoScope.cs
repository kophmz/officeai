using System;
using System.Globalization;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// 把一段 COM 操作包成 Word 自己的**一条**自定义撤销记录（ADR-042 的载体，ADR-053 复用）。
    ///
    /// 为什么要包：journal 快照只能反推内容类改动；结构类（删段、删表行列、接受/拒绝修订）
    /// 按旧索引回放会写到错位置。包一层之后用户按一次 Ctrl+Z 就整段退回——
    /// 这是「不确认、直接做」能成立的前提（ADR-049 / ADR-050）。
    ///
    /// 三条硬约束（真机探测证据见 probe/word-com/out/probe_undo_com*.py）：
    /// <list type="number">
    /// <item><c>StartCustomRecord</c> 必须在任何 COM 写操作之前；</item>
    /// <item>End 必须严格配对，否则 <c>CustomRecordLevel</c> 不归零，
    ///   之后用户的所有手工编辑都会被吞进一个永不结束的单元；</item>
    /// <item>上一批若异常没 End 干净（<c>IsRecordingCustomRecord</c> 为真），
    ///   宁可这一批不打包，也不能叠加——叠加会把用户的编辑一起卷进去。</item>
    /// </list>
    ///
    /// 用法：<c>using var scope = WordUndoScope.Begin();</c>，写操作放在 using 体内；
    /// <c>scope.Active</c> 表示这一次真的记上了（没记上时不要对用户承诺可撤销）。
    /// </summary>
    internal sealed class WordUndoScope : IDisposable
    {
        private dynamic _record;
        private bool _active;

        private WordUndoScope() { }

        /// <summary>这一次是否真的包成了自定义撤销记录。</summary>
        public bool Active => _active;

        public static WordUndoScope Begin()
        {
            var scope = new WordUndoScope();

            try
            {
                dynamic app = WordAddIn.App;
                if (app == null) return scope;

                dynamic candidate = app.UndoRecord;
                // 防残留：上一批若异常没 End 干净，宁可本批不打包，也不能叠加吞掉用户改动
                if (IsTrue(candidate.IsRecordingCustomRecord)) return scope;

                candidate.StartCustomRecord(WordUndoUnit.RecordName);
                scope._record = candidate;
                scope._active = true;
            }
            catch (Exception ex)
            {
                WordAddIn.Error("start_undo_record", ex);
                // Start 可能已经生效再抛异常：尽量把 Level 拉回 0，别留一个不结束的单元
                scope.EndQuietly();
            }

            return scope;
        }

        public void Dispose()
        {
            if (!_active) return;
            _active = false;

            try { _record.EndCustomRecord(); }
            catch (Exception ex) { WordAddIn.Error("end_undo_record", ex); }
        }

        private void EndQuietly()
        {
            try
            {
                if (_record != null && IsTrue(_record.IsRecordingCustomRecord))
                    _record.EndCustomRecord();
            }
            catch (Exception)
            {
                // 已经记过日志，收尾失败不再掩盖原异常
            }

            _active = false;
        }

        private static bool IsTrue(object value)
        {
            try { return Convert.ToBoolean(value, CultureInfo.InvariantCulture); }
            catch (Exception) { return false; }
        }
    }
}
