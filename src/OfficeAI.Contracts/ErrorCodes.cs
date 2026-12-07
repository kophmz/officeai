namespace OfficeAI.Contracts;

/// <summary>
/// 14 个错误码（<c>officeai-tools.md</c> 第三节）。这是封闭集合——
/// 新增码必须同时补"模型该怎么做"，否则模型拿到码只会瞎猜。
/// </summary>
public static class ErrorCodes
{
    public const string NeedConfirm = "need_confirm";
    public const string NeedFix = "need_fix";
    public const string InvalidArgs = "invalid_args";
    public const string InvalidRange = "invalid_range";
    public const string SheetNotFound = "sheet_not_found";
    public const string CellLocked = "cell_locked";
    public const string OpRejected = "op_rejected";
    public const string FileOpenInGui = "file_open_in_gui";
    public const string Busy = "busy";
    public const string Timeout = "timeout";
    public const string Unsupported = "unsupported";
    public const string BackupFailed = "backup_failed";
    public const string Internal = "internal";

    /// <summary>
    /// 同一 (工具, 参数) 的只读调用重复太多次。**不是工具坏了，是模型在原地打转**：
    /// 参数一模一样，结果必然一模一样，再调一次也不会变。桥主动停下，不然 12 步预算
    /// 会被一次读操作吃光。写工具不用这个码——同参数写两次效果不同（插两行是合理的）。
    /// </summary>
    public const string RepeatedCalls = "repeated_calls";

    private static readonly HashSet<string> RetryableSet = new(StringComparer.Ordinal)
    {
        NeedFix, InvalidArgs, InvalidRange, SheetNotFound, FileOpenInGui, Busy,
    };

    /// <summary>可重试 = 模型改一改就能再试一次。不要在别处另写一份判断。</summary>
    public static bool IsRetryable(string code) => RetryableSet.Contains(code);

    public static bool IsKnown(string code) => code switch
    {
        NeedConfirm or NeedFix or InvalidArgs or InvalidRange or SheetNotFound
            or CellLocked or OpRejected or FileOpenInGui or Busy or Timeout
            or Unsupported or BackupFailed or Internal or RepeatedCalls => true,
        _ => false,
    };
}

/// <summary>warnings 里的非错误标记。不发中断，但必须转述。</summary>
public static class Warnings
{
    public const string UndoGroupDowngraded = "undo_group_downgraded";
    public const string ColTooNarrowProbable = "col_too_narrow_probable";
    public const string Truncated = "truncated";

    /// <summary>撤销时有一部分改动恢复不了（格式/列宽/结构/超上限）。不是失败，但必须转述。</summary>
    public const string UndoPartial = "undo_partial";

    /// <summary>journal 里记着改动，但一条也恢复不了。比"撤销成功"更该被看见。</summary>
    public const string UndoNothingRestorable = "undo_nothing_restorable";
}
