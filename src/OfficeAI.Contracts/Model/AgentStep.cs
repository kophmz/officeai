namespace OfficeAI.Contracts.Model;

/// <summary>
/// 面板上的一行「步骤」：一条工具调用的中文标题、参数摘要与结果预览。
///
/// <para>
/// 它只给界面看，**不进模型上下文**——模型那边看到的是 tool result 原文，
/// 两套东西混用的话，模型会开始引用我们自己写的界面文案。
/// </para>
/// <para>
/// 字段全部由 <c>StepTitles</c>（唯一真源）生成，界面不再自己拼词：
/// 一旦页面和宿主各写一份，加一个工具就会漏改一处。
/// </para>
/// </summary>
public sealed record AgentStep
{
    /// <summary>本轮内从 0 开始的序号，界面按它排序。</summary>
    public int Index { get; init; }

    /// <summary>工具名（英文，稳定标识）。界面只把它放 title 提示里，不上屏。</summary>
    public string Tool { get; init; } = string.Empty;

    /// <summary>中文标题，例：读取范围。</summary>
    public string Title { get; init; } = string.Empty;

    /// <summary>中文参数摘要，例：Sheet1!A1:F13。没有可说的就是空串。</summary>
    public string Args { get; init; } = string.Empty;

    /// <summary>结果预览（已截断）。运行中为空。</summary>
    public string Output { get; init; } = string.Empty;

    /// <summary>见 <see cref="AgentStepStatus"/>。</summary>
    public string Status { get; init; } = AgentStepStatus.Running;

    /// <summary>这一步耗时（毫秒）。运行中为 0。</summary>
    public long Ms { get; init; }
}

/// <summary>步骤状态。界面按它换图标，不按布尔拼。</summary>
public static class AgentStepStatus
{
    /// <summary>正在执行：沙漏图标会转。</summary>
    public const string Running = "running";

    /// <summary>成功。</summary>
    public const string Done = "done";

    /// <summary>失败（工具自己报错，或被参数体检拦下）。</summary>
    public const string Error = "error";
}
