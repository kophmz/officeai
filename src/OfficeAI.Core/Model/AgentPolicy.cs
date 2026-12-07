using OfficeAI.Contracts;

namespace OfficeAI.Core.Model;

/// <summary>失败发生在哪一层。重试次数按层区分，因为三层的"改法"完全不同。</summary>
public enum FailureLayer
{
    /// <summary>模型输出的参数形状/枚举值就不对。改一次参数就能过，重试最便宜。</summary>
    Syntax = 0,

    /// <summary>参数合法但业务上不成立（地址越界、表名不存在、要人确认）。</summary>
    Semantic = 1,

    /// <summary>执行完了但结果不对（check 不通过、超时、宿主异常）。</summary>
    Result = 2,
}

/// <summary>
/// 重试与步数上限（plan-v2 §5：语法 2 / 语义 3 / 结果 2）。
///
/// 为什么按层给不同额度：语法错是"手滑"，模型第二次基本能改对；
/// 语义错往往意味着它没读懂表结构，需要多给一两次去读；
/// 结果错最贵——可能已经改了一半，重试前必须先看状态，所以额度最小。
/// </summary>
public sealed class AgentPolicy(int maxSteps = AgentPolicy.DefaultMaxSteps)
{
    /// <summary>
    /// 单轮工具调用预算。
    ///
    /// 原值 12 是凭"一次小改动"估的，**在多表任务上直接不够用**：真机上出现过
    /// 模型花 12 步读四张表的明细（甲供设备 / 乙供主材 / 乙供材料汇总 / 建筑安装概算），
    /// 一步不剩，最后只能说"我还没开始写，需要继续吗"；用户说"继续"，预算重置又从头读。
    ///
    /// 40 的算法：读 6 张表（每张 3–4 步）+ 预演 + 提交 + 检查 + 两三步改错。
    /// 不再往上抬是因为**步数不是免费的**：每一步都是一次完整的模型往返（约 2s / 2k token），
    /// 而且预算越大，跑偏的代价越高。真正防止"读到天荒地老"的是 ChatRunner 里的
    /// 无进展检测（连续冗余读 4 轮提醒、12 轮中止），不靠调小预算。
    /// </summary>
    public const int DefaultMaxSteps = 40;


    private readonly int[] _attempts = new int[3];
    private int _steps;

    public int MaxSteps { get; } = maxSteps;

    public int Steps => _steps;

    public int Remaining => Math.Max(0, MaxSteps - _steps);

    public bool Exhausted => _steps >= MaxSteps;

    public static int LimitFor(FailureLayer layer) => layer switch
    {
        FailureLayer.Syntax => 2,
        FailureLayer.Semantic => 3,
        FailureLayer.Result => 2,
        _ => 0,
    };

    /// <summary>消耗一步。false = 用完了，该收尾而不是继续试。</summary>
    public bool TryConsume()
    {
        if (Exhausted) return false;
        _steps++;
        return true;
    }

    /// <summary>
    /// 这个错误值不值得再试。
    /// <c>need_confirm</c> 单独排除：那不是模型的错，是"该去问人"，自动重试等于绕过用户。
    /// </summary>
    public static bool IsRetryable(string? code)
    {
        if (code is null) return true;                    // 没有错误码 = 网络/解析层问题，可以再试
        if (code == ErrorCodes.NeedConfirm) return false;
        if (code == ErrorCodes.CellLocked) return false;  // 要人去解除保护
        if (code == ErrorCodes.Unsupported) return false; // 要人升级 Office
        return ErrorCodes.IsRetryable(code) || code is ErrorCodes.Timeout or ErrorCodes.OpRejected or ErrorCodes.Internal;
    }

    /// <summary>按错误码归类到层。</summary>
    public static FailureLayer Classify(string? code) => code switch
    {
        ErrorCodes.InvalidArgs => FailureLayer.Syntax,
        ErrorCodes.NeedFix => FailureLayer.Syntax,
        ErrorCodes.InvalidRange or ErrorCodes.SheetNotFound or ErrorCodes.OpRejected
            or ErrorCodes.NeedConfirm or ErrorCodes.CellLocked => FailureLayer.Semantic,
        _ => FailureLayer.Result,
    };

    /// <summary>
    /// 登记一次失败并判断是否还能再试。
    /// 返回 false 的原因有两种，调用方要能区分：这一层额度用完 / 这个错误根本不该重试。
    /// </summary>
    public bool RecordFailure(string? code, out string reason)
    {
        if (!IsRetryable(code))
        {
            reason = code switch
            {
                ErrorCodes.NeedConfirm => "需要用户确认，不能自动重试",
                ErrorCodes.CellLocked => "目标被保护，需要用户解除",
                ErrorCodes.Unsupported => "宿主 API 不支持，重试无用",
                _ => $"{code} 不可重试",
            };
            return false;
        }

        var layer = Classify(code);
        _attempts[(int)layer]++;
        var limit = LimitFor(layer);

        if (_attempts[(int)layer] > limit)
        {
            reason = $"{layer} 层已重试 {limit} 次仍未通过";
            return false;
        }

        reason = $"{layer} 层第 {_attempts[(int)layer]}/{limit} 次重试";
        return true;
    }

    public int AttemptsFor(FailureLayer layer) => _attempts[(int)layer];
}
