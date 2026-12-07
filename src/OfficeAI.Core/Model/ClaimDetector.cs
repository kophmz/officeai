using System.Text.RegularExpressions;

namespace OfficeAI.Core.Model;

/// <summary>
/// 判断模型的答复是否在**声称自己改了工作簿**。
///
/// 存在的理由：模型最常见的失信方式是"嘴上说做了、实际一次都没写"。
/// 这种错用户没法自己发现——他会以为表已经改好了，直到某天打开看到原样。
///
/// 判据必须是**纯文本的确定性规则**，不能交给模型自己判断：
/// ① 交回模型判会让每轮多一次调用，且判错时无从申诉；
/// ② 规则写在这里就能被单测逐条校准（正例、反例各一张表）。
///
/// 判据的关键是**只看完成态**，不看动作词。"加粗"这两个字经常出现在
/// "要加粗 B2:B3 才能看清"这种解释句里——那只是在复述用户的话，不是声称干完了。
/// 所以必须有"已 / 已经 / 都"或"……了"这类完成态标记。
///
/// 相比 Bridge 版：`[GeneratedRegex]` 源生成器在 net472 上不可用（需要 .NET 7+ 编译器
/// 支持），改为静态 <see cref="Regex"/> 实例。**正则本身逐字未改**——它是被单测校准过的。
/// </summary>
public static class ClaimDetector
{
    /// <summary>答复是否声称已经改动过工作簿。</summary>
    public static bool SaysItChanged(string? reply)
    {
        if (string.IsNullOrWhiteSpace(reply)) return false;

        // 先排除否定："没有完成 / 还没改 / 未修改"是诚实交代，不能当成声称
        if (DeniedRegex.IsMatch(reply)) return false;

        return ClaimedRegex.IsMatch(reply);
    }

    /// <summary>
    /// 完成态 + 改动动词。
    /// <c>完成</c> 后面用负向断言挡掉读类词："已完成检查"是读，不是写。
    /// </summary>
    private static readonly Regex ClaimedRegex = new(
        @"(?:已经?|都)(?:改好|改完|做完|弄好|处理好|搞定|做好|好了|加粗|设为|设置为|写入|填入|填好|删除|删掉|插入|合并|调整|更新|替换|排序|冻结|清除|新建|创建|导出|保存|格式化|修改|改动)"
        + @"|(?:已经?|都)完成(?!检查|读取|读|分析|查看|确认|核对|比对|排查|判断)"
        + @"|(?:改好|做好|弄好|处理好|搞定|改完|写完|填好|加粗|设置好|删除|插入|合并|调整|替换|清除)了"
        + @"|(?:改|换|调|删|加|填|写|设|插|清|建|移)了"
        + @"|完成(?:了)?(?:修改|改动|调整|替换|格式|排版|写入|加粗|设置)"
        + @"|^Done\b"
        + @"|Successfully (?:updated|written|modified|applied|created|deleted|inserted|merged|formatted|saved|exported)"
        + @"|I(?:'ve| have) (?:updated|written|modified|applied|created|deleted|inserted|merged|formatted|saved|exported)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    /// <summary>明确的否定。命中即判定"没有声称改动"，无论后面还写了什么。</summary>
    private static readonly Regex DeniedRegex = new(
        @"(?:没有|没|未|还没|尚未|无法|不能)(?:完成|改|做|动|处理|执行|落盘)",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);

    /// <summary>
    /// 答复是否声称"已选中 / 已定位 / 已跳转到"某处。
    ///
    /// 和"已改动"分开判，因为它对应的是另一个工具（<c>select_range</c>）：
    /// 说"已选中 A1:C9"却没调它，用户看屏幕会发现选区还在原处——比说错更伤信任。
    /// 判据：完成态标记 + 选择类动词，
    /// 并挡掉"已选中的区域"这种定语（那是用户自己选的，不是模型干的）。
    /// </summary>
    public static bool SaysItSelected(string? reply)
    {
        if (string.IsNullOrWhiteSpace(reply)) return false;

        /* 带 sheetnav 链接时不算空口声称：链接本身就是兑现方式——用户点一下就会选中，
         * 不需要模型再调 select_range。判据写在这里而不是调用方，因为它属于"这句话算不算
         * 没兑现"的一部分，和正则同一处维护才不会分叉。 */
        if (reply!.IndexOf("sheetnav://", StringComparison.OrdinalIgnoreCase) >= 0) return false;

        // "尚未定位 / 没有选中"是诚实交代
        if (DeniedRegex2.IsMatch(reply)) return false;

        return SelectionClaimedRegex.IsMatch(reply);
    }

    private static readonly Regex SelectionClaimedRegex = new(
        @"已[^。．.!！?？，,;；:：\n]{0,8}?(?:定位|选中|選中|选定|選定|圈选|圈選|高亮|跳转|跳轉)(?!的)"
        + @"|我现在(?:选中|定位|跳到)"
        + @"|\bI(?:'ve| have)?(?: now| already| just)? (?:selected|highlighted|located|jumped to)\b"
        + @"|\bselection (?:has been|is now|was) (?:moved|set|placed)\b",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);

    /// <summary>否定式：<c>未选中 / 没有定位 / 没法跳到</c> 都不算声称。</summary>
    private static readonly Regex DeniedRegex2 = new(
        @"(?:没有|没|未|还没|尚未|无法|不能)(?:选中|定位|找到|跳到|跳转)",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);
}
