using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Contracts.Model;

namespace OfficeAI.Core.Model;

/// <summary>一次 chat 任务的结局。</summary>
public sealed record ChatOutcome
{
    public required ToolEnvelope Reply { get; init; }
    public int ToolCalls { get; init; }
    public int Steps { get; init; }

    /// <summary>模型往返累计耗时（毫秒）。和 <see cref="ToolMs"/> 加起来才是总耗时。</summary>
    public long ModelMs { get; init; }

    /// <summary>工具执行累计耗时（毫秒）。</summary>
    public long ToolMs { get; init; }

    /// <summary>命中上下文缓存的 token（累加）。供应商不给这个字段时为 null。</summary>
    public long? CacheHitTokens { get; init; }

    /// <summary>未命中、现算的 token（累加）。</summary>
    public long? CacheMissTokens { get; init; }

    /// <summary>本轮的输入 token 合计。供应商不给就是 null——null（不知道）≠ 0（没用）。</summary>
    public long? PromptTokens { get; init; }

    /// <summary>本轮的输出 token 合计。</summary>
    public long? CompletionTokens { get; init; }

    /// <summary>
    /// 本轮每一步工具调用的中文轨迹。界面靠它画「已完成 · N 个步骤」并支持点开看内容；
    /// 运行中通过 <c>onStep</c> 增量推同样结构，**两处是同一份数据**，不各写一套。
    /// </summary>
    public IReadOnlyList<AgentStep> Trace { get; init; } = [];

    /// <summary>
    /// 本轮**真正落盘**的写批（journal 的 task_id，形如 <c>pane-20261109-191925:1</c>）。
    /// 界面「撤销」按钮按它从后往前逐个退——一轮里可能改了 3 批，退一批不等于全退。
    /// dry_run 与失败的批不会进来（没落盘就没有可撤的东西）。
    /// </summary>
    public IReadOnlyList<string> WriteBatches { get; init; } = [];

    /// <summary>本轮执行成功的 op 条数（各批 applied_ops 之和）。界面写「已应用 N 项修改」。</summary>
    public int AppliedOps { get; init; }

    /// <summary>其中覆盖了原有内容的 op 条数。0 时界面不必单独提。</summary>
    public int OverwroteOps { get; init; }

    /// <summary>true = 有写批的撤销快照被截断（超大区域），那批退不回来，别挂撤销按钮。</summary>
    public bool UndoTruncated { get; init; }

    /// <summary>true = 步数用完被强制收尾，reply 里是模型的"做到哪了"，不是完成任务。</summary>
    public bool OutOfSteps { get; init; }
}

/// <summary>
/// agent 循环：意图 → 模型 → tool_calls → 派给窗格 → 结果回灌 → 再问 → …… → 文字答复。
///
/// 三个刻意的设计：
/// 1. **依赖的是委托 <c>dispatch</c> 而不是 SSE**。所以整个循环能脱离 Excel 和网络单测——
///    这里最容易错的不是 IO，是"什么时候停、失败了怎么退"。
/// 2. **工具失败不是循环终止条件**。失败信封回灌给模型，让它自己改参数再试；只有额度用完才收尾。
///    模型看不到失败就会重复同一个错，看到了才有机会改。
/// 3. **need_confirm 会直接停**。拆掉覆盖确认之后它只剩两种情况——销毁结构的 op
///    （删表 / 删表行 / 删段 / 接受全部修订）和 break_links。这些不是模型能修的问题，
///    是"该去问人"；继续转等于绕过用户。
/// </summary>
public sealed class ChatRunner(IChatClient client, ToolRegistry registry, CoreLog log)
{
    /// <summary>一次工具调用从发出到窗格回传的上限。超过就当作窗格卡住。</summary>
    public static readonly TimeSpan ToolTimeout = TimeSpan.FromSeconds(60);

    /// <summary>模型自身错误（网络/5xx）的重试次数。与工具失败的三层重试是两回事。</summary>
    private const int ModelRetries = 2;

    /// <summary>
    /// 产出型工具：不动工作簿，但确实生成了用户能拿到的东西。
    /// 用户说"导出成 PDF"、模型调了 export_pdf 之后说"已导出"——那是真的，
    /// 不能按"零改动"多纠一轮。**以后新增产出型工具必须加进来**，否则每次用都会被误判。
    /// </summary>
    private static readonly HashSet<string> ProducingTools = new(StringComparer.Ordinal) { "export_pdf" };

    /// <summary>同一 (工具, 参数) 的只读调用第几次开始提醒。</summary>
    private const int RepeatWarnAt = 3;

    /// <summary>第几次直接停下。预算里 5 步读同一处，任务基本没救了。</summary>
    private const int RepeatStopAt = 5;

    /// <summary>
    /// 连续多少步"没有进展"时插一句提醒。
    ///
    /// 这跟 <see cref="RepeatStopAt"/> 是两件事：那个盯**同一个参数**被反复调用，
    /// 这个盯**整轮下来没有往前走**——模型每步都换一个小参数（换区域、换 offset、
    /// 换个说法再搜一次），旧的计数器永远停在 1，一路读到预算耗尽。
    /// 实测就撞上过：12 步全用来读四张表的明细，一次提醒都没触发。
    /// </summary>
    private const int StallNudgeAt = 4;

    /// <summary>连续多少步没有进展就中止。取 12 是为了给模型留足"改变策略"的余地。</summary>
    private const int StallAbortAt = 12;


    public async Task<ChatOutcome> RunAsync(
        string intent,
        string? context,
        Func<ToolCall, int, CancellationToken, Task<ToolEnvelope>> dispatch,
        Func<string, Task>? onLog,
        CancellationToken ct,
        string? model = null,
        IReadOnlyList<string>? seedImages = null,
        IReadOnlyList<ChatTurn>? history = null,
        string? host = null,
        Func<AgentStep, Task>? onStep = null)
    {
        var messages = new List<ChatMessage>
        {
            // 宿主决定提示词：Word 讲段落索引、Excel 讲 A1。混用等于让模型拿错寻址。
            ChatMessage.SystemPrompt(host == ToolHosts.Word
                ? Prompts.SystemPromptWordWith(context)
                : Prompts.SystemPromptWith(context)),
        };

        // 上一轮说过的话。没有它，用户说"再加个边框"时模型不知道"再加"的是哪块——
        // 窗格里有对话气泡、看起来是连续对话，模型那边其实是全新的。
        // 只铺文字：空内容跳过（模型只调工具不说话那种轮次，铺一条空 assistant 会 400）。
        if (history is { Count: > 0 })
        {
            foreach (var turn in history)
            {
                if (string.IsNullOrWhiteSpace(turn.Content)) continue;
                messages.Add(turn.FromAssistant
                    ? ChatMessage.AssistantSaid(turn.Content)
                    : ChatMessage.UserSays(turn.Content));
            }
        }

        // 预留的图片入口：图必须挂在 user 消息上（tool 角色只能放文本）。
        // 当前所有调用方都不传 seedImages，也没有工具产图（ADR-037），这段通常不触发。
        if (seedImages is { Count: > 0 })
        {
            messages.Add(ChatMessage.UserSees(intent, seedImages));
        }
        else
        {
            messages.Add(ChatMessage.UserSays(intent));
        }

        /* 历史太长就压一次。位置很关键：必须在"上下文定好、循环未开"之间——
         * 循环里再压会把刚发生的工具往返也折进摘要，模型立刻忘了自己刚查到什么。
         * 压完直接替换 messages 的内容而不是换引用：下面几千行都在这条 List 上 Add。 */
        var compaction = await ContextCompactor.CompactAsync(
            messages,
            async (digest, token) =>
            {
                var summaryTurn = await client.CompleteAsync(
                    [
                        ChatMessage.SystemPrompt(ContextCompactor.Instruction),
                        ChatMessage.UserSays(digest),
                    ],
                    tools: null,
                    model,
                    token);
                return summaryTurn.Content;
            },
            ct);
        if (compaction.Compacted && !ReferenceEquals(compaction.Messages, messages))
        {
            messages.Clear();
            messages.AddRange(compaction.Messages);
            await Log(onLog, $"历史压缩：折入 {compaction.FoldedCount} 条"
                + $"，{compaction.BeforeBytes / 1024}KB → {ContextCompactor.TotalBytes(messages) / 1024}KB");
        }

        var policy = new AgentPolicy();
        // 只给当前宿主那一套工具：Word 的段落索引与 Excel 的 A1 是两套寻址，
        // 混在一起模型必然拿错（Word 里调 read_range、Excel 里调 read_blocks）
        var tools = registry.BuildFunctionSchemas(host: host);
        var toolCalls = 0;
        var modelFailures = 0;

        // 有改动但还没跑 check：收尾时挂一条 warning。
        // 不阻断（阻断会让模型在"检查不通过"时反复横跳），但必须留痕——
        // "说完成前先复核"是铁律，桥要能指出它没做。
        var uncheckedChanges = false;

        // 真正落盘的写操作次数。dry_run 的"成功"不算——四个写工具都默认预演，
        // 把预演算成改动，等于让模型只跑一遍 dry_run 就能理直气壮说"已完成"。
        var mutationCount = 0;

        // 本轮是否产出过用户能拿到的东西（导出 PDF 这类）。产出 ≠ 改表，但确实干了活。
        var producedArtifact = false;

        // 是否已经因"声称改了但没改"纠正过一次。只纠一次，见下面的注释。
        var claimCorrected = false;
        var selectionCorrected = false;
        var emptyRetried = false;

        // 只读工具的重复调用计数，key = 工具名 + 参数原文。
        // **只统计只读**：写工具同参数调两次效果不同（"再插一行"是合理的），
        // 而只读工具参数一样、结果必然一样，重调纯属烧预算。
        // 按参数原文比而不是规范化后比：模型对同一个意图生成的参数串通常逐字相同，
        // 反过来做 JSON 规范化会引入"哪些字段算等价"的新判据，不划算。
        var repeats = new Dictionary<string, int>(StringComparer.Ordinal);

        /* 无进展检测（redundant-read guard）。
         *
         * 判据不是"参数是否相同"，而是"这一步有没有带来新信息"：
         *   1) 同一个 (工具, 参数) 输出的签名和上次一样 → 白读
         *   2) 换了个参数，但输出的签名在之前出现过 → 换了说法读同一块
         * 输出签名用内容哈希，不含参数——所以"用不同地址读到相同内容"也算冗余（比如
         * 两个区域都只有表头）。这类误判靠"连续 4 步才提醒"兜住，不靠判据更精确。
         */
        var readOutputHashes = new Dictionary<string, string>(StringComparer.Ordinal);
        var readOutputSigs = new HashSet<string>(StringComparer.Ordinal);
        var stallTurns = 0;

        /* 耗时拆账：模型往返 vs 工具执行。
         *
         * 为什么必须分开记：用户报"慢"的时候，这两者的处置完全相反——
         * 模型慢要减步数/缩上下文，工具慢要优化 COM 调用。以前只有一个总 elapsed，
         * 分不出是哪一半，只能猜。40 步 35 秒那次就是这么卡住的。 */
        long modelMs = 0;
        long toolMs = 0;

        /* 这次运行里有没有成功选中过。答复里说"已选中/已定位"必须有它兜底——
         * 用户看屏幕就知道选区在不在，说了没做比说错更伤信任。 */
        var selectionMade = false;

        /* 缓存命中统计。DeepSeek 每次响应会给 prompt_cache_hit_tokens / miss，
         * 累加起来就能看出"这轮任务有多少前缀是白算的"。
         * 别的供应商不给这两个字段，那就保持 null——**null（不知道）和 0（一次没命中）不是一回事**。 */
        long cacheHit = 0;
        long cacheMiss = 0;
        var anyCacheInfo = false;

        /* 步骤轨迹：界面上的「已完成 · N 个步骤」就是它。运行中每步推两次（开始 / 结束），
         * 结束时整份随 <see cref="ChatOutcome"/> 回去——页面对着它校正，少一条就补齐。 */
        var trace = new List<AgentStep>();

        /* token 用量：所有轮次累加，等于"这条回复总共花了多少"。
         * 供应商一次都不给就整份保持 null（界面据此不显示用量 chip），不塞假的 0。 */
        long promptTokens = 0;
        long completionTokens = 0;
        var anyUsage = false;

        /* 界面「撤销」按钮的数据源：本轮真正落盘的写批 + 改了几项 + 覆盖了几项。
         * 从工具信封的 detail 里汇总，而不是让页面自己解析步骤文本——
         * 文本是给人看的，字段才是给程序用的，两者混用迟早对不上。 */
        var writeBatches = new List<string>();
        var appliedOps = 0;
        var overwroteOps = 0;
        var undoTruncated = false;

        /// <summary>
        /// 记下这一批真正落盘的写操作，给界面的「已应用 N 项 · 撤销」用。
        ///
        /// 三个值都从工具信封的 <c>detail</c> 读，**不解析给人看的文本**：
        /// 文本是渲染结果、字段才是契约，混用迟早对不上。
        /// 只有 <c>applied_ops &gt; 0</c> 才记——dry_run 和零成功的批没有可撤的东西。
        /// </summary>
        void NoteWriteBatch(ToolEnvelope envelope)
        {
            if (envelope.Detail is not JsonObject detail) return;

            var applied = detail["applied_ops"] is JsonValue node && node.TryGetValue<int>(out var n) ? n : 0;
            if (applied <= 0) return;

            appliedOps += applied;
            overwroteOps += (detail["overwrote"] as JsonArray)?.Count ?? 0;

            if (detail["undo_truncated"]?.GetValue<bool>() == true) undoTruncated = true;

            /* 撤销批号：Word 优先用宿主撤销批号（能退结构性改动，ADR-050），
             * 没有才退回 journal 的 task_id。同一批只给一个批号——
             * 两个都发给面板，撤销按钮就会把同一批退两遍。 */
            var batch = detail[WordUndoUnit.HostIdKey]?.GetValue<string>();
            if (string.IsNullOrWhiteSpace(batch)) batch = detail["journal"]?.GetValue<string>();
            if (!string.IsNullOrWhiteSpace(batch)) writeBatches.Add(batch!);
        }

        /* 七个退出点原本各写一遍 ChatOutcome 的字段。加一个字段就要改七处，
         * 漏一处就是"某个分支上界面没有步骤/没有用量"——这种漏很难发现，所以收成一处。 */
        ChatOutcome Exit(ToolEnvelope reply, bool outOfSteps = false) => new()
        {
            Reply = reply,
            ToolCalls = toolCalls,
            ModelMs = modelMs,
            ToolMs = toolMs,
            CacheHitTokens = anyCacheInfo ? cacheHit : (long?)null,
            CacheMissTokens = anyCacheInfo ? cacheMiss : (long?)null,
            PromptTokens = anyUsage ? promptTokens : (long?)null,
            CompletionTokens = anyUsage ? completionTokens : (long?)null,
            Trace = trace,
            Steps = policy.Steps,
            OutOfSteps = outOfSteps,
            WriteBatches = writeBatches,
            AppliedOps = appliedOps,
            OverwroteOps = overwroteOps,
            UndoTruncated = undoTruncated,
        };

        while (true)
        {
            // 步数用完：不再给工具，让它老实交代做到哪一步
            var exhausted = policy.Exhausted;
            if (exhausted)
            {
                messages.Add(ChatMessage.UserSays(Prompts.OutOfSteps));
                await Log(onLog, "步数用完，要求模型收尾");
            }

            ModelTurn turn;
            var modelWatch = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                turn = await client.CompleteAsync(messages, exhausted ? null : tools, model, ct);
            }
            catch (ModelException ex) when (ex.Retryable && modelFailures < ModelRetries)
            {
                modelFailures++;
                await Log(onLog, $"模型调用失败（{ex.Code}），第 {modelFailures}/{ModelRetries} 次重试");
                continue;
            }
            catch (ModelException ex)
            {
                return Exit(ToolEnvelope.Failure(
                    ErrorCodes.Internal,
                    $"模型调用失败：{ex.Message}",
                    ex.Retryable ? "稍后重试" : "检查 key / 端点 / 模型名配置",
                    new JsonObject { ["code"] = ex.Code }));
            }
            finally
            {
                modelWatch.Stop();
                modelMs += modelWatch.ElapsedMilliseconds;
            }

            if (turn.CacheHitTokens is int hit)
            {
                cacheHit += hit;
                anyCacheInfo = true;
            }

            if (turn.CacheMissTokens is int miss)
            {
                cacheMiss += miss;
                anyCacheInfo = true;
            }

            // 同一轮里也累加 token 总量：多步任务的"这条回复花了多少"必须是全部轮次之和，
            // 只报最后一轮会把最贵的那几步漏掉。
            if (turn.PromptTokens is int promptIn)
            {
                promptTokens += promptIn;
                anyUsage = true;
            }

            if (turn.CompletionTokens is int promptOut)
            {
                completionTokens += promptOut;
                anyUsage = true;
            }

            if (!turn.WantsTools)
            {
                /* 空结果自动重试 1 次。空 assistant 文本直接收尾会留下
                 * 一条没有内容的气泡，下一轮又拿它当上下文，越聊越糊（他们踩过的坑）。
                 * 只重试一次、步数用尽时不重试——不设上限会变成死循环。 */
                if (string.IsNullOrWhiteSpace(turn.Content) && !emptyRetried && !exhausted)
                {
                    emptyRetried = true;
                    await Log(onLog, "模型返回空内容，自动重试 1 次");
                    messages.Add(ChatMessage.UserSays(Prompts.EmptyReplyRetry));
                    continue;
                }

                var claimed = ClaimDetector.SaysItChanged(turn.Content);
                var worked = mutationCount > 0 || producedArtifact;

                // 没干活 + 声称改了 = 最伤信任的一种错：用户会以为表已经动了，直到某天打开看到原样。
                // **只纠一次**。判据是纯文本的，难免有 false positive（"这表查好了"之类），
                // 纠一次的代价是多一轮调用；不设上限则会变成死循环，代价是任务永远不结束。
                if (claimed && !worked && !claimCorrected && !exhausted)
                {
                    claimCorrected = true;
                    await Log(onLog, "答复声称已改动但本轮零写入，要求重做");
                    messages.Add(ChatMessage.AssistantSaid(turn.Content, null, turn.ReasoningContent));
                    messages.Add(ChatMessage.UserSays(Prompts.ClaimCorrection));
                    continue;
                }

                /* "已选中 / 已定位"是另一类声称：它对应的工具是 select_range，不是写操作。
                 * 同样只纠一次——判据是文本规则，宁可漏判一次也别把正常答复逼成乱调工具。 */
                var claimedSelection = ClaimDetector.SaysItSelected(turn.Content);

                if (claimedSelection && !selectionMade && !selectionCorrected && !exhausted)
                {
                    selectionCorrected = true;
                    await Log(onLog, "答复声称已选中但本轮没调 select_range，要求改正");
                    messages.Add(ChatMessage.AssistantSaid(turn.Content, null, turn.ReasoningContent));
                    messages.Add(ChatMessage.UserSays(Prompts.SelectionCorrection));
                    continue;
                }

                // 纠过还不改、或者已经没步数了：不能静默放过，必须在答复上留痕让用户知道
                var unverified = claimed && !worked;
                var unverifiedSelection = claimedSelection && !selectionMade;

                var warns = new List<string>();
                if (uncheckedChanges) warns.Add("unchecked_changes");
                if (unverified) warns.Add("unverified_claim");
                if (unverifiedSelection) warns.Add("unverified_selection");

                // 撞到预算上限的收尾**不是完成**。原来这里不给任何标记，界面看起来
                // 和正常答完一模一样——用户直到打开表发现没动静才知道没做完。
                if (exhausted) warns.Add("out_of_steps");

                /* 被输出上限截断的答复必须自己说出来。`finish_reason=length` 意味着
                 * 模型话没说完就被掐了，直接当正常答复回给用户，他看到的是一句半截话；
                 * 推理模型还会有"预算全烧在思考上、一个字都没有"的情形，
                 * 那时只回一句「没有返回内容」更像是插件坏了。 */
                var truncated = string.Equals(turn.FinishReason, "length", StringComparison.OrdinalIgnoreCase);
                if (truncated) warns.Add("truncated");

                var replyText = string.IsNullOrWhiteSpace(turn.Content) ? Prompts.NoReply : turn.Content!;
                if (truncated) replyText = replyText + "\n\n" + Prompts.TruncatedNote;

                return Exit(ToolEnvelope.Success(
                    "chat",
                    [replyText],
                    new JsonObject
                    {
                        // 报**全程合计**而不是最后一轮：任务跑了 8 步、最后一轮只有几百 token 时，
                        // 只报最后一轮会让"这条回复多贵"看起来便宜一个量级。
                        ["prompt_tokens"] = anyUsage ? promptTokens : null,
                        ["completion_tokens"] = anyUsage ? completionTokens : null,
                        ["cache_hit_tokens"] = anyCacheInfo ? cacheHit : null,
                        ["cache_miss_tokens"] = anyCacheInfo ? cacheMiss : null,
                        ["unchecked_changes"] = uncheckedChanges,
                        ["unverified_claim"] = unverified,
                        ["unverified_selection"] = unverifiedSelection,
                        ["truncated"] = truncated,
                    },
                    warns.Count > 0 ? warns : null),
                    exhausted);
            }

            // 已经要求它收尾，它还要调工具 —— **必须在这里断开**。
            // 否则外层 while 会一直转：预算已空 → 每次调用都被 TryConsume 拒绝 → 永远出不去。
            // （这条是被一个"跑不完"的测试逼出来的，不是推演出来的。）
            if (exhausted)
            {
                log.Warn("步数用完但模型仍要调工具，强制收尾");
                return Exit(
                    ToolEnvelope.Failure(
                        ErrorCodes.Timeout,
                        $"用完 {(int)policy.MaxSteps} 步预算仍未完成任务" + (turn.Content is null ? "" : $"；模型最后说：{turn.Content}"),
                        "把任务拆小一点再试，或先手动把表状态看清楚",
                        new JsonObject { ["steps"] = policy.Steps, ["tool_calls"] = toolCalls },
                        ["step_budget_exhausted"]),
                    outOfSteps: true);
            }

            // 思维链必须一起带上：带 tools 的请求里官方要求原样回传，缺了第二轮会 400
            messages.Add(ChatMessage.AssistantSaid(turn.Content, turn.ToolCalls.ToList(), turn.ReasoningContent));

            // 这一轮有没有往前走：写过 = 有；全是读的话再看这些读是不是在重复
            var mutatedThisTurn = false;
            var redundantThisTurn = false;

            foreach (var call in turn.ToolCalls)
            {
                if (!policy.TryConsume())
                {
                    // 预算在批次中途用完：剩下的调用不执行，回灌一条说明让模型知道
                    messages.Add(ChatMessage.ToolResult(call.Id,
                        """{"ok":false,"code":"internal","message":"步数预算已用完，本次调用未执行"}"""));
                    continue;
                }

                toolCalls++;
                await Log(onLog, $"调用 {call.Name}（第 {toolCalls} 次）");

                /* 界面上的步骤行（「已完成 · N 个步骤」里的一行）就在这里产生。
                 * 先推一条 running（沙漏转起来），执行完推同一条的终态（图标换勾/叉）。
                 * 标题与摘要都从 StepTitles 出，界面不自己拼词。 */
                var described = StepTitles.Describe(call.Name, call.ArgumentsJson);
                var step = new AgentStep
                {
                    Index = trace.Count,
                    Tool = call.Name,
                    Title = described.Title,
                    Args = described.Args,
                };
                await EmitStep(onStep, step);

                var toolWatch = System.Diagnostics.Stopwatch.StartNew();
                ToolEnvelope envelope;

                /* 参数坏掉的三种（被截断 / 缺必填 / 数字加了引号）在派发前就拦。
                 * 直接丢给工具只会得到一句"反序列化失败"，模型看不出该改什么，
                 * 于是原样再发一遍——白烧一轮，还容易进死循环（这三种各写一条回执）。 */
                var verdict = ToolArgumentCheck.Inspect(tools, call);
                try
                {
                    if (verdict.Problem is not null)
                    {
                        await Log(onLog, $"  ↳ 参数不合格：{verdict.Problem.Message}");
                        envelope = ToolEnvelope.Failure(
                            ErrorCodes.InvalidArgs,
                            verdict.Problem.Message,
                            verdict.Problem.Suggestion,
                            verdict.Problem.Detail,
                            ["arguments_rejected"]);
                    }
                    else
                    {
                        envelope = await dispatch(verdict.Call, toolCalls - 1, ct);
                    }
                }
                finally
                {
                    toolWatch.Stop();
                    toolMs += toolWatch.ElapsedMilliseconds;
                }

                step = step with
                {
                    Status = envelope.Ok ? AgentStepStatus.Done : AgentStepStatus.Error,
                    Output = StepTitles.Output(envelope),
                    Ms = toolWatch.ElapsedMilliseconds,
                };
                trace.Add(step);
                await EmitStep(onStep, step);

                if (envelope.Ok && string.Equals(call.Name, "select_range", StringComparison.Ordinal))
                {
                    selectionMade = true;
                }

                messages.Add(ChatMessage.ToolResult(call.Id, Compact(envelope)));

                if (envelope.Ok)
                {
                    // 写工具"成功"不等于"改过"：apply_ops / write_range / set_formula /
                    // clear_range 都默认 dry_run=true，预演成功一个格子都没动。
                    if (registry.Find(call.Name)?.Mutating == true && WroteForReal(call))
                    {
                        mutationCount++;
                        mutatedThisTurn = true;
                        uncheckedChanges = true;
                        NoteWriteBatch(envelope);
                    }
                    else if (call.Name is "check_workbook" or "check_document") uncheckedChanges = false;

                    if (ProducingTools.Contains(call.Name)) producedArtifact = true;

                    // 预留：若将来某工具真产出渲染图（detail.images），塞回对话让模型看见。
                    // ADR-037 之后当前没有任何工具会写 detail.images，这条分支不触发；
                    // 提示词已明确告知「没有看图能力」，别在别处把承诺加回来。
                    // tool 角色只能放文本，所以必须另起一条 user 消息带图。
                    var images = LoadImages(envelope, out var imageNote);
                    if (images.Count > 0) messages.Add(ChatMessage.UserSees(imageNote, images));

                    if (registry.Find(call.Name)?.Mutating == false && !ProducingTools.Contains(call.Name))
                    {
                        var key = call.Name + "|" + (call.ArgumentsJson ?? string.Empty);
                        var previous = repeats.TryGetValue(key, out var seen) ? seen : 0;
                        var times = repeats[key] = previous + 1;

                        if (times >= RepeatStopAt)
                        {
                            await Log(onLog, $"停止：{call.Name} 用同样的参数调了 {times} 次");
                            return Exit(ToolEnvelope.Failure(
                                ErrorCodes.RepeatedCalls,
                                $"{call.Name} 用完全相同的参数调了 {times} 次，再调结果也一样",
                                "换参数（换区域 / 换工作表 / 换 offset），或者基于已经拿到的结果直接回答",
                                new JsonObject
                                {
                                    ["tool"] = call.Name,
                                    ["times"] = times,
                                    ["args"] = call.ArgumentsJson,
                                },
                                [ErrorCodes.RepeatedCalls]));
                        }

                        // 提醒一次就够：说得越多，模型越容易把它当成失败而不是提醒
                        if (times == RepeatWarnAt)
                        {
                            messages.Add(ChatMessage.UserSays(Prompts.RepeatWarning(call.Name, times)));
                        }

                        /* 这一步有没有带来新信息。两个判据都看**输出**，不看参数：
                         *   - 同样的调用，输出签名和上次一样 → 白读
                         *   - 换了参数，输出签名却是之前见过的 → 换了说法读同一块
                         * 第二条是本轮新增的关键能力：旧计数器只认"参数完全相同"，
                         * 模型把区域从 A1:F30 改成 A1:F31 就绕过去了。 */
                        var sig = Signature(Compact(envelope));
                        var sameAsLast = readOutputHashes.TryGetValue(key, out var lastOut) && lastOut == sig;

                        if (sameAsLast || readOutputSigs.Contains(sig)) redundantThisTurn = true;

                        readOutputHashes[key] = sig;
                        readOutputSigs.Add(sig);
                    }
                }

                if (envelope.Ok) continue;

                /* 失败详情必须落日志：以前只记"调用 apply_ops（第 3 次）"，
                 * 于是"哪一步白花了一轮"只能靠猜。语法错最贵——它是同一批重写一遍，
                 * 看到具体字段名才知道是提示词漏讲还是模型手滑。 */
                await Log(onLog, $"  ↳ {call.Name} 失败 {envelope.Code}：{Clip(envelope.Message, 120)}");

                // need_confirm 是"去问人"，循环到此为止，把话带给用户。
                // 覆盖类已经不问人了（ADR-049），走到这里说明是销毁结构或断链——确实该停。
                if (envelope.Code == ErrorCodes.NeedConfirm)
                {
                    log.Info("停止循环：需要用户确认");
                    return Exit(envelope with { Op = "chat" });
                }

                if (!policy.RecordFailure(envelope.Code, out var reason))
                {
                    await Log(onLog, $"停止：{reason}");
                    return Exit(ToolEnvelope.Failure(
                        envelope.Code ?? ErrorCodes.Internal,
                        envelope.Message ?? "工具执行失败",
                        envelope.Suggestion,
                        envelope.Detail,
                        envelope.Warnings));
                }

                await Log(onLog, reason);
            }

            // ── 轮末结算：这一轮到底有没有往前走 ──
            if (mutatedThisTurn)
            {
                // 真写过东西就是进展，之前的冗余记录一笔勾销。
                // 不这么做的话，"改一处 → 看一眼 → 再改"这种正常节奏会被误判成原地打转。
                readOutputHashes.Clear();
                readOutputSigs.Clear();
                stallTurns = 0;
            }
            else if (redundantThisTurn)
            {
                stallTurns++;

                if (stallTurns == StallNudgeAt)
                {
                    await Log(onLog, $"连续 {stallTurns} 步没有新信息，提醒模型停止收集");
                    messages.Add(ChatMessage.UserSays(Prompts.StallNudge(stallTurns)));
                }

                if (stallTurns >= StallAbortAt)
                {
                    await Log(onLog, $"停止：连续 {stallTurns} 步没有新进展");
                    return Exit(ToolEnvelope.Failure(
                        ErrorCodes.RepeatedCalls,
                        $"连续 {stallTurns} 步工具调用都在读已经读过的内容，工作簿一点没动",
                        "把任务拆小一点（一次只做一张表），或者你先把要读的区域框好再让我做",
                        new JsonObject
                        {
                            ["stall_turns"] = stallTurns,
                            ["steps"] = policy.Steps,
                            ["tool_calls"] = toolCalls,
                        },
                        [ErrorCodes.RepeatedCalls]));
                }
            }
            else
            {
                stallTurns = 0;
            }
        }
    }

    /// <summary>
    /// 回灌给模型的工具结果。压缩字段名（长 key 在 12 步里会重复十几次），
    /// 但**保留 detail.tsv**——模型下一步要靠它判断数据长什么样。
    /// </summary>
    /// <summary>单轮最多塞几张图。多了既贵又没必要——前几页够判断排版。</summary>
    private const int MaxImagesPerTurn = 2;

    /// <summary>
    /// 单张 PNG 上限（2MB），原值来自已退役 Bridge 的 PdfRenderer。
    /// ADR-037 决定不做 PDF→PNG：当前无产图方，这两个常量与 LoadImages 属于**预留管道**，
    /// 保留是为了将来若重启该能力不必重搭回灌；提示词与 export_pdf 描述均已写明「没有看图能力」。
    /// </summary>
    private const long MaxImageBytes = 2L * 1024 * 1024;

    /// <summary>
    /// 从工具结果的 <c>detail.images</c>（绝对路径数组）读出 PNG 并转成 data URL。
    /// 超过大小上限的跳过并在提示里说明——静默丢图会让模型以为"根本没有图"。
    /// </summary>
    private static List<string> LoadImages(ToolEnvelope envelope, out string note)
    {
        note = string.Empty;
        var urls = new List<string>();

        if (envelope.Detail?["images"] is not JsonArray paths) return urls;

        var skipped = 0;
        foreach (var node in paths.Take(MaxImagesPerTurn))
        {
            var path = node?.GetValue<string>();
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;

            if (new FileInfo(path).Length > MaxImageBytes)
            {
                skipped++;
                continue;
            }

            urls.Add("data:image/png;base64," + Convert.ToBase64String(File.ReadAllBytes(path)));
        }

        if (urls.Count == 0) return urls;

        var truncated = envelope.Detail?["truncated"]?.GetValue<bool>() == true;
        note = $"上面导出了当前工作簿的渲染图（共 {paths.Count} 页"
            + (truncated ? "，只渲染了前几页" : "")
            + "）。**先看图再下结论**：确认格式/加粗/列宽有没有达到用户要的效果，有没有哪一行看起来被弄花了。"
            + (skipped > 0 ? $"（{skipped} 张图太大已跳过）" : "");

        return urls;
    }

    public static string Compact(ToolEnvelope envelope)
    {
        var node = new JsonObject { ["ok"] = envelope.Ok };

        if (envelope.Ok)
        {
            if (envelope.Plan is { Count: > 0 }) node["plan"] = new JsonArray(envelope.Plan.Select(p => (JsonNode)JsonValue.Create(p)!).ToArray());
        }
        else
        {
            node["code"] = envelope.Code;
            node["message"] = envelope.Message;
            if (envelope.Suggestion is not null) node["fix"] = envelope.Suggestion;
        }

        if (envelope.Detail is not null) node["detail"] = envelope.Detail.DeepClone();
        if (envelope.Warnings is { Count: > 0 })
        {
            node["warnings"] = new JsonArray(envelope.Warnings.Select(w => (JsonNode)JsonValue.Create(w)!).ToArray());
        }

        return node.ToJsonString(JsonConfig.Options);
    }

    /// <summary>
    /// 这次调用是不是真的动了工作簿。
    /// 写工具的 <c>dry_run</c> 默认 **false**（ADR-025：规划阶段本来就不动手，不需要模型多跑一趟），
    /// 所以判据是**有没有显式传 dry_run=true**：传了才是预演，没传就是真写。
    /// 参数解析不出来时当作"没写"——宁可多纠一轮，也不要放过一次空口承诺。
    /// </summary>
    public static bool WroteForReal(ToolCall call)
    {
        if (string.IsNullOrWhiteSpace(call.ArgumentsJson)) return false;

        try
        {
            var node = JsonNode.Parse(call.ArgumentsJson)?["dry_run"];
            if (node is null) return true;                                     // 没传 = 默认执行
            if (node is JsonValue value && value.TryGetValue<bool>(out var dryRun)) return !dryRun;
            return false;                                                      // 类型不对 → 绑定会失败，不算改过
        }
        catch (JsonException)
        {
            return false;
        }
    }

    private static Task Log(Func<string, Task>? onLog, string message) => onLog?.Invoke(message) ?? Task.CompletedTask;

    /// <summary>
    /// 把一条步骤推给界面。**回调失败不能拖垮对话**：面板可能正在关、WebView2 的
    /// Post 会抛——那不该让一次已经跑了一半的任务整体失败。
    /// </summary>
    private async Task EmitStep(Func<AgentStep, Task>? onStep, AgentStep step)
    {
        if (onStep == null) return;

        try { await onStep(step); }
        catch (Exception ex) { log.Warn("步骤事件回调失败：" + ex.Message); }
    }

    /// <summary>日志里的一行不能是整篇 detail——jsonl 会被它撑爆，人也读不下去。</summary>
    private static string Clip(string? text, int max)
    {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        return text!.Length <= max ? text : text.Substring(0, max) + "…";
    }

    /// <summary>
    /// 工具输出的内容签名（FNV-1a）。只用长度 + 32 位哈希：
    /// 比的是"两次读是不是同一份东西"，不需要抗碰撞——同一进程内、几百次调用，
    /// 撞一次最多是多算一步冗余，后面还有"连续 4 步才提醒"兜着。
    /// </summary>
    private static string Signature(string text)
    {
        unchecked
        {
            var hash = 0x811c9dc5u;

            foreach (var ch in text)
            {
                hash = (hash ^ ch) * 0x01000193u;
            }

            return text.Length.ToString(CultureInfo.InvariantCulture)
                + ":"
                + hash.ToString("x8", CultureInfo.InvariantCulture);
        }
    }
}
