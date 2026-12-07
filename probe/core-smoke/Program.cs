using System.Reflection;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Model;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core;
using OfficeAI.Core.Guides;
using OfficeAI.Core.Model;
using OfficeAI.Core.Skills;
using OfficeAI.Core.Tools;

internal static class Program
{
    private static int _failed;

    private static void Check(string name, bool ok, string detail = "")
    {
        Console.WriteLine((ok ? "  ok   " : "  FAIL ") + name + (detail.Length > 0 ? " | " + detail : ""));
        if (!ok) _failed++;
    }

    private static int Main()
    {
        // 1) snake_case 契约没因为 net472 丢掉
        var json = CoreJson.Serialize(new { TaskId = "t1", ApiSet = "x" });
        Check("snake_case", json.Contains("\"task_id\":\"t1\"") && json.Contains("\"api_set\":\"x\""), json);

        // 2) 提示词逐字保留 + 上下文拼接
        Check("prompts", Prompts.SystemPrompt.Contains("八条铁律")
                         && Prompts.SystemPromptWord.Contains("段落索引")
                         && Prompts.SystemPromptWith("现场").Contains("## 当前上下文"));

        // 3) 配置校验（extra_body 坏 JSON 必须拦住）
        Check("extra_body", ModelConfig.ValidateExtraBody("{bad") != null
                            && ModelConfig.ValidateExtraBody("{\"thinking\":{\"type\":\"disabled\"}}") == null);

        // 4) 供应商预设
        Check("suppliers", SupplierPresets.All.Length == 7
                           && SupplierPresets.GuessId("https://api.deepseek.com/v1") == "deepseek");

        // 5) Journal 往返 + 逆序恢复（项目技术心脏，必须验）
        var dir = Path.Combine(Path.GetTempPath(), "officeai-core-smoke-" + Guid.NewGuid().ToString("N"));
        try
        {
            var journal = new Journal(dir);
            var detail = new JsonObject
            {
                ["undo_records"] = new JsonArray
                {
                    new JsonObject
                    {
                        ["op"] = "set_values", ["address"] = "A1",
                        ["before"] = new JsonObject
                        {
                            ["values"] = new JsonArray(new JsonArray(JsonValue.Create("first"))),
                        },
                    },
                    new JsonObject
                    {
                        ["op"] = "set_values", ["address"] = "A2",
                        ["before"] = new JsonObject
                        {
                            ["values"] = new JsonArray(new JsonArray(JsonValue.Create("second"))),
                        },
                    },
                },
            };

            var written = journal.Append("task-smoke", "apply_ops", detail);
            var plan = journal.PlanUndo("task-smoke");

            Check("journal_append", written == 2, "written=" + written);
            Check("journal_exists", journal.Exists("task-smoke"));
            Check("journal_plan", plan.Records == 2 && plan.Ops.Count == 2 && plan.Tool == "apply_ops",
                $"records={plan.Records} ops={plan.Ops.Count} tool={plan.Tool}");
            Check("journal_reverse", plan.Ops.Count == 2
                                     && plan.Ops[0]["address"]?.GetValue<string>() == "A2",
                plan.Ops.Count > 0 ? plan.Ops[0]["address"]?.GetValue<string>() ?? "" : "");
            Check("journal_no_skipped", plan.Skipped.Count == 0);
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch (Exception) { }
        }

        // 6) 工具 schema：required 集合必须与契约里的 required 修饰符逐一对得上。
        //
        // 这条是 net472 适配里最容易静默出错的点：Bridge 用 NullabilityInfoContext 判必填，
        // net472 没有这个 API，改成读 required 特性 + [Nullable] 特性。**判据不能自己证自己**——
        // 期望值用另一条路径算（直接扫 RequiredMemberAttribute），两边不一致就说明有漏。
        var registry = ToolRegistry.CreateDefault();
        var tools = registry.ForHost(null);

        // 33 个注册项 = Excel 专有 25 + Word 专有 6 + Host=any 2（undo / load_guide）。
        // ADR-034 把 load_guide 也改成 any；ADR-043 的 P2 又给 Excel 加了外链三件套，
        // 所以按 host 展开是 27 / 8（共用项两边都算一次）。
        Check("tools_registered", tools.Count == 33, "count=" + tools.Count);
        Check("tools_by_host",
            registry.ForHost("excel").Count == 27 && registry.ForHost("word").Count == 8,
            "excel=" + registry.ForHost("excel").Count + " word=" + registry.ForHost("word").Count);

        var mismatch = new List<string>();
        foreach (var descriptor in tools)
        {
            var schema = ToolRegistry.BuildParametersSchema(descriptor.ArgsType);
            var actual = (schema["required"] as JsonArray)?
                .Select(n => n!.GetValue<string>()).OrderBy(x => x, StringComparer.Ordinal).ToList()
                ?? new List<string>();

            var expected = descriptor.ArgsType
                .GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanWrite)
                .Where(p => (Nullable.GetUnderlyingType(p.PropertyType) is null && p.PropertyType.IsValueType)
                    || p.GetCustomAttributesData().Any(a =>
                        a.AttributeType.FullName == "System.Runtime.CompilerServices.RequiredMemberAttribute"))
                .Select(p => JsonConfig.Options.PropertyNamingPolicy!.ConvertName(p.Name))
                .OrderBy(x => x, StringComparer.Ordinal)
                .ToList();

            if (!actual.SequenceEqual(expected))
            {
                mismatch.Add(descriptor.Name + ": actual=[" + string.Join(",", actual)
                    + "] expected=[" + string.Join(",", expected) + "]");
            }
        }

        Check("schema_required_parity", mismatch.Count == 0, string.Join(" | ", mismatch));

        // 7) 三张已知答案：全可空 / 两必填 / 一必填。全部靠反射参数猜错的概率很低。
        var readRange = ToolRegistry.BuildParametersSchema(typeof(ReadRangeArgs));
        Check("schema_read_range_no_required", readRange["required"] is null, readRange.ToJsonString());

        var writeRange = ToolRegistry.BuildParametersSchema(typeof(WriteRangeArgs));
        var writeRangeRequired = (writeRange["required"] as JsonArray)?
            .Select(n => n!.GetValue<string>()).OrderBy(x => x, StringComparer.Ordinal).ToList()
            ?? new List<string>();
        Check("schema_write_range_required", writeRangeRequired.Count == 2
            && writeRangeRequired.Contains("address") && writeRangeRequired.Contains("values"),
            string.Join(",", writeRangeRequired));

        var applyOps = ToolRegistry.BuildParametersSchema(typeof(ApplyOpsArgs));
        Check("schema_apply_ops_required",
            (applyOps["required"] as JsonArray)?.Any(n => n!.GetValue<string>() == "ops") == true,
            applyOps.ToJsonString());

        // 8) snake_case 字段名 + additionalProperties:false（与"拒收未知字段"同一口径）
        Check("schema_naming",
            readRange["properties"]?["max_rows"] is not null
            && readRange["properties"]?["offset"] is not null
            && readRange["additionalProperties"]?.GetValue<bool>() == false,
            readRange.ToJsonString());

        // 9) 声称校验（正则逐字未改，这里校准的是"完成态 vs 否定 vs 解释句"三类边角）
        Check("claim_detector",
            ClaimDetector.SaysItChanged("已经把 A1 加粗了")
            && ClaimDetector.SaysItChanged("选区已设置为百分比格式")
            && !ClaimDetector.SaysItChanged("还没有修改")
            && !ClaimDetector.SaysItChanged("请先加粗 B2:B3 才能看清")
            && !ClaimDetector.SaysItChanged("已完成检查"),
            "claimed/denied/explain 三类边界");

        // 10) 重试策略：need_confirm 不能自动重试，参数错归语法层
        Check("agent_policy",
            !AgentPolicy.IsRetryable(ErrorCodes.NeedConfirm)
            && !AgentPolicy.IsRetryable(ErrorCodes.CellLocked)
            && AgentPolicy.Classify(ErrorCodes.InvalidArgs) == FailureLayer.Syntax
            && AgentPolicy.Classify(ErrorCodes.SheetNotFound) == FailureLayer.Semantic,
            "");

        // 11) TSV 转义顺序：反斜杠必须先转，否则 \t 会被读成制表符
        Check("tsv_escape",
            Tsv.EscapeCell("a\tb") == "a\\tb"
            && Tsv.EscapeCell("a\\tb") == "a\\\\tb"
            && Tsv.EscapeCell("l1\r\nl2") == "l1\\nl2",
            Tsv.EscapeCell("a\\tb"));

        // 12) 步数预算：40 不是拍的，是"读 4 张表用光 12 步"逼出来的
        Check("max_steps_budget", AgentPolicy.DefaultMaxSteps == 40,
            "steps=" + AgentPolicy.DefaultMaxSteps);

        // 13) 无进展检测：**换参数**读到同样的内容，第 4 步提醒、第 12 步中止。
        //
        // 这条复现的是真机事故：模型把区域从 A1 换到 A2、A3，每步参数都不同，
        // 原来那个"同参数计数"永远停在 1，一句提醒都没有，预算照样被读光。
        var stallLog = new List<string>();
        var stallOutcome = RunLoop(
            new ScriptedClient(AgentPolicy.DefaultMaxSteps + 5,
                i => new ToolCall("c" + i, "read_range", "{\"address\":\"A" + i + ":B" + i + "\"}")),
            (call, _, _) => Task.FromResult(ToolEnvelope.Success(call.Name, ["同一份内容"])),
            stallLog);

        var stallTurns = stallOutcome.Reply.Detail?["stall_turns"]?.GetValue<int>() ?? -1;
        Check("stall_abort",
            stallOutcome.Reply.Code == ErrorCodes.RepeatedCalls && stallTurns == 12,
            $"code={stallOutcome.Reply.Code} stall_turns={stallTurns} steps={stallOutcome.Steps}");
        Check("stall_nudge", stallLog.Any(l => l.Contains("没有新信息")),
            string.Join(" | ", stallLog));

        // 14) 撞预算上限的收尾要留痕：否则界面看起来和正常答完一模一样
        var limitLog = new List<string>();
        var limitOutcome = RunLoop(
            new ScriptedClient(AgentPolicy.DefaultMaxSteps,
                i => new ToolCall("c" + i, "read_range", "{\"address\":\"A" + i + ":B" + i + "\"}")),
            // 每步给不同内容 → 不触发无进展检测，一路跑到预算上限
            (call, _, _) => Task.FromResult(ToolEnvelope.Success(call.Name, ["内容 " + Guid.NewGuid().ToString("N")])),
            limitLog);

        Check("out_of_steps_warning",
            limitOutcome.OutOfSteps
            && limitOutcome.Reply.Warnings?.Contains("out_of_steps") == true,
            $"exhausted={limitOutcome.OutOfSteps} warns={string.Join(",", limitOutcome.Reply.Warnings ?? new List<string>())}");

        // 15) 测试连接的解析：/models 的响应形状。断网也能验，不依赖真实请求——
        //     网络那一段已经由 GET /models 单独确认过，这里只验"拿到 JSON 之后对不对"。
        var parsedModels = ModelProbe.ParseModels(
            "{\"data\":[{\"id\":\"b-model\"},{\"id\":\"a-model\"},{\"id\":\"\"},{\"x\":1}]}");
        Check("probe_parse_models",
            parsedModels.Length == 2 && parsedModels[0] == "a-model" && parsedModels[1] == "b-model",
            string.Join(",", parsedModels));
        Check("probe_parse_garbage", ModelProbe.ParseModels("not json").Length == 0);

        // 16) 附件：落盘 → 分页读（按 id，也按文件名）→ 找不到要有话说。
        //     进程内没有上传通道，但落盘形状和分页语义必须和原版一致，
        //     否则模型在新的宿主里"不会读附件"了。
        var attachDir = Path.Combine(Path.GetTempPath(), "officeai-smoke-attach-" + Guid.NewGuid().ToString("N"));
        try
        {
            var files = new Attachments(attachDir);
            var content = new string('字', 30000);
            var saved = files.Save("预算.csv", content);

            Check("attach_save", saved.Chars == 30000 && files.List().Count == 1,
                $"chars={saved.Chars} count={files.List().Count}");

            var page1 = files.Read(saved.Id, 0, 20000);
            var page2 = files.Read("预算.csv", 20000, 20000);

            Check("attach_page",
                page1.Ok
                && page1.Detail!["returned_chars"]!.GetValue<int>() == 20000
                && page1.Detail["next_offset"]!.GetValue<int>() == 20000
                && page2.Ok
                && page2.Detail!["returned_chars"]!.GetValue<int>() == 10000
                && page2.Detail["truncated"]!.GetValue<bool>() == false,
                $"p1={page1.Detail?["returned_chars"]} p2={page2.Detail?["returned_chars"]}");

            var missing = files.Read("不存在.csv", 0, 100);
            Check("attach_missing", !missing.Ok && (missing.Error ?? "").Contains("找不到"),
                missing.Error ?? "");
        }
        finally
        {
            try { Directory.Delete(attachDir, true); } catch (Exception) { }
        }

        // 17) 按需指南：13 份（Excel 8 + Word 5）都要能读到，且按宿主分发。
        //     这一条防的是"指南文件没打进程序集"——资源名写错时 GetManifestResourceStream
        //     返回 null，load_guide 会静默变成空字符串，模型看到一个空指南还以为自己读过了。
        var excelGuides = GuideCatalog.NamesFor(ToolHosts.Excel);
        var wordGuides = GuideCatalog.NamesFor(ToolHosts.Word);
        Check("guide_catalog", excelGuides.Count == 8 && wordGuides.Count == 5,
            "excel=" + string.Join(",", excelGuides) + " word=" + string.Join(",", wordGuides));

        var guideProblems = new List<string>();
        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            foreach (var name in GuideCatalog.NamesFor(host))
            {
                var body = GuideCatalog.Read(name, host);
                if (body is null || body.Length < 300) guideProblems.Add(name + ":" + (body?.Length ?? 0));
            }
        }

        Check("guide_content", guideProblems.Count == 0,
            guideProblems.Count == 0 ? "13 份都有正文" : string.Join(",", guideProblems));

        var loaded = GuideCatalog.Load(new[] { "writing", "pivot" }, ToolHosts.Excel, out var missingGuides);
        Check("guide_load",
            missingGuides.Count == 0
            && loaded.Contains("fill_range")
            && loaded.Contains("create_pivot")
            && loaded.Contains("# 指南：writing")
            && !loaded.Contains("{{OPS}}")
            && !loaded.Contains("{{FIELDS}}"),
            $"missing={missingGuides.Count} len={loaded.Length}");

        var unknown = GuideCatalog.Load(new[] { "../etc/passwd", "不存在" }, ToolHosts.Excel, out var missingUnknown);
        Check("guide_reject_unknown",
            unknown.Length == 0 && missingUnknown.Count == 2,
            string.Join(",", missingUnknown));

        // 跨宿主必须读不到：Excel 里出现 word_writing 会把段落索引塞进 A1 的世界
        var cross = GuideCatalog.Load(new[] { "word_writing" }, ToolHosts.Excel, out var missingCross);
        Check("guide_host_isolation",
            cross.Length == 0 && missingCross.Count == 1,
            $"len={cross.Length} missing={string.Join(",", missingCross)}");

        // Word 指南也要能渲染出契约生成的 op 表 / 字段表
        var wordLoaded = GuideCatalog.Load(new[] { "word_writing", "word_formatting", "word_page" },
            ToolHosts.Word, out var missingWord);
        Check("guide_word_render",
            missingWord.Count == 0
            && wordLoaded.Contains("set_paragraph_text")
            && wordLoaded.Contains("style_built_in")
            && wordLoaded.Contains("insert_section_break")
            && wordLoaded.Contains("{PAGE}")
            && !wordLoaded.Contains("{{OPS}}")
            && !wordLoaded.Contains("{{FIELDS}}"),
            $"missing={missingWord.Count} len={wordLoaded.Length}");

        Check("prompts_guide_catalog",
            Prompts.SystemPrompt.Contains("load_guide")
            && Prompts.SystemPrompt.Contains("先查指南")
            && Prompts.SystemPrompt.Contains("fill_range")
            && Prompts.SystemPromptWord.Contains("load_guide")
            && Prompts.SystemPromptWord.Contains("word_writing"));

        // 17b) 提交语义（ADR-025）：写批默认直接执行，安全网是工具内部的规划阶段。
        // 这条必须钉住——改回"默认预演"会让每批写白花一轮往返，而那正是要压掉的东西。
        var applyDefaults = new ApplyOpsArgs { Ops = new List<OpItem>() };
        Check("commit_dry_run_default_false",
            !applyDefaults.EffectiveDryRun
            && applyDefaults.ToWire()["dry_run"]!.GetValue<bool>() == false);

        var wordDefaults = new WordApplyOpsArgs { Ops = new List<WordOpItem>() };
        Check("commit_word_dry_run_default_false", !wordDefaults.EffectiveDryRun);

        // 判据必须跟着语义走：没传 dry_run = 真写；显式 true 才算预演
        Check("commit_wrote_for_real",
            ChatRunner.WroteForReal(new ToolCall("c1", "apply_ops", "{\"ops\":[]}"))
            && !ChatRunner.WroteForReal(new ToolCall("c2", "apply_ops", "{\"dry_run\":true}"))
            && !ChatRunner.WroteForReal(new ToolCall("c3", "apply_ops", "{\"dry_run\":\"true\"}"))
            && !ChatRunner.WroteForReal(new ToolCall("c4", "apply_ops", "")));

        Check("prompt_commit_once",
            Prompts.SystemPrompt.Contains("写操作直接提交，工具会先替你校验")
            && !Prompts.SystemPrompt.Contains("先预演后提交")
            && Prompts.SystemPromptWord.Contains("直接提交，工具会先校验"));

        // 18) "已选中"声称：有链接就算兑现，没链接才要纠
        Check("select_claim_plain", ClaimDetector.SaysItSelected("已选中 A1:C9 供你查看"));
        Check("select_claim_link", !ClaimDetector.SaysItSelected("已选中 [A1:C9](sheetnav://A1:C9) 供你查看"));
        Check("select_claim_denied", !ClaimDetector.SaysItSelected("还没选中，需要的话我来"));
        Check("select_claim_none", !ClaimDetector.SaysItSelected("这张表共 41 行"));

        // 19) 技能文件：SKILL.md（front matter）与旧格式必须都能读
        var fm = SkillParser.Parse("---\nname: 月度对账\ndescription: 比对两个月台账\n---\n\n按单号比对，列出差异。");
        Check("skill_frontmatter",
            fm is not null && fm.Name == "月度对账" && fm.Description == "比对两个月台账"
            && fm.Prompt.Contains("按单号比对") && fm.FromFrontmatter,
            fm?.Name ?? "");

        // 没有 front matter → 退回"第一行当标题"，老文件不能读坏
        var legacy = SkillParser.Parse("# 表格体检\n先只列问题清单，不要改。");
        Check("skill_legacy",
            legacy is not null && legacy.Name == "表格体检" && legacy.Prompt.Contains("先只列问题清单")
            && !legacy.FromFrontmatter,
            legacy?.Name ?? "");

        // front matter 没闭合：整份拒绝，不做"读一半"
        Check("skill_unclosed", SkillParser.Parse("---\nname: 半截\n正文呢") is null);
        Check("skill_empty", SkillParser.Parse("   ") is null);

        // slug：路径穿越和非法字符都要挡掉
        // 路径分隔符和点一律丢弃（不是替换成 -）：不产生新的分隔，也不留 ".."
        Check("skill_slug", SkillParser.Slug("../../etc/passwd", "x") == "etcpasswd", SkillParser.Slug("../../etc/passwd", "x"));
        Check("skill_slug_cn", SkillParser.Slug("月度对账", "x") == "月度对账", SkillParser.Slug("月度对账", "x"));

        // 导入落盘 + 覆盖（同名再导一次是"更新"，不是多出一份）
        var skillDir = Path.Combine(Path.GetTempPath(), "officeai-smoke-skill-" + Guid.NewGuid().ToString("N"));
        try
        {
            var one = SkillStore.Import(skillDir, "a.md", "---\nname: 测试技能\ndescription: 用来测的\n---\n\n做点什么。");
            var file = Path.Combine(skillDir, "skills", "测试技能.md");

            Check("skill_import", one.Ok && File.Exists(file), one.Message);

            var again = SkillStore.Import(skillDir, "b.md", "---\nname: 测试技能\n---\n\n改过一遍。");
            Check("skill_overwrite", again.Ok && File.ReadAllText(file).Contains("改过一遍"),
                "只应有一份：" + Directory.GetFiles(Path.Combine(skillDir, "skills")).Length);

            Check("skill_delete", SkillStore.Delete(skillDir, "file:测试技能.md") && !File.Exists(file));
            Check("skill_delete_traversal", !SkillStore.Delete(skillDir, "file:../../windows/win.ini"));

            var bad = SkillStore.Import(skillDir, "c.md", "---\nname: 没闭合\n");
            Check("skill_import_rejects_broken", !bad.Ok, bad.Message);
        }
        finally
        {
            try { Directory.Delete(skillDir, true); } catch (Exception) { }
        }

        Console.WriteLine(_failed == 0 ? "ALL SMOKE CHECKS PASSED" : "FAILED " + _failed);
        return _failed == 0 ? 0 : 1;
    }

    /// <summary>跑一轮 agent 循环。日志目录用临时目录，跑完删掉。</summary>
    private static ChatOutcome RunLoop(
        OfficeAI.Core.Model.IChatClient client,
        Func<ToolCall, int, CancellationToken, Task<ToolEnvelope>> dispatch,
        List<string> log)
    {
        var dir = Path.Combine(Path.GetTempPath(), "officeai-smoke-log-" + Guid.NewGuid().ToString("N"));

        try
        {
            var runner = new ChatRunner(client, ToolRegistry.CreateDefault(), new CoreLog(dir));

            return runner.RunAsync(
                "测试", null, dispatch,
                message => { log.Add(message); return Task.CompletedTask; },
                CancellationToken.None).GetAwaiter().GetResult();
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch (Exception) { }
        }
    }
}

/// <summary>
/// 假模型：前 <paramref name="toolTurns"/> 次返回工具调用，之后返回一句文字。
/// 循环的刹车（步数上限、无进展中止）属于"跑一次就很贵"的逻辑，必须能在内存里测。
/// </summary>
internal sealed class ScriptedClient : OfficeAI.Core.Model.IChatClient
{
    private readonly int _toolTurns;
    private readonly Func<int, ToolCall> _makeCall;

    public ScriptedClient(int toolTurns, Func<int, ToolCall> makeCall)
    {
        _toolTurns = toolTurns;
        _makeCall = makeCall;
    }

    private int Calls { get; set; }

    public Task<ModelTurn> CompleteAsync(
        IReadOnlyList<ChatMessage> messages, JsonArray? tools, string? model, CancellationToken ct)
    {
        Calls++;

        if (Calls > _toolTurns)
        {
            return Task.FromResult(new ModelTurn { Content = "做不下去了，说明一下现状" });
        }

        var call = _makeCall(Calls);

        return Task.FromResult(new ModelTurn
        {
            ToolCalls = [new ToolCall("c" + Calls, call.Name, call.ArgumentsJson)],
            FinishReason = "tool_calls",
        });
    }
}
