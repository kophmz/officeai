# OfficeAI · ADR（架构决策记录）

> 用途：记录**为什么这么定**，以及**什么条件下该推翻它**。
> 每条都有「反转条件」——这是这份文档唯一的价值。没有反转条件的决策记录，是自我安慰。
> 变更方式：不改原文，追加 ADR-0xx-S（superseded）并注明替代者。

---

## ADR-001 · 交互层选 Office.js Web Add-in

- **日期**：2026-10-22
- **背景**：需要在"用户正在编辑的 Excel/Word 里"提供能力，宿主是 Office。
- **备选**：VSTO / WPF+COM 伴侣进程 / Office.js
- **结论**：Office.js
- **依据**：实测宿主为 `O365HomePremRetail` 16.0.20228（build ≥ 20131）→ ExcelApi 1.21 可用；WebView2 155 已装 → 窗格是 Chromium，无 IE11 包袱；单机单人无需企业侧载审批。
- **反转条件**：
  1. 目标机器换成批量授权 Office 2016/2019（ExcelApi ≤ 1.7），或
  2. 需要访问文件系统 / 起独立进程 / 在文件打开时自动执行（Office.js 全都做不到），或
  3. `office-addin-dev-certs` 在本机被安全软件拦死且 `mkcert` 也无效。
  → 任一成立，改 **WPF + COM**，工具契约和 check 逻辑可原样搬迁，只换"手"。

---

## ADR-002 · 桥用 Python stdlib，不用 .NET

- **日期**：2026-10-22
- **背景**：需要一个本地 HTTP 服务跑 agent 循环、持模型 Key、写日志。
- **备选**：.NET 8 单文件 / Python + PyInstaller
- **结论**：Python 3.13 + `http.server` + PyInstaller
- **依据**：批量模式已经必须是 Python（pywin32/COM），桥再用 .NET 就是两种语言两套打包；单机不需要 Windows 服务化；PyInstaller 单文件与既有 DWG 工具同一套发布手艺。
- **代价**：stdlib 的 HTTP 能力原始，SSE 要手写 chunked 输出；并发靠 `ThreadingHTTPServer` 而非 async。
- **反转条件**：长连接/并发连接数超过几十，或需要 HTTP/2、WebSocket 升级——那时换 `uvicorn + starlette`，但**不要换语言**。

---

## ADR-002-R · 桥的语言（修订：ADR-002 的原论证不成立）

- **日期**：2026-10-22
- **触发**：用户直接质疑"为什么不用 .NET"，复核后发现 ADR-002 的第二条理由是**循环论证**——"批量必须 Python"这个前提本身就是我选的，不能拿来反推桥的语言。C# 做 COM 批量不比 Python 差。
- **结论**：**维持 Python，但降级为"弱偏好"**，不再是硬决策。同时修正两处更重要的错误（见下）。

### 六维对比（这才是该看的）

| 维度 | .NET | Python | 胜 |
|---|---|---|---|
| COM 稳定性 | PIA + `Marshal.FinalReleaseComObject`，STA 显式 | pywin32 的 `gen_py` 缓存损坏是经典故障（`EnsureDispatch` 写坏后须删目录） | .NET |
| HTTP / SSE | Kestrel 原生 SSE/TLS/流控 | stdlib 要手写 chunked，TLS 配置原始 | .NET |
| 杀软误报 | 单文件产物少见误报 | PyInstaller onefile 在 360/火绒/Defender 下常误杀 | .NET |
| 30 工具类型安全 | `record` + source-gen JSON schema | Pydantic 亦可（原方案用裸 dict，失分） | 平 |
| PDF→PNG | PdfPig / PDFium 绑定弱 | **PyMuPDF 是这一环最好的选择** | Python |
| 模型层迭代 | 改 prompt 要 `dotnet build` | 改完重启，零构建 | Python |

### 为什么仍然选 Python

**决定性因素是改动频率，不是语言优劣。**
- 工具层 / 传输层是**低 churn**：30 个工具签名定了就少动，.NET 的严格性在这里舒服。
- 模型层是**高 churn**：prompt、TSV 序列化、三层重试、上下文预算——全项目改动最频繁，且靠"改一版 → 跑 30 条评测 → 看通过率"试。
- **每多一次构建周期，作者（无论人或 AI）就会倾向少改少试——这是最坏的结果。全项目最不确定的部分，必须待在最没摩擦的语言里。**

### 同时修正的两处（比换语言更重要）

1. **桥不用 stdlib `http.server`，改 `uvicorn + starlette`。** 原方案为了"零依赖"做过度妥协，代价是 SSE 手写 chunked、TLS 原始——T2 整步都难受。两个包换原生流式响应，值。
2. **不做 PyInstaller 打包（见 ADR-017）。** 自用工具不需要 exe，这直接消掉了 .NET 的"无运行时"优势。

改完这两条，.NET 剩下的优势只有 COM 稳定性和 Kestrel；而 COM 只在批量模式用，已被 `batch/com_runner.py` 隔离，崩了不影响桥。

### 反转条件（2026-10-22 改写：原第 1 条作废）

**原第 1 条"作者更熟 C# —— 压倒一切"作废。** 作者明确表示不维护、维护者 = AI，人的熟悉度不构成判据。
判据改为**我自己的迭代成本**，并落到可执行的检查门上（见下节）。

仍有效的反转条件：

1. **实测发现 Python 的 COM 泄漏在合理改动内无法收敛** —— 可验证：批量跑 200 文件后 `EXCEL.EXE` 残留进程 > 0；
2. 批量要处理上千文件（COM 泄漏与进程残留被放大）；
3. 要分发给同事（说不分，但可能变）；
4. 桥要长期驻留 / 开机自启（进程生命周期管理更规范）；
5. **我自己的迭代被动态错误拖垮** —— 若连续几次改动都因类型/拼写错误白跑一轮，说明检查门没配好或 Python 不适配，那就换。

**换的话：传输层 + 工具层 + check + 模型层一起换，不搞双语言。** 三份规格文档一个字不用改——契约是语言无关的，这正是拆文档的价值。

---

### 维护前提（2026-10-22 追加：谁维护，决定优化什么）

**作者不维护；要维护也是 AI 维护。** 所以这套代码该优化的是**我的迭代回合数**，不是人类的 IDE 体验。

| 环节 | Python | .NET | 谁省回合 |
|---|---|---|---|
| 反复细调一个函数 | 改文件 → 重启 → 看结果 | 改 → `dotnet build` → 重启 | **Python** |
| 一次性生成几百行 | 运行时逐个撞错，或主动跑 mypy | build 一次抓全部类型错 | **.NET** |
| 环境恢复 | venv + `pip install -r` | `dotnet run` | **.NET** |
| 模型层试验（prompt / TSV / 重试） | 零构建 | 每次 build | **Python** |

净判断：本项目改动量集中在**模型层（high churn）**，工具层一次成型（low churn）→ **Python 略优**。

**但前提是配齐静态检查门。** 不配，Python 的"运行时逐个撞错"会把优势吃干净。所以把门写死：

```
ruff check bridge/  &&  mypy --strict bridge/  &&  pytest -q
```

三条硬约束：

1. `pyproject.toml` 钉死依赖版本，环境可重建；
2. 所有工具的入参/返回值用 **Pydantic 模型**，JSON schema 从模型生成（等价于 C# `record` + source-gen），**禁止裸 dict 穿透边界**；
3. 上述三门写进 `check.bat`，与 `check_workbook` 同级 —— 都是"不许说 done"的前置条件。

### 维护契约（语言无关，比语言重要）

AI 维护的最大风险不是选错语言，是**下一次会话的我没有上下文**。所以：

- 改动前必读：`officeai-adr.md`（为什么这么定 + 反转条件）、`officeai-tools.md`（契约）、`officeai-runbook.md`（怎么起 / 怎么测 / 怎么复现），以及本章记忆 `chapters/06-engineering.md`。
  **不再维护单独的待办清单**（原 `officeai-tasks.md` 已于 2026-11-11 归档）：它有 24 处未勾全是 11-09 前的残留，一处一册必然漂；
- 契约测试（T10 golden ops）是防漂移的硬约束，不许跳过；
- **绕过 check 报 done 等同于破坏可维护性**，比写错代码更严重。

---

## ADR-017 · 不做 PyInstaller 打包

- **日期**：2026-10-22
- **结论**：不产出 exe。用 venv + `.bat` 启动（`python -m bridge`），快捷方式指向 bat。
- **依据**：① 自用工具，没有分发需求；② 消掉 PyInstaller onefile 的杀软误报（国内环境真实成本）；③ 消掉体积与启动延迟；④ 改代码不用重新打包——调试周期从"改-打包-启动"变成"改-重启"。
- **代价**：依赖 venv 存在；换机器要装 Python。
- **反转条件**：要分发给第二个人。那时先试 onedir（误报率低于 onefile），再考虑 .NET 单文件。

---

## ADR-002-S · 桥改为 .NET（取代 ADR-002-R，2026-10-22）

- **触发**：用户把判据限定为「**我日后使用的稳定性 + 易用性**」，不问开发效率。ADR-002-R 的判据是"AI 的迭代回合成本"——那是维护者的成本，不是使用者的体验，判据用错了层次。
- **结论**：**桥改 .NET 10（LTS）**，Kestrel + minimal API + 自包含单文件发布。

| 维度 | .NET | Python | 胜 |
|---|---|---|---|
| 长期可用（几年后还能开） | 自包含单文件，不依赖系统运行时 | venv 依赖系统 Python；升级/卸载即废 | **.NET** |
| 日常中途炸的概率 | 类型错误编译期拦截，进不了用户手里 | 类型错误运行时才暴露 | **.NET** |
| COM 可靠性 | PIA，无缓存文件 | `gen_py` 缓存损坏是经典故障 | **.NET** |
| 双击启动 | exe 双击即起 | bat + venv 需完好 | **.NET** |
| 窗格使用体验 | 相同 | 相同 | 平（窗格是 HTML，与桥语言无关） |
| 出错后修得快 | 要 build | traceback 直达，改完重启 | Python |
| PDF→PNG | `PDFtoImage`（PDFium 绑定），够用 | PyMuPDF 更顺手 | Python |

**取舍**：为了"用户侧稳定与易用"，主动承担"维护者侧每改一次多一次 build"的成本。这个交换是对的——使用频率远高于修改频率。

### 技术落点

| 项 | 决定 |
|---|---|
| TFM | `net10.0-windows`（SDK 10.0.402 已装；.NET 8 LTS 已于 2026-11 到期） |
| HTTP | ASP.NET Core minimal API + Kestrel；TLS 证书读 `~/.office-addin-dev-certs/`；`MapStaticAssets` 托管窗格 |
| SSE | 原生支持，`text/event-stream` + 15s 心跳 |
| 契约 | `record` + `System.Text.Json` source-gen，JSON schema 从类型生成（单一事实源） |
| 批量 COM | 独立项目 `OfficeAI.Batch`（控制台），`Microsoft.Office.Interop.Excel`，`[STAThread]`，失败隔离在独立进程 |
| PDF→PNG | `PDFtoImage`（PDFium） |
| 发布 | `dotnet publish -r win-x64 --self-contained -p:PublishSingleFile=true` |
| 测试 | xUnit；契约测试（golden ops 双实现）仍在 |

### 代价与残余风险

- 自包含单文件约 70–90MB（一次性，无运行时依赖）；
- 未签名 exe 可能被杀软拦一次 → 本机加白名单；
- 改动循环变长（build）→ 用 `dotnet watch` 缓解开发期；
- `PDFtoImage` 不如 PyMuPDF 顺手 → 接受。若看图质量不达标，再评估 Python sidecar（**不轻易引入双语言**）。

### 反转条件

回到 Python 的条件：① 我做改动时被 build 循环严重拖累（连续多次改动都在等编译）；② .NET 侧 COM 出现无法收敛的 RCW 泄漏；③ `PDFtoImage` 渲染质量不达标且无法替代。

**三份契约文档（tools / tasks 的结构、内容）不受影响——契约语言无关。**

---

## ADR-017-S · 发布方式改为自包含单文件 exe（取代 ADR-017）

- **结论**：`dotnet publish -c Release -r win-x64 --self-contained -p:PublishSingleFile=true` 产单文件 exe，双击即起。
- **依据**：ADR-002-S 的"长期可用"要求**不依赖目标机的运行时**。venv + bat 的方案依赖系统 Python，这正是"几年后突然打不开"的根因。
- **代价**：体积 70–90MB；首次启动解压稍慢。
- **反转条件**：无（除非回到 Python）。

---

## ADR-003 · 同源 HTTPS + REST + SSE，禁用 WebSocket

- **日期**：2026-10-22
- **背景**：窗格（client）与桥需要双向通信。
- **备选**：WebSocket / 长轮询 / SSE
- **结论**：`POST /api/run` 返回 SSE 流；窗格用 `POST /api/tool_result` 回传执行结果。
- **依据**：① 桥自己托管窗格静态文件 → 同源，绕开 `ws://` 混合内容拦截这一整类问题；② 单向流式（模型 token、tool_call 事件）用 SSE 足够；③ 窗格→桥的方向本来就有 HTTP POST，不需要 socket。
- **反转条件**：出现"桥必须主动推送且窗格没有打开请求"的需求（如定时 check 告警）。届时加一条常驻 SSE，**仍然不用 WebSocket**。

---

## ADR-004 · 桥自己托管窗格静态文件

- **结论**：一个进程同时提供 `/taskpane.html` 静态资源与 `/api/*`。
- **依据**：省掉第二个 dev server、省掉 CORS、省掉两份证书、省掉跨进程生命周期管理。单机场景下分离的唯一好处（前后端独立部署）不存在。
- **反转条件**：窗格需要用打包器构建（引入 React/Vue）时——但那要先推翻 ADR-005。

---

## ADR-005 · 窗格前端零框架、零打包器

- **结论**：原生 HTML + 原生 ES module JS，无构建步骤。
- **依据**：WebView2 是 Chromium，`fetch`/`async`/`class` 全可用；窗格 UI 复杂度就是一个聊天框 + 一个变更清单 + 三个按钮；构建链的维护成本远高于它带来的收益。
- **代价**：没有组件复用、没有类型检查。用 JSDoc + `// @ts-check` 补一部分。
- **反转条件**：窗格超过 ~1500 行，或需要虚拟滚动渲染长表格。届时引入 Vite，但保持"不引入重型框架"。

---

## ADR-006 · 批量模式仅 COM，禁 openpyxl / LibreOffice

- **结论**：批量走 `win32com` + `DispatchEx` 独立实例，串行。
- **依据**：openpyxl **非无损**（读写一遍丢图表/透视/部分条件格式/数据验证，`.xlsm` 不加 `keep_vba` 丢宏），且**不支持 `.xls`**；LibreOffice 转换层引入 300MB 依赖 + 格式保真风险。COM 原生吃 `.xls`、能 `ExportAsFixedFormat`、能读图表透视，且本机就有 Excel。
- **代价**：串行、慢、依赖 Excel 进程、有 COM 泄漏风险。
- **反转条件**：
  1. 需要跑在没有 Excel 的机器上（CI / 服务器），或
  2. 单批文件数 > 2000 且性能成为瓶颈，或
  3. Excel 进程不稳定导致批量中断率 > 5%。
  → 那时引入 openpyxl **只处理纯单元格表格**，并在文档里明确"图表/透视/宏一律拒绝处理"。

---

## ADR-007 · 提交模式用枚举 `commit_mode`，不用布尔组合

- **日期**：2026-10-22
- **背景**：`best_effort`（部分成功）与 `mergeUndoGroup`（整组事务）在物理上冲突——前者要逐 op 提交，后者要一次 sync。不能同时满足。
- **备选**：两个 bool（`best_effort` + `merge_undo`）/ 一个枚举 / 只保留 atomic
- **结论**：`commit_mode: "atomic" | "best_effort"`，必填枚举。
- **依据**：两个 bool 会产生 4 种组合，其中 1 种非法（全 true）。**用类型消灭非法状态**比在运行时校验和报错可靠。默认 atomic 符合"替我做对"的产品定位。
- **配套**：`dry_run` 是让"部分成功"变得不必要的关键——先预演、让模型修、再原子提交。atomic + `dry_run` 有 failures → 拒绝执行回 `need_fix`。
- **反转条件**：现实中 `best_effort` 的使用频率远高于 atomic（说明 dry_run 预演不准），那说明 `dry_run` 的实现有问题，**先修 dry_run，不要改这个枚举**。

---

## ADR-008 · `dry_run` 与真实执行必须同一条代码路径

- **结论**：dry_run 就是把同一批 ops 建成同一个 `Excel.run` 队列，只是最后 `context.sync()` 之前回滚（或干脆不 sync 但完整走一遍选址/校验逻辑）。
- **依据**：另写一套"预估影响"的逻辑，预览与实际必然漂移。这是这类工具最常见的 bug 来源，且极难测。
- **反转条件**：没有。这条是红线。

---

## ADR-009 · 并发：任务级串行 + 一任务一流

- **结论**：`ThreadingHTTPServer`；一把 `task_lock`（**任务级**，不是 op 级）；`POST /api/run` 一条 SSE 流承载一个任务的完整生命周期；桥用 `Queue(maxsize=1)` 收窗格 `POST /api/tool_result`；ping 每 15s；单任务 120s 超时。
- **依据**：① stdlib 默认单线程会把静态资源和流式响应一起卡死；② 桥无法主动 push 窗格（窗格是 client），把任务与流绑定，生命周期天然对齐，不需要跨线程唤醒；③ op 级加锁会让 atomic 模式失去意义。
- **关键细节**：超时后**必须假定"可能已改了一半"**，下一个任务开始前强制跑一次 `check_workbook`。
- **反转条件**：需要多个窗格（Excel + Word 同时开）并发操作——那时把锁拆成 per-host（`excel` / `word`），**仍是任务级**。

---

## ADR-010 · 表格序列化用 TSV

- **结论**：TSV，不用 CSV / Markdown 表格。
- **依据**：CSV 的逗号/引号/换行转义有歧义，模型经常读错列；Markdown 表格内容含 `|` 直接炸；TSV 歧义最小、token 效率好。
- **配套硬规则**：`\t`→`\\t`、`\n`→`\\n`、`\r` 删除；空单元格 → 空串（区别于 0 和公式空串）；给 `values` 不给 `text`，另附列级 `numberFormatLocal` 摘要。
- **反转条件**：评测集显示某种格式准确率明显更高。**以评测数据为准，不以直觉为准。**

---

## ADR-011 · journal 只记改动前值，禁止整表快照

- **结论**：只记被改到的区域 `{ts, task_id, tool, op, address, before:{values, number_format_local}}`。
- **存储形态（2026-10-22 修订）**：**JSONL 追加**（`data/journal-YYYYMMDD.jsonl`），不是 SQLite。当前只需要"追加 + 事后翻看"，不需要查询；JSONL 可 grep、可 diff、坏一行不影响其他行、零依赖。超过 2000 格时记 `truncated + cells + 5 格样本`，仍不回退成整表。
- **依据**：10 万行整表快照会同时打爆内存和磁盘；atomic 模式下 native undo 已覆盖大部分场景，journal 只是保险。
- **反转条件**：出现"按任务/按时间查撤销记录"的需求 → 迁 SQLite（记录结构不变，只换落盘实现）。

---

## ADR-019 · 黑名单 op 直接拒，不"拆组隔离"

- **结论**：`pivot_style` / `query_refresh` / `slicer_style` / `doc_properties` 一律在开流之前 `op_rejected` 拒掉，**不执行**。
- **依据**：v1 计划原本写"切出独立 run 隔离"，但那等于"允许调用一个会清空用户整个撤销栈的 API"——隔离的是本轮批次的撤销组，用户的**历史**撤销栈照样没了。对单机自用工具，这个代价不可接受，而收益（改透视表样式）在"把表整理好"这个主场景里接近零。
- **反转条件**：用户明确要求用透视表样式/查询刷新，并接受"撤销历史被清空"。届时才改为独立 run + 前后各记 journal。

---

## ADR-012 · check 首版只做 5 项

- **保留**：`formula_error` / `placeholder_left` / `merged_in_table` / `inconsistent_format` / `col_too_narrow`(warning)
- **砍掉及理由**：
  - `formula_not_evaluated` —— 交互模式下 Excel 自己算，API 拿到的就是算好的值，**这个状态不存在**；
  - `missing_sheet_ref` / `defined_name_broken` —— 要自己解析公式串，而 Excel 已用 `#REF!` 表达，归入 `formula_error` 即可；
  - `number_overflow` → 改名 `col_too_narrow` 并降为 warning —— `###` 在 Office.js 里查不到（单元格值还是数字），只能按字符数×字号估算列宽，必然有误报。
- **反转条件**：出现因漏检导致的真实交付事故，逐条加回，每条配一个 samples 用例。

---

## ADR-013 · 看图验收只适用于局部形态错误

> **状态：已随 ADR-032 退役，ADR-037 明确不补回。** 下面是 Bridge 时代的原始决策，保留作判据来源。
> 当前没有 PDF→PNG 链路，也没有「看这屏」按钮；版式判断走 `get_layout` + `check_workbook`，
> 提示词第 7 条已写明「没有看图能力」。

- **结论**：`getFileAsync(Pdf)` → PyMuPDF → PNG；默认只渲染 `usedRange` 所在 1–3 页；>5 页降级为"只渲染变更区域所在页"并提示抽查；绝不把整本 PDF 交给模型。
- **依据**：看图对"列宽 `###`、行错位、标红没生效、边框歪"有效；对几十页大表无效，且整簿走内存有大小上限。
- **反转条件**：无。这条是防止把"看图"做成假功能。

---

## ADR-014 · 双实现必须有 golden ops 契约测试

- **结论**：一组固定 ops，分别用 Office.js（窗格）和 COM（批量）执行，结果必须一致（值、格式、合并状态）。
- **依据**：`write_range` 两条实现 = 两套 bug，且只有一个人维护。没有契约测试，漂移是必然的。
- **反转条件**：无。

---

## ADR-015 · 版本基线锁 ExcelApi 1.21，不做多版本降级

- **结论**：manifest 只声明最小集，代码里不做 `isSetSupported` 分支降级；不支持就报 `unsupported` 让用户升级 Office。
- **依据**：单机单宿主，多版本兼容是纯成本无收益。
- **反转条件**：需要给第二台机器装——那时先看那台机器的 `ProductReleaseIds`，再决定是否加降级分支。

---

## ADR-016 · 许可：家庭版仅自用

- **结论**：`O365HomePremRetail` 的 EULA 是个人/家庭使用。
- **依据/风险**：自用工具无问题；一旦成为**工作交付物**或给同事安装，就属于许可违规，需要商业版/企业版。
- **反转条件**：无（这是法务判断，不是技术选型）。

---

## ADR-018 · 加一条「工作者通道」专供验收自动化

- **结论**：窗格开机 `GET /api/worker` 挂一条常驻 SSE，桥可主动派 `tool_call`；配 `POST /api/dev/exec` 让命令行驱动真实 Excel 跑工具。
- **依据**：产品主路径是**窗格发起**（用户点执行 → `POST /api/run` → 同一流的 `tool_call`）。这个方向决定了桥发起的调用送不到别的窗格，于是"用真实 Excel 验一个工具"只能靠人点按钮。结果是把验收责任推给用户——**用户明确反对**（"什么都让我看，要你干什么"）。
  加上反向通道后，`verify_excel.py` 能自己跑完整验收，且用 **COM 读同一个 Excel 实例**当独立答案（不是自己跟自己比）。
- **不是产品路径**：`mode=chat` 的模型决策仍走窗格发起的流；`/api/dev/exec` 只服务验收。
- **代价与边界**：多一个常驻连接、多一个端点。风险为零——只绑回环，且 `POST /api/run` 本来就已经能让 Excel 改表，没有新增暴露面。
- **反转条件**：若将来改成"桥常驻、窗格只是显示器"的架构，工作者通道就变成主路径，届时删掉 `/api/dev/exec` 这个前缀即可（实现不改）。

---

## ADR-020 · 任务级撤销读 journal 反推，而不是另存快照

- **背景**：AI 改坏了一张表，用户只有 Excel 自己的 Ctrl+Z。它只撤最近一个撤销组——
  一个任务跑过 5 批就得按 5 次，而且中途手改过就一路撤到底，把手工操作也带走。
- **决策**：`mode=undo` 读 journal 里该 `task_id` 的 `before` 值，反推成
  `set_values` / `set_formulas` / `set_number_format`，交给 `apply_ops` 执行。
  **逆序恢复**，默认预览，`confirm=true` 才落盘。
- **为什么读 journal 而不另存快照**：journal 本来就是为这个目的设计的（ADR-011），
  只记被改到的区域，一份数据两用。另存快照要么整表抄一遍（慢、且把无关内容写进磁盘），
  要么变成第二份要同步维护的记录。
- **为什么做成 mode 而不是新端点**：撤销要走"校验 → ToWire → 派窗格 → 等结果 → journal"整条路，
  新端点等于把那套并发/超时/观测再写一遍，两边必然漂。它复用 `InvokeToolAsync`。
- **能力边界（必须如实告诉用户）**：格式、列宽、行高、冻结、插删行列、表格、透视、图表
  都不在 journal 里（Office.js 没有一次拿全格式的 API），恢复不了就进 `detail.skipped` 并挂
  `undo_partial`。**"撤销"不等于"回到任务之前"**——这个错觉必须由我们自己戳破，
  而不是让用户点完发现只剩值回来了、格式还花着。
- **不检测冲突**：任务之后用户手改过的区域也会被覆盖。检测需要对每个区域先读当前值再和
  任务后值比对，而 journal 没记"任务后值"。返回里明说这一点，选择权留给用户。
- **代价**：撤销本身也是一次写操作，会再进 journal（可以撤销撤销，嵌套有限）。

---

## ADR-021 · 绿色包用 `portable` 标记切换配置落点，证书随包自签

- **背景**：要能"整个文件夹搬走、换设备、数据不丢"（用户 2026-10-26 要求，参照 CADAI 的 release 做法）。
  原来有三样东西在包外：配置在 `%USERPROFILE%\.officeai\model.env`、证书在
  `~/.office-addin-dev-certs/`、侧载是 SMB 共享 + 注册表。
- **决策**：
  1. 包根放一个空的 **`portable`** 标记文件。桥看到它 → 配置落 `users\model.env`、证书读 `certs\officeai.pfx`；
     没有它（开发时 `bin\Debug`）仍走用户目录。**不用"能不能写"来判断**——目录权限与 UAC 虚拟化会让那种判断时对时错。
  2. 证书由包内 `scripts\make-cert.ps1` **自签**（SAN 含 `localhost`/`127.0.0.1`/`::1`，10 年），
     并导入 `CurrentUser\Root`。不依赖 `npx office-addin-dev-certs`：目标机器可能没装 Node。
  3. 侧载仍走 SMB 共享，但**共享名固定 `officeaiaddin`**，注册表 URL 固定 `\\localhost\officeaiaddin` →
     搬家只需把共享重新指向新目录，注册表一个字不改。
  4. 首次在绿色包里启动，**自动把用户目录的 `model.env` 搬进 `users\`** 并在横幅里说明。
- **为什么保留"重跑 install.bat"而不是做成零安装**：证书信任与共享都是**机器级**状态，
  技术上无法随文件夹走（要提权、要写注册表）。把它做成一次显式动作，比假装自动更诚实；
  `install.bat` 同时会修正开机自启的快捷方式，所以搬家后不会有半死不活的启动项。
- **代价 / 边界**：
  - 同一台机器同一时间只能有一个位置在用（端口 18765 只有一个）
  - 包内 `users\model.env` 是**明文 key**。打包脚本会检查 `users\` 之外没有 key 泄漏；
    要把包发给别人，先删 `users\`
  - 证书私钥 `certs\officeai.pfx` 带固定口令（`officeai`），与原来 PEM 明文私钥同级敏感度
- **顺带修掉的两件事**：`publish.bat` 现在删 `*.pdb`（PDFtoImage 的 `libSkiaSharp.pdb` 有 89 MB，
  包体从 153 MB 降到 68 MB）与 IIS 残留（`web.config`、`aspnetcorev2_inprocess.dll`）。

## ADR-022 · 个人数据统一收进 `users\`，对话记忆落盘

- **背景**：绿色包第一版把个人数据放 `data\`，与 CADAI 的 `users\` 不一致（用户 2026-10-26 提出统一）；
  而且"记忆"只存在于窗格内存里——窗格重开、桥重启就忘，用户第一句话常常是"那它几列"这种指代。
- **决策**：
  1. `data\` 改名 **`users\`**，并且把**所有个人相关的**东西都收进去：`model.env`（配置+key）、
     `chat-history.json`（对话记忆）、`attachments\`、`exports\`、`journal-*.jsonl`。
     落点只在 `AppPaths.DataDir` 一处定义（原来附件/journal/导出各拼各的 `data` 字面量，改名时差点漏）。
  2. 老包升级**自动迁移**：启动时若 `users\` 不存在而 `data\` 存在 → 整个目录 `Move`，横幅打印一行；
     两个都在只提示不动手（合并目录这种有损操作不该由启动流程偷偷做）。
  3. 对话记忆落 `users\chat-history.json`，端点 `GET/PUT/DELETE /api/history`。
     窗格启动读回并摊在对话区，每成功一轮写一次，「清空对话」发 DELETE。
- **为什么只存文字**：`tool_calls` 与 `tool` 结果必须严格配对，存下来再回放很容易 400；
  而指代只需要文字。给模型的上下文仍截最近 **3 轮**，文件本身留最近 **60 条**——
  记忆太长会挤掉系统提示与当前意图的位置，而且每开一次窗格就要读一遍。
- **为什么要落盘而不是让桥常驻内存**：桥会被重启（发布、崩溃、用户关窗口），
  而"刚才说到哪儿"不该因此丢；放 `users\` 还顺带满足"换机器也记得"。
- **边界**：单条超 4000 字截断（大多是模型复述整张表，存下来只会吃上下文预算）；
  写入走 `临时文件 + Move` 原子替换，断电不会留下半个 JSON；坏文件按"没有记忆"处理，不让窗格打不开。

## ADR-023 · Word 侧接上写层：工具名、结构 op 次序、撤销边界

> ⚠️ **历史文档（写于 Office.js 时代）。** 本节及后面的 Word 侧 API 结论
> （API 版本支持矩阵、`body.paragraphs` 索引空间、`table.values`、`document.tablesOfContents.add`）
> 在 ADR-028 换成纯 COM 加载项之后**全部失效**，保留只为追溯当时的判断。
> 当前 Word 侧口径见 ADR-028 / 029 / 030 与 `docs/officeai-tools.md` 第七节。

- **背景**：Word 读层（`read_document` / `read_blocks` / `word_probe`）早已跑通，但没有任何写工具，
  模型只能"看"。用户 2026-10-26 要求把 Word 的写能力接上（PPT 不做）。
- **决策 1：写工具叫 `word_apply_ops`，不叫 `apply_ops`。**
  工具名在注册表里全局唯一（schema 从 record 反射，重名直接抛），而两个宿主的 op 词表完全不同。
  共用一个名字的后果是模型在 Word 里提交 `set_values`，报错要绕一圈才看懂。
  `ToolDescriptor.Host` + `ToolRegistry.ForHost(host)` 把两边彻底隔开：Excel 会话看不到 Word 工具。
- **决策 2：第一批 op 全部只用 WordApi 1.1。** 涉及 `set_paragraph_text` / `replace_text` /
  `set_style` / `set_font` / `set_paragraph_format` / `insert_paragraph` / `delete_paragraphs` /
  `insert_table`。目录（1.3）、批注（1.4）、脚注（1.5）这些**等 `word_probe` 在真机上报出实际版本**
  再放进来——先写"看着实现了、一跑就 not supported"的东西，是最贵的一种进度。
- **决策 3：结构性 op（`insert_paragraph` / `delete_paragraphs` / `insert_table`）
  必须是本批最后一条，且一批只能有一条。**
  段落索引全部按**批前**解析（等价于 Excel 的"按批前判定"）。中间插一段、后面所有 op 就会落到错位的
  段落上——**不抛异常，只是改错了地方**。这条规则在契约层 `Preflight` 拦（开流前），不指望模型记住；
  窗格侧同样再判一次（`restore_block` 那种内部批也走同一入口）。
- **决策 4：`replace_text` 逐段做，不做全篇 `search`。**
  段落级替换才能给出精确的改动前文本、才能进 journal；全篇 search 拿到的是一堆 Range，
  既拿不到"这段原来是什么"，也拿不到段落号。代价是不跨段、不跨 run——文本查找本来就很少跨段。
- **决策 5：Word 的撤销边界**：正文 / 样式 / 字体 / 段落格式能撤（`restore_block` 一次恢复四样）；
  **改动过段落结构的任务整批不撤**，如实进 `detail.skipped` 并指回 Ctrl+Z。
  理由：journal 记的是改动**前**的索引，删/插段落会让之后所有索引变化，硬恢复会把内容写进错段落。
  "撤不干净"要说出来，"撤错了"不能发生。
  配套：`UndoPlan.Tool` 让恢复批交给**记这笔账的那个工具**（原来写死 `apply_ops`，Word 任务撤销必然全错）。
- **决策 6：`check_document` 五条规则只用 1.1 能读到的东西**
  （占位文字 / 标题跳级 / 连续空段落 / 同级标题对齐不一致 / 正文字号种类过多）。
  和 `check_workbook` 同一分工：只报"哪里不像话"和位置，不替用户决定改不改。
  没有它，"改完了"就没有可观测判据——模型读的是文本，看不见版式。
- **代价 / 边界**：
  - Word 没有 `mergeUndoGroup`，`commit_mode` 在 Word 侧只表示"有失败整批不执行 / 逐条执行"，
    不存在"合成一条撤销"这回事（撤销靠 journal + 宿主自己的 Ctrl+Z 两条腿）
  - `insert_table` 只能插在文末；表格不在段落索引空间里，插完不能在同一批里再改它
  - 单次 `delete_paragraphs` 上限 50 段（删段要逐段 sync），`replace_text` 扫 5000 段封顶

### ADR-023 补记 · 真机验收（2026-10-26 17:20）

真机跑通后，有三条事实和当初的推测不一样，**以真机为准**：

1. **`Word.ParagraphCollection` 没有 `getItemAt`**。官方 API 只有 `items` / `getFirst` / `getLast`（1.3）。
   读层与写层四处都用了 `getItemAt`，假宿主还自己实现了一个 → 42 项测试全绿，真机一句
   `paragraphs.getItemAt is not a function`。**教训：假宿主可以比真机少，绝不能比真机多**
   ——多实现一个 API 等于替真机撒谎。现已全改成 `load("items/…")` + `items[i]`，假宿主同步删掉该 API。
2. **「兼容模式」不是加载项变灰的原因**。实测 `.docx` 处于 `CompatibilityMode=14`（Word 2010 模式）
   时加载项照常工作；**真正不行的是 `.doc`（二进制格式，mode 11）**。用户遇到的"加载项灰"就是 `.doc`，
   换 `.docx` 即好，不必强求 mode 15。
3. **`body.paragraphs` 的索引空间 ≠ COM 的 `Paragraphs`**：同一份文档 357 vs 365，
   差的是文本框/页眉页脚里的段落（Word.js 不计）。所以**跨工具对账不能拿段号对，只能按文字搜**。

另外：本机 `word_probe` 报 **WordApi 1.8 全支持**（16.0.20228.20124）。目录 1.3、批注 1.4、脚注 1.5
都在能力范围内，可以按需放进来（每加一条都要在 `verify_word.py` 里加对应验收）。

**`insert_toc` 的实测结论（同一天补做）**：`WordApi 1.8 全绿` 不等于"那个方法存在"。
- `body.insertTableOfContents` —— **这台宿主上不存在**（按 1.3 的文档写就是白写）。
- `document.tablesOfContents.add(range, options)` —— 存在，但属于 **WordApiDesktop 1.4**（桌面版专属）。
- 传进去的 range 必须是**收起来的空区间**，否则 `add()` 会把那一段内容整个换成目录。
  Word.js 没有 `collapse()`，实测 `paragraph.getRange("start")` 给的就是空区间（`text` 长度 0）。
因此 `word_probe` 现在直接报三条能力：两个方法在不在、`WordApiDesktop 1.4` 支不支持——
**判断能力靠"方法在不在"，不靠版本号推**。宿主没有这条路时 op 返回 `not_supported`，不假装插了。
`insert_toc` 也计入结构性 op（必须本批最后一条）。

验收脚本 `tools/devtools/verify_word.py`：**29 项全过**，其中 `--write-safe` 会往一个**空段落**
写标记、COM 独立确认、再清回空（不动正文）；测试文档由 `make-word-demo.py` 生成（mode 15）。

**批注（同日再补）**：读写分居两处——`range.insertComment`（写）与 `document.comments`（读），
`body.insertComment` 不存在。**`Comment` 上也没有 `text` / `author`**：正文是 `content`、
作者是 `authorName`、被批注的原文要 `getRange().text`。照 `text` 去 load 不报错、只拿到 undefined
——"读到 0 条内容"这种静默错比抛错难查得多。脚注相反：`range.insertFootnote` 有，但**没有 `document.footnotes`**，
所以脚注能插不能读回，暂不接（不能验证的东西先不做）。批注的 `add_comment` op 挂**整段**范围，
不做字符偏移寻址；它不改段落编号，因此不算结构性 op。

**批注撤销（同日收尾）**：`Comment.delete()` 存在，所以批注不是"能加不能撤"。做法是
`insertComment` 返回的对象 `load("id")` 拿到 `comment_id`，记进 journal 的 `before.comment_id`；
`PlanWordUndo` 见到它就生成 `delete_comment`（按 id 精确删，不猜内容）。
两条边界：记录里没有 id → 进 `skipped` 说"只能手动删"；**任务里还有结构性改动时批注也不撤**
（既然整批说"撤不了"，只删批注会让人以为撤销只做了一半）。

> **已被 ADR-041 推翻，保留作历史证据**：以上是 Office.js / WordApi 时代的写法。
> 纯 COM 下 `Comment.Id` 根本不存在，只有会重排的 `Index`；现在按
> `comment_index` 寻址、执行后回填 `comment_indexes`、撤销倒序删，
> 结构性判定也改成按 `OpCatalog.StructuralOps(word)` 的 op 名，不再依赖 `before` 标志。
写测试时还抓到一个真 bug：批注记录会被 `restore_block` 那条通用路径顺手处理，
而它没有 `before.text` → 会把那一段正文写成**空串**。已加守卫。

### ADR-023 补记二 · 表格体检（2026-10-26 19:40，真机实测）

`check_document` 原来对表格完全瞎——单元格里的字混在 `body.paragraphs` 里，和正文长得一模一样，
段落规则一条也覆盖不到表格结构。加表格规则时又踩了同一类坑，**连续第三次**：

1. **`Word.Table` 上不存在 `columnCount`**。官方属性表里只有 `rowCount` / `headerRowCount` /
   `rows` / `values`；真机实测 `t.columnCount` 是 `undefined`（不报错）。
   而假宿主 `fake-word.mjs` 自己实现了一个 `get columnCount()` → 测试全绿、真机拿到 undefined。
   **假宿主可以比真机少，绝不能比真机多**——这已经是 `getItemAt`、`Comment.text` 之后的第三例。
2. **`headerRowCount` 不是"是否跨页重复表头"**。真机对 5 张表都报 `1`（默认值），
   而 COM 那边 `Rows(1).HeadingFormat` 全是 `0`（即都没开"每页重复标题行"）。
   原先写的 `table_no_header` 规则靠 `headerRowCount === 0` 判断，**永远不触发**，且提示语
   把"跨页重复表头"错挂在这个属性上 → 规则删除，换成 `table_wide`。
3. **读法改用 `table.values`**（WordApi 1.3，二维数组，一次 load 读完整表）。
   原来写的 `body.tables → table.rows.items → row.cells.items → cell.body.text` 要走**四轮 sync**，
   任何一层属性名写错就整段失败。`values` 一步到位，且单元格文字末尾带 `\r`（和 `paragraph.text`
   同理，必须 `plain()` 剥掉，否则"有内容"的单元格会被当成带空行的多行文本）。

**真机数字**（用户那份 `220千伏甫珀站…可研报告(1).docx`，5 张表）：

| 表 | 桥（values 宽度） | COM |
|---|---|---|
| 1~4 | 1×1 / 2×1 / 1×1 / 1×1 | 同 |
| 5 | **3×27** | 3×27 |

`table_wide` 正好命中那张 27 列的表——这是真实问题（A4 纵向装不下，读的人只能左右翻）。

**表格体检三条规则**（都要 `ragged === false` 才判后两条，合并单元格时格子数≠列数，判了就是误报）：

| rule | 判据 |
|---|---|
| `table_wide` | 列数 >10 |
| `table_empty_column` | 表头以下整列空白（≥2 行才算） |
| `table_sparse` | 空格子 >40%（格子 ≥8） |

读表格整段包在 try 里：失败只推一条 `table_scan_failed`，**段落结果照旧返回**——宁可少查一项，
也不许整个体检白跑。`verify_word.py` 默认项涨到 **45 项**，其中逐张对过行数/列数与 COM 一致。

### ADR-023 补记三 · 标题编号体检（2026-10-26 20:15，真机实测）

**为什么值得做**：这类文档的编号全是**人手打的**（真机那份可研 365 段里自动编号只有 5 段），
标题样式却常常忘了改。结果就是「3.3.1」明明是三級标题，却挂在正文样式上——**不进目录、
没有大纲级别，导航窗格里根本看不到**。人眼要通读全文才能发现，工具一眼就能扫出来。

**真机结论**（用户那份可研，11 处，COM 独立核对完全一致）：

| 段落（COM 号） | 样式 | 编号 |
|---|---|---|
| 256 / 265 | 正文 | 3.3.1 / 3.3.2 |
| 299~316 | 正文文本首行缩进 | 5.2.1 ~ 5.2.7 |
| 342 / 351 | 正文文本首行缩进 | 8.2.1 / 8.2.2 |

**读法**：`paragraph.text` + `styleBuiltIn` + `tableNestingLevel`（都是 1.1 就有的属性，
真机实测 `tableNestingLevel` 是 number，0 = 不在表格里）。**不用 `listItem.listString`**：
自动编号的段落在这类文档里极少，为它多一轮 load 不值；真要用再补。

**六条规则**（`heading_number_style_mismatch` / `_level_mismatch` / `_dup` / `_gap` /
`_out_of_order` / `numbering_partial`），其中前两条分开命名是**刻意的**：
`_style_mismatch` COM 能独立数出来（跳过目录/标题/表格后按文字正则数），
`_level_mismatch` 只有本工具能判。混用同一个 rule 名，真机对账两边数量永远对不上。

**四条"不报"的决定**（误报一次就够让人不再信这个检查）：

1. **目录条目一律不参与**（`styleBuiltIn` 是 `Toc1`/`Toc2`…，尾巴还带页码）
2. **表格里的段落一律不参与**（`tableNestingLevel > 0`；表里的 `1`、`2` 不是标题编号）
3. **单级数字只有标题样式才算编号**——否则 `1）《广东电网规划设计技术原则》`、`2026 年 3 月`、
   `0.5 米安全距离` 会全线误报。多级数字（`0.5 米`）也不直接报：**只有当它的父前缀
   确实是文档里某个标题编号**才算"这条本该是标题"
4. **换章即重置序列**——每章都从 `1.1` 重新编号的文档不该报重号（靠"上一次这条序列
   属于哪个一级标题"判断）

**踩到的两个坑**：

- 收集"父前缀"时写成 `k < seq.length`，导致标题 `3.3` 只贡献了 `3`、没贡献 `3.3`，
  于是正文样式的 `3.3.1` 找不到父前缀 → **这条检查当时一条都报不出来**（`findings: 0`）。
  必须 `k <= seq.length`，把完整编号本身也放进去。
- 验收脚本里 `check_document` 只扫 200 段，而 `5.2.x` 落在 291 段之后 → 得到"0 处"的假答案。
  **编号连续性只在整篇上才有意义**，验收已改成扫全篇（上限 2000），并加了 `numbering_partial`
  提醒：截断时明说"后面的编号没看"，不许把"没扫到"说成"没问题"。

`verify_word.py` 默认项升到 **47 项**，其中新增「编号体检报 N 处 = COM 独立数出 N 处」这一条对账。

## ADR-024 · 宿主集成从 Office.js 换成进程内 COM / Excel-DNA

**状态：已批准 · 2026-11-09 · 运行时 net472**

- **背景**：四件被逼到墙角的事——`.xls`/`.doc` 挂不上 Office.js；每次要手动插入；侧载依赖
  SMB 共享 + 受信任目录 + localhost 证书 + manifest 缓存，任一坏掉就"无法加载"；
  交互链路上有五个可能半开的环节。2026-11-09 一天之内因此中断两次。
- **决策 1：Excel 用 Excel-DNA（`.xll`），Word 用纯 COM。** Excel-DNA 只管 Excel，Word 没有对应物
  （官方 20 个仓库里没有一个涉及 Word）。两者都不选 VSTO：省 VSTO Runtime 安装与清单信任，
  与"绿色包"底线一致。旁证：`word-formula-copilot` 明确为省 VSTO Runtime 而选自实现 COM；
  `NixerOfficeCopilot` 选了 VSTO，代价是 `.pfx` 临时密钥、ClickOnce 108MB、TFM 四写法并存。
- **决策 2：运行时 .NET Framework 4.8。** Win10/11 自带 = **零运行时安装**。已核实 `PDFtoImage 5.4.0`
  提供 `net471` 目标，PDF 渲染链路可保留。代价：不能用 .NET 8+ 运行时 API；`record`/`init` 需
  `IsExternalInit` polyfill。
- **决策 3：页面走 WebView2 虚拟主机映射**（`SetVirtualHostNameToFolderMapping` →
  `https://appassets.local`），资源作嵌入资源释放到 `%LOCALAPPDATA%`。**无端口、无证书**，
  一举删掉侧载四件套。两个第三方项目都这么做（`NixerOfficeCopilot`、`word-formula-copilot`）。
- **决策 4：通信弃 HTTP/SSE，改 WebMessage。** 页面在 `https://appassets.local` 之后，
  调 loopback 就是跨域 + 混合内容。模型流式改为 C# 读流 + 分批 `PostWebMessage`。
- **决策 5：保留一个仅 loopback 的诊断端点。** 验收自动化不能靠人手点；否则"能自己跑的一律自己跑"
  这条就废了。与侧载那套 HTTPS 不同：不进浏览器、不用证书、随机端口写 `%LOCALAPPDATA%`。
- **保留不动**：契约层、Journal + 撤销语义、系统提示词与声称校验、`dry_run` 与真实执行共用
  `planAll`、假宿主方法论、验收脚本骨架、窗格 UI 约定、`users\` 数据落点。
- **作废**：ADR-001（选 Office.js 的理由不再成立）、ADR-017-S（单文件 exe 打包）、
  ADR-018（worker 通道）、ADR-021 里的证书部分。
- **必须先探再信**：Excel-DNA 官方**没有任何 WebView2 样例**（CTP 样例塞的是 WinForms 控件），
  所以 CTP+WebView2 是第三方实践，**不构成官方保证**。按本项目规矩，P0 探针四条全过才动工具层，
  其中"故意抛异常，Excel 不退出"是硬门槛。
- **P0 探针结果（2026-11-09）**：`probe/excel-dna/`（**该工程已于 2026-11-11 归档**）的 net472 / net10.0-windows ×
  `.xlsx` / `.xls` 四组，P0.1~P0.4 全过；两个运行时的 **packed 单文件 xll** 在隔离目录里也四条全过
  （net472 需按官方 `<Reference Pack="true" />` 补 4 行自定义 `.dna`，否则只打进主程序集）。
  **本 ADR 已于 2026-11-09 批准（运行时 net472）**——P1 开工依据是这条拍板，不是探针通过本身。Word 侧（`probe/word-com/`）
  纯 COM 加载项也在 `.docx` / `.doc`（`CompatibilityMode=15/11`）两组跑通同样四条判据，
  `.doc` 兼容模式里能开 CTP+WebView2 面板 → 两个宿主的宿主层都不再是未知数。
  真机四个坑（per-user COM 注册不生效、regasm 的 mscoree/CodeBase 写法、
  `ICustomTaskPaneConsumer` 回调、CTP 必须等文档窗口）见方案 §6「Word 侧补充」。

## ADR-025 · 写批一次提交（`dry_run` 默认 false），安全网收回工具内部

**状态：已批准 · 2026-11-09 · Excel / Word 双侧同步**

- **背景（数字来自真机，不是推演）**：7 张表汇总任务实测 12 步，其中 4 步是"同一批跑两遍"——
  `apply_ops` 预演一次、提交一次，两批就是 4 步，占三分之一预算。
  而 `dry_run` 与真实执行本来就共用 `planOps`（ADR-008）：**预演给出的 plan，
  工具在提交时必然重算一遍**。模型多跑的那一趟没有获得任何它提交时不会得到的信息。
- **决策 1：`dry_run` 默认改 false。** 影响 `apply_ops` / `write_range` / `set_formula` /
  `clear_range` / `word_apply_ops` 五个写工具。
- **决策 2：安全网一条不拆，全部由工具内部承担**（这才是"敢去掉两次往返"的依据）：
  1. 规划失败 → `atomic` 整批不执行，零落盘，返回 `need_fix` 并指出第几条 op；
  2. 会覆盖已有内容 → 返回 `need_confirm`，模型必须先问人；
  3. 提交后回读 ≤2000 格，报 `formula_errors`。
  这三条都不依赖"模型很乖地先预演一次"，而是代码路径上的硬拦。
- **决策 3：`dry_run=true` 保留。** 语义从"必须做的第一步"变成"用户想先看看会改哪些格子"。
- **决策 4：完成态判据跟着改。** `ChatRunner.WroteForReal` 从"显式 `dry_run=false` 才算写"
  改成"**没有显式 `dry_run=true`** 就算写"；参数类型不对（如字符串 `"false"`）算没写，
  因为绑定会失败、工具根本没跑。
- **决策 5：步数必须能量。** 新增 `POST /chat`（走窗格同一个 `RunChatCoreAsync`）+ 
  `tools/devtools/measure_steps.py`：固定夹具、固定意图，脚本自己起 Excel、自己重置、自己读步数。
  没有这条，"改完到底快了没有"只能靠人点一次再口头描述——那不算验过。
- **顺带修掉一个真 bug**：C# 侧 `apply_ops` 不支持"同一批里 `create_sheet` 之后引用新表"，
  规划按批前状态跑、新表那时还不存在，于是模型每次先试一次合成批 → `3 条 op 规划失败` → 退回两批。
  JS 侧（`test-excel-tools.mjs`）早就有这个能力，C# 侧漏了。补法是"本批新建表"乐观规划：
  不校验、不拍快照（新表是空的），只生成 plan，真能不能做交给执行阶段；
  写类 op 仍要求给明确地址（新表 UsedRange 只有 A1，空地址会写错地方）。
- **真机收益（同一夹具、同一意图）**：

  | | 步数 | 耗时 | 序列 |
  |---|---|---|---|
  | 改前 | 12 | 17.8s | ctx → guide → **dry 建表** → 提交建表 → **dry 写值** → 提交 → check → 修 → check → select |
  | 改后 | **3~4** | **6.7~9.0s** | ctx → guide → apply_ops（建表+写值+调宽+冻结一批） → check |

- **代价与已知风险**：
  - 模型少看一次 plan。实测三次预演都没有改变它的方案，且 `atomic` + `need_confirm` 兜住风险；
  - `dry_run=false` 时覆盖判定真正生效，"改现有表"会更多返回 `need_confirm`——
    这是设计意图（覆盖要问人），不是退化；
  - 拆批（如"建表"和"写值"分两批）仍可能发生，但已不是**被迫**的了。
- **不作废 ADR-007 / ADR-008**：恰恰是"规划与执行同一条代码路径"让这次简化成立——
  两条路分叉的话，去掉预演就是真的少了一道检查。

## ADR-026 · 测试必须测「活的那份」：Core 多目标，测试改指向 Core

**状态：已批准 · 2026-11-09 · 为 Word 上 COM 做准备**

- **背景（2026-11-09 实际撞上，不是假想）**：改 Core 的提示词之后，`dotnet test` 228 条全绿，
  但真机行为没变。原因：`OfficeAI.Tests`（net10.0-windows）引不了 net472 的 Core，
  于是 agent 循环、提示词、工具注册表这些测试**全部指向 `OfficeAI.Bridge` 里的副本**——
  而 Excel 加载项跑的是 Core。**测试与实现是错位的：测试守着一份没人跑的代码。**
- **决策 1：Core 改多目标 `net472;net10.0`。** net472 给加载项，net10.0 只为让测试引得到。
  net472 才需要的 `System.Net.Http` 引用与 ReferenceAssemblies 包按 TFM 加 `Condition`。
- **决策 2：把 8 个测试文件从 `OfficeAI.Bridge.*` 改到 `OfficeAI.Core.*`**：
  `ChatRunnerTests` / `ModelLayerTests` / `ClaimDetectorTests` / `TsvTests` /
  `ToolRegistryTests` / `ReadResultTests` / `WordWriteTests` / `JournalTests`。
  只有 `TaskQueueTests` / `WorkerHubTests` 留在 Bridge——那两组测的是 SSE 服务端，
  是 Bridge 独有的东西，与加载项无关。
- **决策 3：Core 的日志是 `CoreLog`（落盘），没有 `ILogger` 的 Null 版本。**
  测试统一用 `TestLog.Instance`（临时目录），不引 `Microsoft.Extensions.Logging` 进加载项。
- **决策 4：跟着 Core 修正了 3 条过时断言**（这些恰恰证明以前测错了对象）：
  1. `步数上限是12` → **40**（Core 早就因为多表任务不够用改成 40，Bridge 那份还是 12）；
  2. `注册的工具清单是稳定的` → 13 个 → **23 个**（Core 的真实清单，旧断言是 Bridge 的 13 个）；
  3. `步数用完时不给工具` → 假派发每次回**不同**内容：回同一份会先被 Core 的无进展检测
     （`StallAbortAt=12`）拦住，测的就不是预算了。
- **自证方法**：把 Core 的 `DefaultMaxSteps` 临时改成 41 → `dotnet test` 立刻红（1 失败）；
  改回来 → 228 绿。**这才是"防线接上了"的证据**，而不是"测试通过了"。
- **不做的**：不给 Bridge 补测试。Bridge 只服务现在的 Office.js 版 Word，
  Word 上 COM 之后它就退役了——现在给它加测试是给待拆的房子刷墙。
  过渡期的约定：**这段时间不改 Bridge**，需要改就等 Word COM 落地。

## ADR-027 · Word 的 COM 注册必须落 HKLM（HKCU 实测走不通）

**状态：已批准 · 2026-11-09 · 结论来自本机实测，不是推测**

- **要解决的问题**：Word 没有 Excel 的 `.xll` 那种"免注册加载项"机制（Word 的对应物 `.wll` 是 C++），
  只能走 COM 加载项。而 COM 加载项要注册 CLSID。**如果 CLSID 能写进 HKCU，Word 就能和 Excel 一样
  用户级、免管理员**——所以这件事值得先探，而不是直接接受提权。
- **实测（Word 16.0 / .NET Framework 4.8 / 64 位）**：

  | # | 做法 | 结果 |
  |---|---|---|
  | 1 | `HKCU\Software\Classes\CLSID\{guid}\InprocServer32` → 存在的 `mscoree.dll` | **0x80070002**（找不到文件） |
  | 2 | 同上，但 InprocServer32 指向**不存在**的 dll | **0x8007007E**（找不到模块）→ 证明系统**确实读到了** HKCU 这条 |
  | 3 | CodeBase 指向不存在的文件 | 与 (1) **错误码完全相同** → 证明 mscoree **没有读** HKCU 的 CodeBase |
  | 4 | 完全不写 CodeBase | 与 (1) 相同 |
  | 5 | 写到 `Wow6432Node`（32 位视图） | 0x800401F3（64 位进程看不到）→ 排除"视图写错"这个解释 |

- **结论**：HKCU 只能让系统"找到 InprocServer32"，**托管 COM 类的激活元数据（Assembly / Class /
  RuntimeVersion / CodeBase）必须放 HKLM**。这是 .NET COM 激活的硬约束，不是我们的实现选择。
  （与 `probe/word-com/install.ps1` 里那句"per-user COM registration is NOT picked up"一致；
  那边报 40154、这边报 70002，都是同一个事实的不同表现。）
- **后果**：**Word 上 COM = 一次管理员注册**。Word 的"绿色"程度低于 Excel——Excel 靠
  `%APPDATA%\...\XLSTART\OfficeAI.xlam` 调 `RegisterXLL` 做到零管理员，Word 没有等价物。
- **把"一次提权"的长期代价压到最低**：
  1. CLSID 的 CodeBase 指向**固定位置**（如 `%LOCALAPPDATA%\OfficeAI\WordAddIn\`），
     项目目录随便挪、随便重建都不影响注册；
  2. 开发期直接指向 `bin\Debug\net472\`，**改完重开 Word 即新版**——和 Excel 的 xlam→xll 一个手感；
  3. `install.ps1` 一次做完三件事：HKLM 的 CLSID（`System32\mscoree.dll` 全路径 + 纯本地 CodeBase）、
     HKCU 的 `Word\Addins\<ProgId>`（`LoadBehavior=3`）、可逆的 `uninstall.ps1`。
- **踩过的两个坑（都要写进 install 脚本）**：
  - `regasm` 写的 `InprocServer32 = mscoree.dll` 与 `CodeBase = file:///` 在本机激活失败（0x80070002），
    必须改成 `System32\mscoree.dll` 全路径 + 纯本地路径 CodeBase；
  - `regasm /regfile` 导出的结构**不含 CodeBase**（那要 `/codebase` 才写），照着它手抄会漏。

## ADR-028 · Word 宿主层落地：COM + CTP，窗格逻辑上收到 Core

**状态：已批准 · 2026-11-09 · 里程碑 1（面板）真机通过**

- **决策 1：Word 走 `IDTExtensibility2` + `ICustomTaskPaneConsumer`**（`.docx` / `.doc` 都验过），
  注册见 ADR-027（CLSID 必须 HKLM）。
- **决策 2：窗格里与宿主无关的部分上收到 Core**，不是复制一份：
  - `Core/Pane/PaneSupport`：模型设置、供应商目录、技能扫描（内置由宿主给）、历史、页面目录；
  - `Core/Pane/PaneLog`：JSONL 证据通道（Excel / Word 各一个文件）。
  为这件事把 `PaneControl` 从 1089 行减到约 900 行（删掉 7 个重复方法）。
  **理由**：2026-11-09 已经在 Bridge/Core 两份提示词上吃过"漂移 178 行"的亏（ADR-026），
  窗格这块当时正准备再犯一次。
- **决策 3：页面只有一份**（`src/OfficeAI.ExcelAddIn/web`），Word 用 `Link` 引用、构建时复制。
  宿主差异只有两处，都在 `host_hello` 里按 `host` 切：输入框 placeholder（工作簿/文档）、
  空态举例（"看看这张表" / "通读一遍"）。**不改两份 HTML**。
- **决策 4：对话历史按宿主分开存**（`chat-history.json` / `chat-history-word.json`）。
  第一次真机就撞上了：Word 面板一打开显示的是"上次让你改的那张表"——因为两边共用一份历史。

### 真机踩的四个坑

1. **`AppContext.BaseDirectory` 在 Word 里指向 `WINWORD.EXE` 的目录**，不是加载项 dll 目录。
   Excel-DNA 会替我们把 AppDomain 基准目录设好，纯 COM 没有这一层。后果：`AppPaths.Root`
   从 Office16 往上找不到项目根，落到 `Directory.GetCurrentDirectory()`（多半是"我的文档"），
   **日志写不进去还被吞掉**——表现是"加载项连上了、一条日志都没有"。
   解法：`WordAddIn` 的**静态构造函数**里从 `Assembly.Location` 往上找 `addin`/`portable`，
   写进 `OFFICEAI_ROOT`（必须早于任何代码碰 `AppPaths`，它是 `static readonly`，第一次访问就固化）。
2. **`COMAddIn.Object` 不保证给 `ICTPFactory`**（本机为 null），必须靠 `CTPFactoryAvailable` 回调。
3. **Word 启动时没有文档窗口**，此刻 `CreateCTP` 报"父窗口无效"；用主线程 Timer 轮询到
   `ActiveDocument` 再建。CTP 里的 ActiveX 控件需要**自己的 CLSID**，注册脚本要一起写。
4. **两个宿主不能共用 WebView2 用户数据目录**（会互相锁）：Excel 用 `users/wv2`，
   Word 用 `users/wv2-word`。

### 判据

`python tools\devtools\verify_word_addin.py`（10 项，真机）：`on_connection` / `ctp_factory` /
`pane_created`(visible+width) / `webview2_ready`(web_dir 下 app.html 存在) / `page_ready` /
`doc_context_matches_com`（日志里的文档名 == COM 读回的），外加"零 internal_error"。
**Excel 侧回归**：`verify_excel_ops.py` 41 条全过（PaneSupport 抽取没有伤到 Excel）。

### 还没做的（里程碑 2~4）

`WordOps` 的 12 个 op（写层）、`check_document`、18766 桥 + `POST /chat`。
当前 `check_document` / `word_apply_ops` 返回 **`unsupported` 并说明"这个版本只能读"**——
假装支持比不支持更糟（模型会以为是自己参数写错，反复重试到预算耗尽）。

## ADR-029 · Word 写层的 COM 段落语义（四条实测结论，别重新猜）

**状态：已批准 · 2026-11-09 · `verify_word_ops.py` 25 项真机全过**

Word 的 12 个 op 在 Office.js 版（`addin/word-tools.js`）里已经验过语义，但**落到 COM 上段落模型完全不同**，
所以写层重写了一遍。下面每一条都是拿 COM 试出来的，不是查文档抄的：

| 写法 | 实际结果 |
|---|---|
| `Range.Text = "W"`（不带 `\r`） | **与下一段合并**，段数 −1 —— 写"一段正文"绝不能这么写 |
| `Range.Text = "W\r"` | 正确，段数不变（段落标记被一起替换，所以要补回来） |
| `Paragraphs.Add()` | 返回的是**最后一段**，赋值等于把它覆盖 —— **会丢用户内容** |
| `Paragraphs(n).Range.InsertParagraphAfter()` | 段数不变，文字并进了下一段 |
| `Paragraphs(n).Range.InsertBefore(text + "\r")` | 正确，段数 +1 |
| 末尾追加：`Paragraphs(last).InsertParagraphAfter()` + 写 `Paragraphs(last+1).Text`（**不带 `\r`**） | 正确，段数 +1 |
| `Paragraphs(n).Range.Delete()` | 正确，**对最后一段也有效**（段数真减一） |

- **决策 1：插段一律换算成"在某一号段之前插入"**（`InsertBefore(text + "\r")`），
  末尾走专门的追加分支。`Paragraphs.Add()` 这条**永久禁用**——它看起来最自然，但会静默覆盖最后一段。
- **决策 2：`replace_text` 走 `Find` 而不是字符串替换。** 字符串替换会连段内局部格式一起抹平
  （加粗/颜色），而 `Find` 只动命中的那几处。
- **决策 3：`set_paragraph_text` 的 `text` 里出现 `\r` / `\n` / `\v` 一律拒。**
  一条 op 变成多段会让同一批里后面所有段落索引错位；要拆段请用 `insert_paragraph`。
- **决策 4：覆盖判定与 Excel 同一套**——目标段有内容且内容会变 → `need_confirm`，
  用户同意后才带 `confirm=true`。`dry_run` 与真实执行共用同一份 plan。
- **契约侧的一条现成约束**：`delete_paragraphs` 只接受 `from` + `to`，不接受 `paragraphs` 数组
  （删段是危险操作，区间写法逼模型把范围说清楚）。写测试时踩过，不是 bug。

**判据**：`python tools\devtools\verify_word_ops.py`（25 项，全部 COM 独立读回对账）：
`dry_run` 一个字不改、写空段直接执行、覆盖非空先 `need_confirm`、`replace_text`、
样式/字体/段落格式、插段/删段后段数、表格与单元格内容、批注、越界拒、结构性 op 必须最后一条、
含换行的 text 被拒、零内部错误。

### 体检（`check_document`）也已接上

同一轮补完，判据是"干净文档必须零问题、脏文档每类必须报出"（和 Excel 的
`check_workbook` dirty/clean 一个思路）。规则名与 Office.js 版对齐，将来两边合并能直接对账：

| rule | 查什么 |
|---|---|
| `placeholder_left` | 残留占位文字（待补充/待定/TODO/TBD/【】…）；**只收明显占位的写法**，"XX" 这种会误伤型号 |
| `heading_level_skip` | 标题跳级（1 级之后直接 3 级） |
| `empty_paragraph_streak` | 连续 ≥3 个空段落 |
| `font_size_variety` | 正文字号超过 4 种 |
| `table_too_wide` / `table_col_blank` / `table_sparse` | 列数 >8 / 整列空白 / 空格子超过四成 |
| `heading_number_level_mismatch` / `heading_number_dup` / `heading_number_gap` | 编号层次 vs 标题样式 / 同级重号 / 断号 |

**已知边界（写在代码注释里，也写在这）**：编号只认"1.2.3"这种阿拉伯数字点分层，
中文数字（"第三章"）不解析。**宁可少报，不要误报**——误报一次用户就不信这个检查了。

## ADR-030 · 撤销是一个工具（`undo`），两个宿主共用

**状态：已批准 · 2026-11-09 · 两侧真机验过（Excel 45 条 / Word 42 条里各 4 条）**

- **背景**：写工具一直在往 journal 里记 `undo_records`，但**从来没有入口去消费它**——
  原来的撤销在 `TaskRunner.UndoAsync` 里，ADR-024 换架构时一起没了。结果两个宿主都是
  "能改不能撤"。而改文档这件事恰恰最需要能退回去。
- **决策 1：新增工具 `undo`，`Host = ToolHosts.Any`。** 撤销不该分宿主——用户不会记得
  "Excel 能撤、Word 不能"。为这一个工具给 `ToolHosts` 加了 `Any`，
  但 **`Any` 只对已知宿主（excel / word）生效**：否则 `ForHost("powerpoint")` 也会拿到 undo，
  把"未知宿主必须零工具"那条保护绕过去（第一次实现就踩了，测试里 `Assert.Empty` 抓到的）。
- **决策 2：恢复计划复用 `Journal.PlanUndo`，执行复用 `Apply`。**
  `PlanUndo` 从 ADR-020 就写好了（含 `PlanWordUndo`，连"结构性改动整批不撤"都处理了），
  一直没人调用。执行仍走各宿主的 `Apply`——校验、覆盖判定、journal 只有一份实现。
- **决策 3：默认预览（`dry_run`），`confirm=true` 才真撤。**
  预览必须走 `dry_run` 而不是"执行但被 need_confirm 挡"：撤销本来就要覆盖当前内容，
  拿 need_confirm 当预览等于什么都没告诉用户。
- **决策 4：结构性改动不撤。** 插段/删段/插表/插目录会改变后面所有段落索引，
  按旧索引回放会把内容写到错段落上。`PlanUndo` 检测到就整批不撤，并说明"用 Office 自己的 Ctrl+Z"。
  提示词里明确要求**照原话转述**，不许换个说法糊过去。
- **决策 5：不给 `task_id` 就撤最近一次**（`Journal.LatestTaskId()`）。用户说"撤回"时不会记得
  那串 `pane-20261109-191925:1`。
- **成本**：工具清单 23 → 24，两侧的"清单是稳定的"测试都显式改了（那本来就是它的作用）。

**判据**：`verify_excel_ops.py` 与 `verify_word_ops.py` 各有四条：
写 → 预览（一个字不改）→ 真撤（COM 读回原值）→ 撤一个不存在的任务必须 `invalid_args`。

### 后记（同日发现）：这个工具一度"上线了但模型看不见"

`undo` 的 `Host` 是 `any`。`ForHost` 认识它，但**发给模型的那条路**（`BuildFunctionSchemas`）
当时是自己比 `Host == host`，于是 `any` 被筛掉——提示词教模型"撤回用 undo"，
模型手里的工具清单里却没有它。症状不会报错：模型只会说"我做不到"或改用别的工具。

为什么当天没发现：单测断言走 `ForHost`（24 个，全绿），线上走 `BuildFunctionSchemas`（23 个）。
**同一件事两处判据，必然漂**——这是本项目第三次栽在"测试和实现不是同一条路"上
（前两次：Prompts 两份漂移 178 行、JS 工具测试测死代码）。

修法：`BuildFunctionSchemas` 的宿主过滤改成调 `ForHost`，判据只有一份。
自证：新加测试 `发给模型的清单必须等于ForHost_含any宿主` —— 把过滤改回 `Host == host` 它立刻红。
`officeai tools` 从 23 变 24，是这条修复最直观的证据。

## ADR-031 · 本地端点上下收一层，名字从「桥」改成「端点」

**状态：已批准 · 2026-11-09 · 行为零变化（两侧真机回归全过）**

- **两个问题**：
  1. **重复**：Excel 的 `HttpBridge.cs`（560 行）和 Word 的 `WordHttpBridge.cs`（466 行），
     其中约 180 行是逐字相同的 HTTP 解析 + TCP 监听 + token 管理。今天已经在 `Prompts.cs`
     上吃过"两份实现漂移 178 行"的亏（ADR-026），这是同一类债。
  2. **名字误导**：叫「桥」会让人以为 ADR-024 退役的那套（独立进程 + HTTPS + SSE + 证书）又回来了。
     它其实只是加载项进程内的一个诊断端点，页面↔加载项根本不经过它（走 WebMessage）。
- **决策 1：TCP 监听、token 装载、HTTP 解析上收到 `Core/Http/LocalEndpoint`。**
  宿主只提供三样：端口默认值、token 文件名、端点处理函数。
- **决策 2：类名改成 `ExcelDiagEndpoint` / `WordDiagEndpoint`**，文件名同步。
  「桥」这个词不再出现在代码里（`grep HttpBridge` 已零命中）。
- **决策 3：`bridge.json` / `word-bridge.json` 两个**文件名不改**。**
  CLI 与验收脚本读它；改文件名是破坏性变更，而它修不了任何实际问题。
  这里要接受一个"名字与现状不完全一致"的尾巴，比改坏一条已验过的握手链划算。
- **收益**：两个文件合计 1026 行 → 约 700 行，少 330 行重复实现；
  以后加 PPT 宿主只需写一张端点表。
- **判据**：`verify_excel_ops.py` 45 条、`verify_word_ops.py` 42 项、`verify_word_chat.py` 10 项，
  重构前后全部通过——**行为一字未变**，这正是"纯重构"该有的证据。

## ADR-032 · Bridge 与 Office.js 那一整套退役

**状态：已批准 · 2026-11-09 · 四道门 + 两侧真机回归全过**

- **背景**：`src/OfficeAI.Bridge`（27 个文件 / 5788 行）与 `addin\`（Office.js 任务窗格 + 两套工具脚本）
  是 ADR-024 之前的架构：独立进程 + HTTPS + SSE + 侧载清单。ADR-024 换成 Excel-DNA xll、
  ADR-028 换成 Word COM 加载项之后，**已经没有任何东西加载它们**：

  ```bat
  grep -rn "api/run\|EventSource\|/sse" src/           :: 零命中（只剩 app.js 注释里一句"相比 Bridge 版"）
  grep -rn "OfficeAI.Bridge" src/ tests/               :: 只剩测试项目对 Sse 那两组的引用
  ```

  不删的真实代价不是磁盘，是**误导**：新人（包括以后的我）看到 `Bridge` 会以为通信还走它，
  而实际路径是 WebView2 `WebMessage`，端点只在验收时被碰（ADR-031）。

- **决策 1：删 `src/OfficeAI.Bridge`、`addin\`、以及只服务它们的打包链**
  （`pack.bat` / `publish.bat` / `tools/portable\` / `dist\`）。
  交付物早就变成了两个加载项（xlam → xll、`install.ps1` → Word COM），绿色包那套没有对象了。

- **决策 2：连着删「测死代码」的测试，而不是留着凑数。**
  删掉：`TaskQueueTests`(6) / `WorkerHubTests`(5) / `test-excel-tools.mjs`(123) /
  `test-word-tools.mjs`(70) / `ContractJsonTests` 里针对 `RunRequest`·`TaskSnapshot`·`FinalPayload` 的 5 条。
  **这不是"验收放宽"，是承认它们保护的是不再运行的代码**——ADR-026 已经把这条写进红线：
  测死代码比没测试更糟，全绿会让人以为防线还在（那 123 条 JS 测试测的是 `addin\excel-tools.js`，
  而线上跑的是 C# `ExcelTools.cs`）。C# 从 228 → 217，减少的 13 条全是死代码，新增 5 条（2 条 ChatEval + 1 条「拒绝无条件」+ 1 条 ChatTurn + 1 条「发出去的清单 == ForHost」）。

- **决策 3：把评测能力上收，跟着 Bridge 一起死是不行的。**
  `ChatEval`（19 条用例：意图 → 它选的工具/op 对不对）原来挂在 `/api/dev/eval` 上。
  移到 `Core/Model/ChatEval.cs`，由 **`officeai eval`** 驱动（`tools\devtools\run_eval.py` 改成薄壳）。
  它不需要 Excel、不需要端点、不需要窗格——工具派发换成读夹具，所以本来就不该依赖一个服务进程。
  顺手补两处：
  1. `host: ToolHosts.Excel` 必须显式传，否则 Word 那套工具也发给模型，失败会看着像提示词退化；
  2. 夹具补上 ADR-024 之后新增的读/校验工具（`check_workbook` / `load_guide` / `get_layout` /
     `read_selection` / `read_sheet_features` / `find_cells` / `read_formats` / `get_workbook_context`）。
     **原来没补的后果不是"少测几条"，而是把合法行为判成失败**：提示词要求改完必须体检，
     体检一吃 `invalid_args`，整条用例就变成"最终信封不是成功"（首轮 11 条失败里 7 条栽在这）。
  结果：**19/19**（修完 `g03` 之后；修之前 18/19）。

- **决策 4：根目录判据必须与 `addin\` 脱钩。**
  `AppPaths.ResolveRoot` 和 Word 加载项的静态构造都靠「目录里有 `addin\`」认项目根。
  删掉 `addin\` 后这事只是**碰巧**还能工作（根上有个 `portable` 标记）——
  哪一天 `portable` 丢了，两个加载项就找不到 `users\`，表现为"日志静默消失、配置像被重置"。
  新增 `Core/RootMarker`：`portable`（绿色包）/ `OfficeAI.slnx`（开发树）/ `addin`（老布局，留着不花钱），
  两处都改成调它。判据只有一份，不可能再漂。

- **决策 5：CLI 里的 `Bridge` 类改名 `Endpoint`。**
  ADR-031 说"「桥」这个词不再出现在代码里"，但 CLI 那个 HTTP 客户端还叫 `Bridge`。
  它现在只是 TCP 客户端，对端是加载项进程内的 `ExcelDiagEndpoint` / `WordDiagEndpoint`。
  **`bridge.json` 文件名仍然不改**（ADR-031 的理由不变：脚本与两个宿主都读它）。

- **判据**：
  - `check.bat` 四道门（217 C# / render / format）全过；
  - Excel 真机 `verify_excel_ops.py` **48 条**全过（根目录判据换了，行为没变；另补了 2 条覆盖确认判据）；
  - Word 真机 `verify_word_ops.py` / `verify_word_chat.py` 全过；
  - `officeai eval` **19 条全过**；
  - `grep -rn "OfficeAI.Bridge\|HttpBridge" src/ tools/ tests/` 零命中。

- **`g03` 的死结，以及为什么它不是"实现退化"（已修，同日）**：
  这个用例原本靠 `canned: need_confirm` 模拟"覆盖要先确认"，而夹具的拒绝条件是
  **"模型没带 confirm"**——ADR-025 之前成立的假设。ADR-025 把提示词改成"用户要改就直接 confirm"后，
  模型必然带，拒绝分支永不触发，于是用例的**触发条件和它自己的断言互相抵消**，必红。
  修法是让夹具**无条件拒绝**（模拟受保护区域，不看 confirm），用例去掉"禁止 confirm"，只留
  "最终信封必须是 `need_confirm`"。判据也随之说清：评测看的是**工具轨迹 + 最终信封**，
  不看模型措辞（措辞那层由 `ChatRunner` 的"声称改了但零写入"纠正一轮，它不是验收判据）。
- **顺手补的真缺口**：Excel 侧 45 条真机判据里**从来没有测过 `need_confirm`**（全都直接带 confirm 写），
  这道安全网原来只靠上面那个"模拟拒绝"的评测用例兜底——而那只验模型、不验工具。
  已补两条：不带 confirm 写非空格子必须回 `need_confirm` 且**一格未动**；带 confirm 才改。

- **清 `release\` 时挖出的活口（值得单独记一条）**：
  删目录本身没问题，但**它里面的 `OfficeAI.Bridge.exe` 当时还在跑**（PID 708，16:23 启动，占着
  `127.0.0.1:18765` 和它自己的日志文件）。表现是：`rm` 报 `Device or resource busy`，
  一个 867 字节的日志怎么都删不掉——顺着句柄才找到进程。
  更关键的是**它为什么会起来**：`%APPDATA%\...\Startup\OfficeAI Bridge.lnk` 还在，
  指向那个已被删的 exe；每次登录都会试着拉起它（exe 不在了就静默失败，在就复活）。
  → 已 `Stop-Process` + 删自启快捷方式（都先备份），注册表 `Run` 三处确认无残留。
  **教训**：退役一个后台服务 = ①停进程 ②清自启（快捷方式 / Run 键 / 计划任务）③再删文件；
  只删目录会留下"文件没了但进程还在写日志"的鬼状态。

- `release\` 已删（68MB）。里面唯一算数据的只有 13KB：`chat-history.json`（10-26）+
  `journal-20261026.jsonl`（10-26）+ 两段旧桥日志 + 那个自启快捷方式，
  全部备份在 `%TEMP%\officeai-release-users-20261109\`，确认不需要后可直接删。
  `model.env` 本来就不在里面（项目的 key 只在 `users\model.env`）。

## ADR-033 · 口径校准：提示词 / 契约 / 文档分「现状」与「历史」，清单只从注册表生成

**状态：已批准 · 2026-11-10 · `check.bat` 218 条 + `officeai eval` 19/19 + Word 真机回归全过**

- **背景**：第二轮口径校准查出 4 处漂移；
  动手时又挖出 3 处**会直接误导模型**的，都不是"文档旧"而是"模型看得见"：
  1. `word_probe` 的契约 description 仍写「返回 WordApi/OfficeApi 版本集合」，实现里却是
     `word_api: "n/a（COM 加载项）"`——`[Tool]` 的 description 会进发给模型的 function schema；
  2. 同一个探针的返回行写「可写：否（当前版本只能读）」，而 Word 实际有 12 个写 op，
     模型一探就被劝退；
  3. `ExcelTools.Implemented` 手写 23 个漏 `undo`，`ExcelDiagEndpoint /ping` 的 `tools` 一直报 23，
     而 `officeai tools` 与 `ForHost(excel)` 都是 24。**这是真计数 bug**。
- **决策 1：Word 提示词改纯 COM 口径。** 去掉 `body.paragraphs`、「WordApi 特性先 word_probe」、
  「`tablesOfContents` 桌面版才有、网页版宿主没有」；索引空间写成 COM 的 `Document.Paragraphs`，
  `insert_toc` 如实写明「只插不刷新」（P1-3 补刷新之前不许说"目录已生成"）。
  铁律、撤销、收尾体检三节**一个字不动**——这轮是口径校准，不是改策略。
- **决策 2：未知工具 / 未知 op 的可用清单只从单一真源生成。**
  新增 `ToolRegistry.UnknownTool(host, name)`，清单从 `ForHost` 出，ExcelTools / WordTools 的
  default 分支都调它；`ExcelTools.Implemented` 也从 `ForHost(excel)` 生成（`/ping` 与探针仍读它）；
  `WordApplyOpsArgs.KnownOps` 公开顺序稳定的数组，`Vocabulary` 与 `WordOps` 的未知 op 提示都从它出
  （原来手写的那份还漏 `restore_block`）。
  **理由**：这是 ADR-026 / ADR-030 后记 / ADR-032 之后第四次栽在「同一件事两处判据」——
  手写清单漏一个工具不会报错，只会让模型在错误提示里永远看不见它，然后反复重试到预算耗尽。
- **决策 3：删死代码，注释跟着实现走。** `WordTools.NotYet()` 早已无人调用，话术还停在
  「当前版本能读不能写」；类注释「里程碑 1 只接了读」改成现状（7 工具 / 12 op / 10 条规则）。
  `export_pdf` 的 description 去掉「桥的 data/exports」——桥已随 ADR-032 退役。
- **决策 4：文档分「现状」与「历史」两层，不再混排。**
  `officeai-tools.md` 顶部加导航（一~五节是历史传输层）、§六 23→24 / 体检 5→6 条、
  §七整节重写为纯 COM（7 工具 / 12 op / 10 规则）；`officeai-tasks.md`（**已于 2026-11-11 归档**）的「当前待办」改名
  「历史执行顺序快照」并指向 r2 §7（原节里重复的 `[ ]` 是 11-09 前的副本，极易误读）；
  首轮核查 §2.2 与 ADR-023 标注「写于 Office.js 时代，前提已由 ADR-027/028/029 推翻」。
  ADR 里保留的旧词全落在带「历史」标注的段落里，是证据不是现状。
- **判据**：
  - `grep "WordApi\|body.paragraphs\|网页版宿主" src/ --exclude-dir=bin --exclude-dir=obj` **零命中**；
    docs 侧只剩 ADR-023（带历史标注）与两轮核查证据；
  - `dotnet test` **218**：新增 `未知工具的报错清单必须等于ForHost_不手写第二份`
    （把清单改回手写即红），`ModelLayerTests` 加负向断言钉住 Word 提示词；
  - `check.bat` 四道门全绿；`officeai eval` **19/19**（改提示词后必跑，耗时 91s）；
  - `verify_word_chat.py` 10 项 / `verify_word_ops.py` 42 项 / `verify_excel_ops.py` 48 条真机回归全过，
    COM 独立读回对账。

> **未闭合（已由 ADR-034 关掉第一条）**：本轮只把「工具 / op 清单」这一处单一真源补齐。
> r2 §7 的 P0-3（指南从 validator 生成 + Word 侧按需指南）当时仍待做；
> P0-1/P0-2（check 结果带可执行 `suggest`、查→修闭环）到 ADR-034 之后仍待做；
> 当时 8 份 `Core/Guides/*.md` 仍是手写且只服务 Excel。

## ADR-034 · 指南单一真源 + Word 按需指南（r2 P0-3）

**状态：已批准 · 2026-11-10 · `check.bat` 四道门（225 C#）+ `core-smoke` 56 条 + `officeai eval` 19/19 + 三套真机回归全过**

- **背景**：r2 §3 P0-3 的原话是「8 份 md 手写、只服务 Excel；契约 record、指南 md、提示词 op 列表三处各写一遍」。
  实测比这更碎：**指南目录手写了 4 份**（`GuideCatalog.Catalog`、`load_guide` 的 `[Tool]` description、
  Excel 提示词 8 个 bullet、Word 提示词手写的 10 个 op 名），**53 个 Excel op 名字也写了 4 份**
  （`ApplyOpsArgs.Vocabulary`、`ExcelOps.Implemented`、`OpItem.Op` 的 Description、8 份 md）。
  Word 侧则完全没有 `load_guide`。项目在 ADR-026 / ADR-030 后记 / ADR-032 已三次栽在「一处判据、两个调用方」。
- **决策 1：`Contracts/Tools/OpCatalog.cs` 是唯一定义处。**
  `OpSpec`（op 名 / 归属指南 / 一句话说明 / 是否内部）共 Excel 53 + Word 12；
  `GuideSpec`（指南名 / host / 说明 / 契约 record 类型 / `nameof` 字段组）共 12 份。
  `ApplyOpsArgs.Vocabulary`、`ExcelOps.Implemented`、`WordApplyOpsArgs.KnownOps`、
  `WordApplyOpsArgs.VisibleOps`、指南 op 表全部从它生成。
  **字段组用 `nameof(OpItem.Xxx)` 强绑定**：改属性名在编译期就跟着变，写 snake_case 字面量会被
  `每份指南都能渲染出契约生成的op表与字段表` 当场抓红。
- **决策 2：`GuideCatalog` 只做 host 分发、读文件、渲染。**
  `NamesFor/Summary/Directory/ToolDescription/Load(names, host)/Read(name, host)` 全部带 host；
  Excel 读不到 `word_*`，反过来也一样（跨宿主只回 `missing`，不失败）。
  每份 md 末尾挂 `{{OPS}}` / `{{FIELDS}}`，Load 时替换成从 `OpCatalog` + 契约 `[Description]` 反射生成的表。
  用户覆盖仍走 `users/guides/<name>.md`，不改变资源命名。
- **决策 3：目录与可用 op 清单改成生成，不再手写。**
  `Prompts.SystemPrompt` / `SystemPromptWord` 从 `const` 改 `static readonly`，
  模板里的 `{{GUIDE_DIRECTORY}}` / `{{WORD_OPS}}` 由 `GuideCatalog.Directory(host)` 与
  `WordApplyOpsArgs.VisibleOps` 替换；`load_guide` 改 `Host=any`，attribute 里不再列名字，
  运行时 description 由 `ToolRegistry.Describe("load_guide", GuideCatalog.ToolDescription())` 覆盖
  （attribute 只能写常量，动态清单必须走这一步，**发给模型的 schema 也要是这一份**）。
  Excel / Word 共用 `GuideCatalog.LoadForTool` 执行体，删掉 `ExcelToolsExtra` 里第二份拼装逻辑。
- **决策 4：新增 4 份 Word 指南**（`word_writing` / `word_formatting` / `word_structure` / `word_review`），
  写的是真机试出来的规矩：预览截断、结构性 op 必须最后一条、`Paragraphs.Add()` 会覆盖最后一段、
  `delete_paragraphs` 用 `from`+`to`、`insert_toc` 只插不刷新、体检 10 条规则与撤销边界。
  8 份 Excel 指南只追加生成标记，原有经验文字不动。
- **判据（全部实跑）**：
  - 「改一个 op 的字段名，指南正文 / schema / 提示词目录同步变化」→ 字段速查表由 `nameof` + 反射生成，
    `Prompts` 目录与 `load_guide` description 由 `OpCatalog.Guides` 生成；
    `GuideSourceTests` 7 条钉住三处相等，且每个字段必须在 `BuildParametersSchema` 里真实存在；
  - **两次自证**：摘掉 `registry.Describe` → `load_guide的描述由目录生成…` 立刻红 1 条；
    把 `nameof(WordOpItem.StyleBuiltIn)` 换成字面量 `"style_built_in"` → 立刻红 2 条（渲染抛「契约里没有这个属性」）；
  - `dotnet test` **225**（新增 7 条，另把 Word 工具清单 7→8 的断言同步更新，改动瞬间红过 1 条）；
    `core-smoke` **56**（新增 host 隔离 / Word 渲染 2 条，顺带修掉 ADR-024 时代遗留的 29/23/6 硬编码）；
    `check.bat` 四道门全绿（build 0 警告 / 225 / render / format）；
  - `officeai eval` **19/19**（84.5s）；`verify_excel_ops.py` 48 条 / `verify_word_ops.py` 42 项 /
    `verify_word_chat.py` 10 项全过（改了提示词，按 02 章规矩必跑），Word 一句话驱动仍是 3 步；
  - 顺手修 `officeai tools --host word`：原来 `Tools()` 写死 `host: "excel"`，
    `--host` 被静默忽略，回 24 个 Excel 工具——**诊断命令在说谎**。改为解析 `--host` 并校验只认
    excel / word；实测 `tools` 24、`tools --host word` 8（含 `load_guide`）、`--host powerpoint` 退出码 1。
- **未闭合**：~~P0-1 / P0-2 查修闭环~~（**已由 ADR-035 完成**）、
  P0-4 失败详情加厚、P0-5 渲染二选一、P1 Word 表格结构/页眉分节/目录刷新。
  `OpItem.Op` / `WordOpItem.Op` 的 `[Description]` 里那份 op 名单**仍是常量**（attribute 无法动态生成），
  已由 `op名只从OpCatalog取_契约描述也不许漏` 钉住，属于「测试护栏」而非「生成」。

## ADR-035 · 查修闭环：check 给可直接提交的 suggest，Word 表格问题修得掉

**状态：已批准 · 2026-11-10 · `check.bat` 四道门（231 C#）+ `core-smoke` 56 + `officeai eval` 19/19
+ Excel 52 / Word 47 / Word chat 10 三套真机全过**

- **背景**：r2 §0 结论 2——「最该先动的不是加 op，是补闭环」。`check_document` 能报
  `table_too_wide` / `table_col_blank` / `table_sparse`，写侧却只有 `insert_table`；两侧 check 都只回文字，
  模型得自己把一句中文翻成 op（字段名靠猜，白花一轮甚至改错）。
  另发现 ADR-033 漏网的**三处孤儿能力描述**：提示词、`word_formatting.md`、`word_review.md`、
  `officeai-tools.md` 里教了 `suggested_style_built_in` / `heading_number_style_mismatch` /
  `numbering_partial` / `heading_number_out_of_order`，代码里**一个都不存在**。
- **决策 1：`suggest` 不手写字段名，直接序列化契约 record。**
  新增 `Contracts/Tools/CheckSuggest.cs`：`Excel(rule, OpItem)` / `Word(rule, WordOpItem)` 用全项目唯一的
  `JsonConfig` 把 record 序列化成 `JsonObject`。产出天然就是一条能原样塞进 `ops[]` 的 op，
  字段名 / 命名策略 / schema **同源**；给 op 加字段时 check 侧一行都不用动。
  顺手给 `WordOpItem.IsRestore` 加 `[JsonIgnore]`（计算属性本来就不该进 wire，只读属性也不进 schema）。
- **决策 2：规则名、规则→修复 op、结构性标记都收敛到 `OpCatalog`。**
  `CheckRules`（Excel 6 / Word 10 条）是规则名唯一清单，两侧 `detail.rules` 由 `ForJson(host)` 生成；
  `OpSpec` 加 `Fixes`（这个 op 能修哪些规则）与 `Structural`（是否改结构）。
  `CheckSuggest.Build` 三重校验：规则在 `CheckRules` 里、op 在 `OpCatalog.Names(host)` 里、
  `OpCatalog.FixFor(host, rule) == op`——任一不成立就抛，不静默发出一条修不掉的建议。
  `WordApplyOpsArgs.StructuralOps` 与 `Prompts.WordStructuralLine()` 都从 `OpCatalog.StructuralOps(word)` 出，
  Preflight 的拒绝理由也用同一份；原来这个集合在契约、错误提示、提示词里各写一遍。
- **决策 3：新增 `delete_table_column`（table / column / count），让三条表格规则修得掉。**
  倒序删列避免索引位移；**只删整列空白的列是安全的**，列里有内容一律 `need_confirm`；
  属于结构性 op（表格单元格段落也在 `Document.Paragraphs` 里，删列会挪动后面所有索引），
  不记 journal、撤不了（与 `insert_table` 同规矩，ADR-030）。
  27 列的表 `suggest` 给 `column:9, count:19`，**一次删到 8 列**，check 再跑就不报了。
  `table_sparse` 在没有整列空白时**不给 suggest**——空格子缺什么只有用户知道，不编内容。
- **决策 4：提示词与指南写清工作流、清掉孤儿字段。**
  两份提示词都加「带 `suggest` 的 issue 原样放进 `ops[]`，改完再 check 一次」；
  Word 另加「结构性 suggest 一批只能有一条，逐条提交、每次重新 check」。
  `suggested_style_built_in` → `suggest`，`numbering_partial` → `truncated` / `next_offset`，
  `heading_number_style_mismatch` → `heading_number_level_mismatch`（且 `set_style` 只是候选、先问人），
  `heading_number_out_of_order` 整条删除。四份文档 / 指南同步。
- **判据（全部实跑）**：
  - 「造脏 → suggest 不经改写原样提交能修掉 → COM 独立读回 → 再 check 消失」：
    Excel `M` 列压到 3 字符宽 → suggest `set_col_width(width=50)` → **COM 读回 50.0** → 再 check 该 rule 消失；
    Word `3×27` 空表 → suggest `delete_table_column(count=19)` → **COM 读回 8 列** → 再 check `table_too_wide` 消失。
  - `CheckSuggestTests` 6 条钉住：suggest 反序列化回来能过 `Preflight`、字段名都在反射 schema 里、
    规则与 op 同源、跨宿主不串、结构性清单只有一份、提示词无孤儿字段；
  - **两次自证**：从 `delete_table_column.Fixes` 里摘掉 `table_sparse` → 红 1 条；
    让 `StructuralOps` 漏掉新 op → 红 1 条；改回恢复 231 绿。
  - `dotnet test` **231**、`core-smoke` **56**、`officeai eval` **19/19**（85.3s）、
    `verify_excel_ops.py` **52 条** / `verify_word_ops.py` **47 项** / `verify_word_chat.py` **10 项**全过，
    Word 一句话驱动仍 **3 步 / 4.7s**（步数没退）。
- **未闭合**：~~P0-4 失败详情加厚~~（已完成 ADR-036）、
  ~~P0-5 渲染二选一~~（已完成 ADR-037 · 改真话）、
  ~~P1 目录刷新 / 书签~~（已完成 ADR-038；原句「insert_toc 只插不刷新」已被真机证伪，见该 ADR）、
  P1 表格结构其余 op / 页眉分节、P2 Excel 体检宽度与链接管理。
  `table_sparse` 无空白列时仍只能由人补内容。

## ADR-036 · 失败详情加厚：让模型一轮改对，且清单只从真源出（r2 P0-4）

**状态：已批准 · 2026-11-10 · `check.bat` 四道门（241 C#）+ `core-smoke` 56 + `officeai eval` 19/19
+ Excel 55 / Word 53 / Word chat 10 三套真机全过**

- **背景**：`need_fix` 的 `detail.failures[]` 只有 `op` / `code` / `message`。模型写错一个 op 名、
  段号越界或字段名拼错，只能"再猜一轮"；`plan.Suggestion` 明明算过，却从来没进过失败信封。
  两侧宿主还各手写了一份 `failures.Add(new JsonObject {...})`——同一件事两处判据，本项目栽过三次。
- **决策 1：`Contracts/Tools/FailureHints.cs` 是唯一的失败详情组装处。**
  `usage` = 该 op 的目录项（`OpCatalog` 的 guide / note）+ 所属指南的字段表
  （`ContractFields` 反射契约 record 的 `[Description]` 与命名策略）+ 模型刚提交的 op 原文；
  `available.ops/guides` = `OpCatalog.Names(host)` / `GuidesFor(host)`；
  `did_you_mean` = 编辑距离最接近的 op 名；`valid_range` 与 `available.sheets` 由宿主把
  **COM 读到的真实值**（段数 / 表数 / 工作表名）传进来，不许在代码里写第二份清单。
  `FailureHintContext` 缓存清单，每条 failure 深拷贝；ExcelOps / WordOps 的规划失败与执行异常
  四处手写组装全部改成调它，`fix` 顺带把以前丢掉的 `plan.Suggestion` 接上。
- **决策 2：开流前被拦下的失败也带 hints。**
  `FailureHints.Attach` 给 `ApplyOpsArgs` / `WordApplyOpsArgs` 的 `Preflight` 结果挂 `detail.hints`，
  **保留原有 detail**（如 `blocked_ops`）；`ToolRegistry.UnknownTool` 与 `TryBind` 的未知工具名给
  `did_you_mean`（清单从 `ForHost` / `_tools.Keys` 出），`ops[0].addres` 这类拼错的字段给
  `detail.hints.did_you_mean_fields`（候选从嵌套 record 的 schema 反射，不手写）。
  两条路最终都经 `ChatRunner.Compact` 原样回灌 `detail`，模型确实看得到。
- **决策 3：字段类型映射也只有一份。**
  抽出 `ContractFields.Docs(GuideSpec)`，`GuideCatalog.RenderFields`（指南 `{{FIELDS}}` 表）与
  `usage.fields` 同用它；原来 `GuideCatalog` 里私有的 `TypeName` 删除。改一个契约字段，
  schema / 指南正文 / 失败详情同一次编译一起变。
- **决策 4：提示词只加一句话，不把 hints 里的清单抄进提示词。**
  两份提示词都写「`usage` / `valid_range` / `available` / `did_you_mean` / `fix`，照它一轮改对；
  开流前的 `invalid_args` 看 `detail.hints`」。先写过三行展开版，实测 system 变长无收益，缩回一行。
- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **241** = 231 + 10、render、format）；
    `core-smoke` **56**；`officeai eval` **19/19**（最终版提示词复跑 86.5s）。
  - **真机 COM 独立对账**：Word 越界 failure 的 `valid_range.paragraph = 1..11` / `table = 1..1`
    与 `Document.Paragraphs.Count` / `Tables.Count` 相等；Excel `available.sheets` 与 `Worksheets`
    逐个相等；拼错 `set_col_widht` / `set_paragraph_txt` 的 `did_you_mean` 分别给回真名。
    `verify_excel_ops.py` **55 条**（+3）、`verify_word_ops.py` **53 项**（+6）、
    `verify_word_chat.py` **10 项**全过。
  - **两次自证**：把 `Available` 的 `OpCatalog.Names(host)` 换成手写子集 → 红 1 条；
    让 `WordApplyOpsArgs.Preflight` 的 `Hinted` 直接返回原信封 → 红 2 条（`TryBind` 与 `Preflight`）；
    恢复后 241 绿。测的是**线上真走的那条路**。
- **步数如实记录（不宣称"没退"）**：干净环境下 Excel 成功轮 **4 / 6 / 6 步**（8.2 / 10.5 / 8.4s），
  Word **4 / 3 步**，Word chat **4 步**。01 章的「Excel 3~4 步」写于 ADR-035 之前；6 步那两轮是
  模型按 `check_workbook` 的 `suggest` 多跑一轮「修 → 再 check」，同一份提示词下 4 步也出现，
  属于模型行为波动 + 查修闭环带来的额外一轮，**新基线需单独复测归因**，本轮不改写基线数字。
  脏环境另有假象：失败轮曾逐表 `read_range` 撞 `0x800A03EC`、重试 2 次后停。
- **运维发现**：`measure_steps.py` 结尾的 `xl.Quit()` 会留下 `/automation -Embedding` 隐藏 Excel，
  同时占着 18766 和 `bin/Debug/net472` 的 dll —— 下一轮 `/chat` 卡在「Excel 主线程 60 秒没响应」、
  `dotnet build` 报 `MSB3026/3027`。**跑完先清残留实例再 build / 再测**（已写进 08 章）。
- **未闭合**：~~P0-5 渲染二选一~~（**已完成 ADR-037 · 改真话**）、~~P1 目录刷新 / 书签~~（已完成 ADR-038）、
  Excel 步数基线复测归因、P1 表格结构其余 op / 页眉分节、P2 Excel 体检宽度与链接管理。

## ADR-037 · P0-5 渲染看图：不改能力，把承诺改成真话（r2 P0-5）

**状态：已批准（用户拍板「改真话」）· 2026-11-10 · `check.bat` 四道门（245 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + `measure_steps.py -n 3` 4/4/4**

- **背景**：`Prompts.cs` 第 7 条写「如果某个工具返回了渲染图，图会作为图片消息附在对话里」，
  「其它约定」里还把「截图（看这屏）」当作可用的兜底。但 ADR-032 退役 Bridge / Office.js 时，
  `PrintWindow` 截图与 PyMuPDF / PDFtoImage 的 PDF→PNG 渲染器一并下线。现状是
  **两端都在、中间断了**：`export_pdf` 用 COM `ExportAsFixedFormat` 只返回 `path` / `bytes`；
  `ChatRunner.LoadImages` / `ChatDtos.UserSees` / `ChatClient` 的 `image_url` 回灌管道完整保留，
  但全项目 `detail.images` **零个生产者**，`seedImages` 也**零个传值调用方**。
  模型永远等不到那张图，还可能反过来声称「看过图」。r2 §3 把这条记为 P0-5。
- **决策 1：三选一取「改真话」，不补能力、不硬删半句。**
  ① 补 PDF→PNG 要重新引入 Python 渲染子进程或 .NET PDFium 依赖，与 ADR-032「纯 COM」方向相悖，
  且等于让模型自行触发「把工作簿内容渲染成图发到云端」——ADR 里 `screen` 刻意不做成模型可调用工具，
  正是为了把这件事留给**用户按按钮**决定。② 直接删掉那句会连「别声称看过图」这条行为约束一起丢掉。
  ③ 改成真话：明说当前没有看图能力，给可执行的替代路径，并把同类孤儿描述一起校准。
- **改动清单**：

  | 处 | 改成 |
  |---|---|
  | `Prompts.cs` 铁律 7 | 「没有看图能力，别等图」+ 别声称看过图 + 版式判断用 `get_layout` / `check_workbook` + 用户要看效果用 `export_pdf` 拿路径 |
  | `Prompts.cs` 其它约定 | 去掉「截图（看这屏）只留给…」，改为「当前没有截图 / 渲染图能力，这两处的结构化结果就是判断依据」 |
  | `ReadTools.cs` `export_pdf` | description 去掉「桥的 `data/exports`」，写明「只给路径、不返回图片；用户要自己看效果时用它，别拿它核对排版」 |
  | `ReadTools.cs` `read_attachment` | 活工具的注释还写「由桥本地执行 / Office.js 沙箱」，改为「加载项进程本地读文件」 |
  | `ChatRunner.cs` 三处注释 | `seedImages` / `LoadImages` / `MaxImageBytes` 明确标为**预留管道**、当前不触发；**逻辑一行没动** |
  | `officeai-tools.md` `screen` 段 | 补「已下线 + ADR-037 不补回」状态；历史节的参数表保持原样，不把历史规格改写成现状 |
  | `officeai-tasks.md` T8b（**文件已归档**） | 从「当前 / 未开始」改为「已决定不做」，原计划保留作判据来源 |
  | ADR-013 | 加状态行，避免旧决策被当成现状 |

- **决策 2：保留回灌管道，但用测试钉住「真话」。**
  `LoadImages` / `UserSees` 是零成本预留，删掉反而要重搭；代价是必须防止有人把承诺悄悄加回来。
  新增 `PromptCapabilityTests.cs` 4 条：两份提示词不许出现旧承诺 5 个变体；Excel 提示词必须写出
  「没有看图能力」+ 三条替代路径（含线上真正发出去的 `SystemPromptWith`）；`export_pdf` 的
  `[Tool]` description 与 `BuildFunctionSchemas` 发给模型的那份**相等**且明确不产图；
  注册表里不许凭空多出出图工具——最后一条是「真话」的事实底座，哪天真补了产图能力它会先红。
- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **245** = 241 + 4、render、format）；
    `core-smoke` **56**；`officeai eval` **19/19**（91.6s）；`officeai tools` **24** / `--host word` **8**。
  - **两次自证**（均不带 `--no-build`，避免旧 dll 假绿）：铁律 7 改回旧承诺 → 红 2 条；
    `export_pdf` description 漂回「桥的 / 核对排版时用它」→ 红 1 条；恢复后 245 绿。
  - `measure_steps.py -n 3` = **4 / 4 / 4 步**（10.0 / 7.4 / 7.7s），轨迹都是
    `get_workbook_context → load_guide → apply_ops → check_workbook`。
    ADR-036 记的 4/6/6 属模型行为波动，**本轮不改写 01 章步数基线数字，仍待单独复测归因**。
    跑完照 08 章清掉 `/automation -Embedding` 隐藏 Excel，Excel 进程归零。
- **反转条件**：日常交付变成「排版 / 汇报页要看画面」时可重启 ① 补 PDF→PNG，
  届时按 ADR-013 的页数约束做，**必须同时改**提示词第 7 条、`export_pdf` description、
  本 ADR 与 `PromptCapabilityTests`，不许只加一半。
- **未闭合**：~~P1 目录刷新 / 书签~~（**已完成 ADR-038**）、Excel 步数基线复测归因、
  P1 表格结构其余 op / 页眉分节、P2 Excel 体检宽度与链接管理。

## ADR-038 · P1 序 3：目录刷新闭环 + 书签，并把「只插不刷新」改成真话

**状态：已批准（用户「继续执行」开工 P1）· 2026-11-10 · `check.bat` 四道门（253 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 68 项 / chat 10 项 + `measure_steps_word.py` 3/3 步**

- **背景**：r2 §3 P1 表序 3 标「先补这条」，原判据写「已有 `insert_toc` 插完是空目录，刷新后目录条目数 = 标题数」。
  **动手前先跑独立 COM 把这句判据证伪了**：`TablesOfContents.Add` 当场就生成 3 条条目
  （3 个内置标题 → 目录 3 条、段数 5→8）。真正的问题是标题改动 / 增删之后 TOC 不自动重算；
  而且 `doc.Fields.Update()` 返回 0 却一条都不刷，**只有逐个 `TablesOfContents[i].Update()` 才有效**。
  旧提示词与指南里的「只插不刷新 / 插完是空目录」是假话，与 ADR-037 同类。
- **决策**：不引入任何外部依赖，只补 COM 已有的域与书签对象，做成查修闭环：

  | 落点 | 改动 |
  |---|---|
  | `OpCatalog.Word` | 新增 `update_fields`（`Structural=true`、`Fixes=["toc_stale"]`）/ `insert_bookmark`；Word 15 op、模型可见 13 |
  | `WordOpItem` | 新增 `bookmark_name`；`Op` description 同步（`GuideSourceTests` 漏一个就红） |
  | `WordWriteTools` | `CheckFields` 两个 case：书签名按 COM 真规则校验（字母/汉字开头、无空格、≤40）、必须给 paragraph |
  | `WordOps` | `UpdateFields` = 逐个 `TOC.Update()` → `doc.Fields.Update()` → 各节页眉页脚 story；`InsertBookmark` 查同名、修正范围吸附、读回文本自检 |
  | `WordCheck` / `CheckRules.Word` | 新增第 11 条 `toc_stale`，suggest 是零参数 `{"op":"update_fields"}` |
  | 提示词 / `word_structure.md` | 改成真话；op 表与字段表仍从契约 `{{OPS}}` / `{{FIELDS}}` 生成 |

- **真机踩到的两个 COM 坑**（都不是猜的）：
  1. 紧跟 TOC 域的段落，`Bookmarks.Add` 会把范围起点一路吸附到文档开头（段落 4 的书签变成 `0..252`）。
     只有**检测到被吸附**才把起点后移一格；普通段落盲移会吃掉第一个字。插入后必须读回范围文本与目标段逐字比对，
     对不上就删除书签并报错——绝不静默留一个覆盖整篇的书签。
  2. 同名 `Bookmarks.Add` 会**静默覆盖**旧书签而不新增（`Count` 不变），规划阶段用 `Exists` 挡住。
- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **253** = 245 + 8、render、format）；
    `core-smoke` **56**；`officeai eval` **19/19**（89.5s）；`officeai tools` 24 / `--host word` 8。
  - `verify_word_ops.py` **68 项**（53 + 15）：`insert_toc` 条目 3、段数 8；普通段落书签不丢首字；
    同名 / 非法名被拒且旧书签不移位；造脏（一段改 Heading2）→ `toc_stale` 报出且 suggest 精确等于
    `{"op":"update_fields"}` → **先手动 `doc.Fields.Update()` 证明条目仍为 3** → 原样提交 suggest →
    COM 读回条目 4、段数 9 → 再 check `toc_stale` 消失。
  - `verify_word_chat.py` **10 项**、`measure_steps_word.py -n 2` **3 / 3 步**（提示词改动无回退）。
  - `verify_excel_ops.py` **55 条**复跑全过：首轮仅 `workbook_context_fast` 冷启动 >400ms 判红（功能判据全绿），
    清场复跑 265ms 全绿；共用 `Contracts` 改动未影响 Excel 侧。
  - 两次改坏自证（都不带 `--no-build`）：`OpCatalog.Fixes` 漏 `toc_stale` → 红 1；
    `WordOpItem.Op` description 漏 `update_fields` → 红 1；恢复 253 绿。
- **反转条件**：若以后要把目录刷新做成自动（插完 / 改完标题即刷），必须同时改 `insert_toc` 行为、
  `toc_stale` 判据与 `word_structure.md`，并保留「结构性 op 一批一条」——别让自动刷新悄悄挪走段落索引。
- **未闭合**：Excel 步数基线复测归因、P1 表格结构其余 7 op / 页眉分节 3 op、P1 批注与修订、
  P1-附撤销重判、P2 Excel 体检宽度与链接管理。

## ADR-039 · P1 序 1：改已有表的 7 个 op 与「规整表」防护

**状态：已批准（用户「继续执行」）· 2026-11-10 · `check.bat` 四道门（280 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 91 项 / chat 10 项 / 3-3 步
+ Excel 真机 55 条 + `officeai tools` 24 / `--host word` 8**

- **背景**：r2 §3 P1 序 1 列了 8 个表格 op，`delete_table_column` 已在 ADR-035 落地，其余 7 个是空白。
  判据原文是「改已有表（非新建）后行数/列数/合并区与 COM 一致；切到已合并单元格的合并要拒绝而不是写坏」。
  按 ADR-038 的规矩，**动手前先跑独立 COM 探测**（`probe/word-com/out/probe_table_com.py`，临时文档、跑完 Quit），
  结果把三处「凭印象会写错」的地方证伪：

  | 探测 | 结论 |
  |---|---|
  | `Rows(2).Add()` | **不是有效调用**（`Row` 没有 `Add`）；要用 `table.Rows.Add(table.Rows(2))` 插在第 2 行之前，`Rows.Add()` 插末尾 |
  | 合并 `Cell(1,1).Merge(Cell(1,2))` | 2×3 表格子数 6→5，且**这一行坐标被重排**：`Cell(1,2)` 读回来的是原来的第 3 格。跨行列矩形合并（`Cell(1,1).Merge(Cell(2,2))`）会把 4 格文字**拼接**成一格，不是覆盖 |
  | 含合并单元格时 `Columns.Add` / `Columns(n).Delete()` | 直接抛 COM「无法访问此集合中单独的列，因为表格有混合的单元格宽度」；`Rows.Add` 却不报错，会悄悄把表改得更乱 |
  | `Table.Style` | 中文 Word 认本地化名（「网格型」）与内置 id（`-155`），**不认英文 `Table Grid`**；`Styles(-155).Type == 3` 是表格样式 |
  | 第 2 张表插在 `Content.End-1` | 文末已有表时会**插进上一张表内部**，把行列数撑成怪表（探测第一版因此所有后续读数失效）→ 真机验收每个场景开新文档 |

- **决策**：不引入依赖，只用 COM 已有对象；**按行列坐标的编辑一律只在「规整表」上做**，
  判据是 `Table.Range.Cells.Count == Rows.Count × Columns.Count`（合并或拆分过的表都不等）。
  这一条挡在**规划阶段**，不是等 COM 抛异常，也不是「试着写写看」。

  | 落点 | 改动 |
  |---|---|
  | `OpCatalog.Word` | 新增 7 op：5 个结构性（增删行列 / 合并拆分）+ 2 个非结构性（单元格格式 / 表格样式）；Word **22** op、模型可见 **20** |
  | `WordOpItem` | 新增 `row` / `to_row` / `to_column` / `cell_format` / `table_style`；`Op` description 同步；`word_structure` 字段组用 `nameof` 补齐 |
  | `WordWriteTools` | `delete_table_column` 与 7 个新 op **共用一份** `CheckTableOp`（表序号 / 坐标 / 矩形 / 拆分数 / 格式键），不再各写一遍 |
  | `WordOps` | `TryGetTable` 读 COM 真值（行列数、格子数、规整判定）→ `PlanTableOp` 八个 op 共用一份规划；`ExecuteTableOp` 按探测到的 API 形状执行；`ResolveTableStyle` 规划与执行共用 |
  | `word_structure.md` / `Prompts.cs` | 新增「编辑已有表」一节与提示词指引；撤销段不再手写结构性清单，改成引用动态生成的那一行 |
  | `verify_word_ops.py` | +23 条真机判据（68 → **91 项**），每个场景新文档 + COM 独立读回 |

- **顺手修的真 bug**：`delete_table_column` 原来在含合并单元格的表上会在**执行阶段**抛 COM 异常
  （规划里的 `ColumnBlank` 把取不到的格子按空处理，还会误判成"空列直接删"）。
  现在规整表判据统一挡在规划阶段，真机判据 `table_merged_guard_*` 钉住「被拒且一个格子没动」。
- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **280** = 253 + 27、render、format）；
    `core-smoke` **56**；`officeai eval` **19/19**（91.8s）；`officeai tools` 24 / `--host word` 8。
  - `verify_word_ops.py` **91 项**：插行 count=2 / 末尾插 → COM 读回 5→6 行且内容下移；插列 count=2 → 6 列且原第 3 列移到第 5 列；
    删空行直接删、删有内容行先 `need_confirm` 且行数不变、带 `confirm` 才删；
    合并 → 格子数 6→5 且两格文字都在；拆分 → 3×3 / 7 格；
    单元格格式 → 底色 `16247773`、字号 14、字色 255、加粗 −1、居中 1 逐项读回，且第 2 行未被改；
    表格样式 → 别名 `table_grid` = 「网格型」、本地名「网格表 1 浅色」、`Table Grid` 被拒且样式不变；
    合并/拆分过的表再按坐标编辑被拒、两条结构性 op 同批被拦、越界与表序号越界被拦且表未动。
  - `verify_word_chat.py` **10 项**、`measure_steps_word.py -n 2` **3 / 3 步**（提示词加了一段指引，步数没回退）；
    `verify_excel_ops.py` **55 条**复跑全过（共用 `Contracts` 改动对 Excel 侧无连带影响）。
  - **格式化后重建 dll 再复跑** `verify_word_ops.py` 仍 91 项全过（`dotnet format` 把新 `case` 块缩进对齐到项目风格）。
  - 两次改坏自证（都不带 `--no-build`）：`merge_table_cells` 漏 `Structural=true` → 红 2；
    `word_structure` 字段组漏 `nameof(CellFormat)` → 红 1；恢复 280 绿。
- **未闭合（不在本轮动）**：
  1. `insert_table` 在**文末已有表**时会插进上一张表内部（探测第一版撞到）——修它要在插表前追加段落，
     会改变段数，得单独一轮真机验；验收脚本已用「每个场景新文档」避开。
  2. P1 序 2 页眉分节 3 op、P1 批注与修订、P1-附撤销重判、P2 Excel 体检宽度与链接管理、
     Excel 步数基线复测归因。
- **反转条件**：若日常文档大量使用合并单元格，需要支持「按格子序号而非行列坐标」编辑已有表，
  那就得同时换掉 `TryGetTable` 的规整判据、`WordCheck` 的表格规则与本 ADR——只改一半会出现坐标错位。

## ADR-040 · P1 序 2：页眉页脚、页面设置、分节 3 个 op

**状态：已批准（用户「继续执行」）· 2026-11-10 · `check.bat` 四道门（309 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 **133 项** / chat 10 项 / 步数 3-4
+ Excel 真机 55 条 + `officeai tools` 24 / `--host word` 8**

- **背景**：r2 §3 P1 序 2 的判据是「页眉 `{PAGE}` 占位、分节后各节页边距不同，COM 读 `Sections` 复核」。
  按 06 章「对象类 COM API 先探测再写实现」，动手前跑了 **四轮独立 COM 探测**
  （`probe/word-com/out/probe_page_com{,2,3,4}.py`，每个场景新文档、跑完 Quit），把十条「凭印象会写错」的地方验准：

  | 探测 | 结论 |
  |---|---|
  | 页眉 story | `Headers(1).Range.Text` 初始是 `\r`；写页眉**不动正文段数与段落索引**；页眉/页脚各自独立 |
  | `{PAGE}` / `{NUMPAGES}` | 先写纯文本，再 `Find` 定位占位，再 `doc.Fields.Add(rng, 33/26)` 换成**真域**：`Code` 含 `PAGE` / `NUMPAGES`、`Fields.Count == 2`、`Result` 是数字。直接 `Fields.Add(h.Range, 33)` 会把整段页眉替换掉 |
  | `InsertBreak(2/3)` | `Sections.Count` 1→2 **且** `Paragraphs.Count` 3→4，分节符自己占一段（文本 `\x0c`）；在 `at` 段前插必须先把 Range `Collapse(1)` 到段首，否则 `InsertBreak` 会**替换整段内容** |
  | `LinkToPrevious` | 新节页眉/页脚默认 **True**。不先断开就写第 2 节页眉，**第 1 节会被一起改掉**（真机读回两节都是新文字）；先 `= False` 再写，两节各自独立 |
  | `CentimetersToPoints` | 本机一律报 `0x80004005`「未指定的错误」，int / float / 经 `doc.Application` 都失败 → 用常量 `1 cm = 72/2.54 磅` |
  | `doc.PageSetup` 多节时 | 读回 `9999999`（wdUndefined），写它会**作用到所有节** → 一律走 `Sections(i).PageSetup` |
  | 改 `Orientation` | Word 会把四个页边距**旋转 90°**（L=3cm→B=3cm、R=2cm→T=2cm）。先设方向/纸型、后设四个边距才对；按模型给的 JSON 键顺序遍历必然读回对不上 |
  | 首页 / 偶数页页眉 | `Headers(2)` / `Headers(3)` 要先开**文档级** `DifferentFirstPageHeaderFooter` / `OddAndEvenPagesHeaderFooter` |
  | PAGE 域结果 | 独立 COM 实例里是 `1`；加载项真机验收里同时开着主文档、新文档未分页时是 `0`（`Fields.Update()` / `Repaginate()` / `Activate()` 都试过，不改变）。判据因此只认「域存在 + 结果是数字」，不认具体页码 |
  | 链接态的覆盖判定 | 第 2 节链接到前一节时读到的是**前一节**文字；工具会先断链再写、碰不到前一节，不该误报 `need_confirm` |

- **决策**：3 个 op 全走 `word_apply_ops`，不新增工具；新增第 **13** 份按需指南 `word_page`（Word 第 5 份）。
  `insert_section_break` 标 `Structural=true`（段落数 +1），另两个可以和别的 op 同批。
  按节定位的 `section` 一律 1-based，节序号越界在规划阶段用 COM 真值拒；
  失败详情 `valid_range.section` 也由 COM 真值生成（`FailureHints.WordRange` 加可选参数）。

  | 落点 | 改动 |
  |---|---|
  | `OpCatalog.Word` | 22 → **25 op**（模型可见 20 → **23**）；`word_page` 指南字段组用 `nameof` 绑 `section` / `target` / `kind` / `link_to_previous` / `text` / `page_setup` / `break_type` / `at` |
  | `WordWriteTools` | `CheckPageOp` 一份判据管三个 op：键集合、枚举取值、页边距 0..30 厘米、分节类型、沿用与文字互斥 |
  | `WordOps` | `PlanHeaderFooter` / `PlanPageSetup` / `PlanSectionBreak` + 同名执行方法；执行时自动断链、自动开首页/偶数页开关、插完域 `Fields.Update()`、按节设 PageSetup、插完分节符读回节数 |
  | 第 13 份指南 | `word_page.md` 写明域占位、按节页边距、分节后索引变化、撤销边界；`{{OPS}}` / `{{FIELDS}}` 从契约渲染 |
  | `Prompts.cs` | 新增「页眉页脚 / 页面设置 / 分节」指引；撤销段明说这几类改动不进 journal；结构性那一行自动带上 `insert_section_break` |
  | `verify_word_ops.py` | +42 条真机判据（91 → **133 项**），每个场景新文档 + COM 独立读回 |

- **真机暴露并修掉的两个真问题**（都不是「测试写错了」）：
  1. 首轮 `page_setup_*` 全红：按 JSON 键顺序遍历，最后设 `orientation` 把四个边距旋转掉了。
     实现改成**固定顺序**（方向/纸型 → 四个边距），读回自检从只查 `left_margin` 扩到四个都查。
  2. 首轮 `page_setup_ok` 报 `internal`：自检本身是对的，它把实现问题挡在了「自称成功」之前。
- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **309** = 280 + 29、render、format）；
    `core-smoke` **56**；`officeai eval` **19/19**；`officeai tools` 24 / `--host word` 8。
  - `verify_word_ops.py` **133 项**：页眉两个域的 `Code` / `Fields.Count` / 数字结果与文本形状；
    页脚独立、首页/偶数页页眉与两个文档级开关；覆盖页眉先 `need_confirm` 且文字不变、带 `confirm` 才改、空串清空；
    页面设置四个边距按厘米换算后逐项读回（85.05 / 56.70 / 70.85 / 70.85 磅）、横向 = 1、A4 = 7；
    分节后节数 1→2 / 段数 3→4、两节左边距 56.70 / 141.75 磅且互不串；
    第 2 节写页眉自动断链且**第 1 节一个字没变**；`link_to_previous=true` 沿用生效、第 1 节用被拒；
    `at=2` 插分节符后原第 2 段整体后移、`\x0c` 占一段；
    节序号越界 / 未知键 / 非法方向 / 非法分节类型 / `at` 越界 / 两条结构性 op 同批全被拦且文档未动。
  - `verify_word_chat.py` **10 项**、`verify_excel_ops.py` **55 条**、`measure_steps_word.py -n 2` **3 / 4 步**
    （多的一轮是模型先取了 `load_guide`，与 ADR-036 记的模型波动同类；不写死成新基线）。
  - 两次改坏自证：`insert_section_break` 漏 `Structural=true` → 红 2；`word_page` 字段组漏 `nameof(PageSetup)` → 红 1；恢复 309 绿。
- **未闭合（不在本轮动）**：
  1. `insert_table` 在文末已有表时会插进上一张表内部（ADR-039 遗留）。
  2. P1 批注与修订、P1-附撤销重判、P2 Excel 体检宽度与链接管理、Excel 步数基线复测归因。
  3. PAGE 域结果在「多文档、未分页」环境下的 0/1 差异：工具只保证域存在，若要保证显示页码，
     得先解决新文档何时完成分页（属于宿主行为，不是 op 契约）。
- **反转条件**：若出现「按节的首页/偶数页不同页眉」需求，现在两个开关是**文档级**的，
  要改成节级就得同时换 `SetHeaderFooter` 的开关设置、`CheckPageOp` 的字段说明与本 ADR 的判据。

## ADR-041 · P1 序 4/5：批注闭环、修订，以及把撤销链路修活

**状态：已批准（用户「继续执行」）· 2026-11-10 · `check.bat` 四道门（345 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 **162 项** / chat 10 项
+ Excel 真机 55 条 + `officeai tools` 24 / `--host word` 8**

- **背景**：r2 §7 序 4/5 的判据是「批注回复链、resolve 后 `list_comments` 状态翻转」
  「接受后修订计数归零、正文与预期一致」。先摸现状：`add_comment` / `delete_comment` /
  `list_comments` 已有，修订完全没接；而且 `add_comment` 的撤销记录**从来没写过**
  （`PlanAddComment` 不设 `plan.Record`），`Journal.PlanWordUndo` 里按 `comment_id` 精确删批注
  那段是 Office.js 时代留下的死代码。按 06 章「对象类 COM API 先探测再写实现」跑了
  **四轮独立 COM 探测**（`probe/word-com/out/probe_review_com{,2,3,4}.py`，
  每场景新文档、跑完 Quit），把会写坏文档的形状验准：

  | 探测 | 结论 |
  |---|---|
  | `Comment.Id` | **不存在**；只有 `Index`（1-based），增删批注后会重排。旧契约的 `comment_id` 是无源之水 |
  | `Resolved` | 不存在；可读写的是 `Done`，且是**线程级**——改主批注或任一回复，整条线程一起翻 |
  | `Replies.Add` | 第一个参数能给 `comment.Scope`；回复**进入顶层 `Comments` 集合**（Count +1），二次回复被 Word 拍平；`Ancestor.Index` 指回主批注 |
  | 删除带回复的主批注 | `Delete()` 抛异常，必须 `DeleteRecursively()` |
  | `TrackRevisions` | **文档级持久开关**，`AcceptAll` / `RejectAll` 后仍为原值；工具只在执行期间临时打开，`finally` 一定恢复 |
  | 修订条数 | 一次整段替换产生 **2 条**（插入 + 删除），连续改动可能被合并；不能拿「改了几段」猜条数 |
  | 逐条 / 按段处理 | `Revision.Reject()` 会删掉整段；`Range.Revisions.AcceptAll()` 留下半截（count 不变、只接受一半）。干净做法只有全文 `doc.Revisions.AcceptAll/RejectAll()` |
  | `Comments.Add` 返回值 | 返回对象带 `.Index`，这是撤销记录唯一能拿到的真值，必须**执行后回填** |

- **决策**：4 个新 op（`reply_comment` / `resolve_comment` / `accept_changes` / `reject_changes`）
  + 1 个批次参数 `track_changes`，全部走 `word_apply_ops`，不新增工具、不新增指南
  （`word_review` 重写正文，顺手修掉「10 条规则」漏 `toc_stale` 的 ADR-038 遗留漂移）。

  | 落点 | 改动 |
  |---|---|
  | `OpCatalog.Word` | 25 → **29 op**（模型可见 23 → **27**）；`reply_comment` / `accept_changes` / `reject_changes` 标 `Structural=true`；`word_review` 字段组用 `nameof` 绑 `CommentIndex` / `Done` |
  | `WordWriteTools` | 删掉不存在的 `CommentId`，新增 `CommentIndex` / `Done` / `TrackChanges`；`CheckFields` 管 4 个新 op；`Preflight` 拦 `track_changes=true` 与 accept/reject 同批；`ToWire` 下发 `track_changes` |
  | `WordOps` | 新增 4 组规划/执行方法；`ResolveChanges` 只走全文且读回 `Revisions.Count == 0`；`ReplyComment` 用 `Replies.Add(Scope, text)` + Count 差自检；`AddComment` 执行后回填 `comment_indexes`；`DeleteComment` 用 `DeleteRecursively()`；执行段 `try/finally` 恢复修订开关，track 批次不写 journal |
  | `Journal` | 结构性判定改按 `OpCatalog.StructuralOps(word)` 的 op 名（旧 `before.inserted` 等标志从未被写入，是死代码）；批注撤销按 `comment_indexes` **倒序**生成 `delete_comment`；新增 `NormalizeTaskId`，让 `detail.journal` 带 `:N` 能原样回传 |
  | `WordTools` | `list_comments` 增 `done` / `is_reply` / `reply_to`；`word_probe` 增 `comment_count` / `revision_count` / `track_revisions` |
  | `FailureHints` | `WordRange(..., comments)` 让 `valid_range.comment_index` 带 COM 读回的真实条数 |
  | 指南 / 提示词 | `word_review.md` 重写为批注 / 修订 / 体检 / 撤销，规则数对齐 `CheckRules.Word` 的 11 条；提示词补 `track_changes` / `Done` 线程级 / `confirm` 边界；结构性说明补「批注序号」 |
  | `verify_word_ops.py` | +29 条真机判据（133 → **162 项**），每个场景新文档 + COM 独立读回 |

- **静态自证与真机各暴露一个真问题**（都不是「测试写错了」）：
  1. `reply_comment` 在真源里漏标 `Structural: true`，但指南 / 提示词 / 字段描述都写它
     「结构性、必须本批最后一条」——模型把 `resolve_comment` 排在它后面就会按旧 index 翻错线程。
     改回旧写法 → `ReviewFlowTests` 红 2；补回后绿。
  2. `WordApplyOpsArgs.ToWire()` 漏下发 `track_changes`：走 CLI / 序列化链路时批次参数静默丢失，
     工具会按「直接生效」写，与提示词承诺的修订形式相反。改回旧写法 → 红 1；补回后绿。
  3. **真机首轮红 2**：`undo` 传 `detail.journal`（`word-20261110-180013:1`）返回
     `invalid_args`。`WriteJournal` 返回的是 `taskId + ":" + 记录条数`，而 journal 行里的
     `task_id` 只有前半段；工具描述却明确让模型把这个值原样传回来。两个宿主都受影响。
     修在 Core 单一入口 `Journal.NormalizeTaskId`（`Exists` / `Read` 共用），
     只在「冒号后全是数字」时剥离，不误伤本来就带冒号的任务号；补 7 条单测。
     修完真机 `review_undo_comment_*` 两条转绿，带回复的主批注被 `DeleteRecursively` 一次清干净。
- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **345** =
    309 基线 + 2 条批注撤销用例 + 27 条 `ReviewFlowTests` + 7 条 `JournalTests`、
    render、format）；`core-smoke` **56**；`officeai eval` **19/19**；
    `officeai tools` 24 / `--host word` 8。
  - `verify_word_ops.py` **162 项**：批注正文 / `undo_records` / `list_comments` 的
    `index` `done` `is_reply` `reply_to`；回复进顶层集合、`Ancestor` 指回主批注、结构性护栏；
    `Done` 线程级翻转与 `done:false` / 省略默认 true；序号越界时 `valid_range.comment_index`
    是 COM 真值；撤销 `add_comment` 后 `Comments.Count == 0`；
    `track_changes` 批次的 `revisions` / `undo_records=0` / `track_changes_restore_to`
    与 `doc.TrackRevisions` 读回一致（用户原本开着修订也不被关掉）；
    `accept_changes` 先 `need_confirm` 且修订数不变、带 confirm 后归零且正文读回；
    `reject_changes` 后修订归零且插入文字消失；`track_changes` 与 accept 同批被 Preflight 挡回。
  - `verify_word_chat.py` **10 项**、`verify_excel_ops.py` **55 条**回归通过；
    跑完无残留 WINWORD / EXCEL 进程。
- **未闭合（不在本轮动）**：
  1. `insert_table` 在文末已有表时会插进上一张表内部（ADR-039 遗留）。
  2. P1-附撤销重判、P2 Excel 体检宽度与链接管理、Excel 步数基线复测归因。
  3. PAGE 域结果在「多文档、未分页」环境下的 0/1 差异（ADR-040 遗留）。
  4. 修订是**全文级** accept/reject：若要按范围或按作者处理，得先解决
     `Range.Revisions.AcceptAll()` 留半截的问题，不能靠现有实现加个 `scope` 字段。
- **反转条件**：若以后 Word 版本提供稳定的批注标识（或改用现代注释对象模型），
  `comment_index` 的重排约束可以放松；在那之前「回复是结构性 op」「撤销必须倒序」
  两条不能省，否则会静默删错批注。

## ADR-042 · P1-附：用 Word 原生撤销单元补齐「结构性改动撤不了」

**状态：已批准（用户「继续执行」，r2 §7 队列授权）· 2026-11-10 · `check.bat` 四道门（352 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 **177 项** / chat 10 项
+ Excel 真机 55 条 + `officeai tools` 24 / `--host word` 8**

- **背景**：首轮 §5 写「修订不做：已有任务级撤销 + journal 预览，比修订更轻」，
  那是在 Office.js 语境下判断的。Word 上 COM 之后，写批仍只把改动前值记进 journal，
  `undo` 工具从 journal 反推；段落 / 表格结构、页眉页脚、页面设置、分节因为段落索引会错位，
  **如实整批不撤**，提示词和 4 份指南都写「请用 Word 自己的 Ctrl+Z 退回去」。
  COM 有 `Application.UndoRecord`，可把一次任务的所有改动包成**一个自定义撤销单元**，
  用户按一次 Ctrl+Z 就整批退回——r2 §3 P1-附 要的就是这个。
  这不是加 op，是改判「撤销」这件事的边界，且**纯增强**：journal / `undo` 工具 / op 契约全不动。

- **两轮独立 COM 探测**（`probe/word-com/out/probe_undo_com{,2}.py`，
  `DispatchEx` + `Visible=False`、每场景新文档、跑完 Quit；第一轮第 7 场另验 `Visible=True`）：

  | 探测 | 结论 |
  |---|---|
  | `app.UndoRecord` | 隐藏实例可取到；`StartCustomRecord` / `EndCustomRecord` 走 IDispatch 可用，中文名 / 空名合法 |
  | `CustomRecordLevel` / `IsRecordingCustomRecord` | 0→1→0 / False→True→False；**嵌套 Start 会到 2，必须同样次数 End** |
  | 不打包基线 | 改正文 + 加粗 + 插段要 **3 次** `doc.Undo()` 才回到任务前 |
  | 打包后 | **1 次** `doc.Undo()` 正文 / 格式 / 插段全退；再 Undo 一次才退到建文档的单元，边界干净 |
  | `app.Undo()` / `app.Undo(1)` | **都抛异常**，只有 `doc.Undo()` 有效（真机判据因此用 `doc.Undo()`） |
  | 结构性插表 | 打包内插表也能一次退，`Tables.Count` 1→0 |
  | `TrackRevisions` | 文档级开关切换**不进**撤销单元，一次 Undo 后仍是原值；track 批次的修订能整体退干净 |
  | 空批 / End 之后 | Start→无改动→End 不占撤销步；End 之后的新改动独立成步，不被吞进上一个单元 |
  | `doc.Undo()` 无历史 | 返回 False，不抛异常 |

- **改动（按文件）**：
  - 新增 `Contracts/Tools/WordUndoUnit.cs` **唯一真源**：`RecordName`（"OfficeAI 写批"）、
    `DetailKey`（`undo_unit`）、`GuideSlot`（`{{UNDO}}`）、`Message`，以及
    `PromptLine()` / `GuideLine()` / `SkippedHint()` 三份话术。
  - `Prompts.cs` 加 `{{WORD_UNDO}}` 占位符 → `WordUndoUnit.PromptLine()`；
    Word「撤销」段删掉「请用 Word 自己的 Ctrl+Z 退回去」那句绝对化旧口径。
  - `GuideCatalog.Render` 在 **Word 宿主**下把 4 份指南的 `{{UNDO}}` 换成 `GuideLine()`；
    `word_writing` / `word_structure` / `word_review` / `word_page` 的旧句全删
    （`word_formatting` 讲格式改动，journal 本来能撤，不带这段）。
  - `Journal.PlanWordUndo` 的 `skipped` 尾巴改用 `WordUndoUnit.SkippedHint()`；
    类注释里「我们从不碰它的撤销栈」已是假话，一并改。
  - `WordOps.Apply` 阶段二：真实执行前 `StartCustomRecord`（**在 `doc.TrackRevisions = true` 之前**），
    `finally` 里严格 `EndCustomRecord`；`detail.undo_unit` 只在真起过记录且 `applied > 0` 时写。
    防残留：`IsRecordingCustomRecord` 为 True 时本批不打包，宁可少一层也不叠加吞掉用户后续编辑。
  - 新增 `UndoUnitTests.cs` 7 条；`verify_word_ops.py` +15 条（162 → 177）。

- **为什么 Excel 不做**：本轮范围按 r2 §3 P1-附 只判 Word；Excel 侧维持 journal 反推，
  未对 Excel 的撤销栈做任何改动。**不臆断 Excel 有没有对等 API**——真要评估得另起一轮探测。

- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **352** = 345 + 7、render、format）；
    `core-smoke` **56**；`officeai eval` **19/19**（121.7s）；`officeai tools` 24 / `--host word` 8。
  - `verify_word_ops.py` **177 项**：`detail.undo_unit == "OfficeAI 写批"`；
    一次 `doc.Undo()` 后正文 / 加粗 / 插段 COM 读回 == 任务前（不打包要 3 次）；
    工具返回后 `IsRecordingCustomRecord == False`（Level 归零）；
    End 之后用户手工改动一次 Undo 只退它、第二次才退任务批；
    插表一次退到 `Tables.Count == 0`；track 批次一次退后 `Revisions.Count == 0`
    且 `TrackRevisions` 仍是 False；dry_run / need_fix / need_confirm 三种批都没有 `undo_unit`
    且文档未动。
  - `verify_word_chat.py` **10 项**（3 步 / 4.5s）、`measure_steps_word.py -n 2` **3 / 4 步**
    （与 ADR-040 的 3 / 4 同属模型波动，不改写基线）、`verify_excel_ops.py` **55 条**回归通过；
    跑完无残留 WINWORD / EXCEL 进程。
  - **三次自证**：摘掉提示词 `{{WORD_UNDO}}` 替换 → 红 3；摘掉指南 `{{UNDO}}` 渲染 → 红 1；
    把 `StartCustomRecord` 的条件反转（模拟「忘了起撤销单元」）并重编译 → 真机红 4
    （`detail_present` / `one_undo_full_rollback` / `table_one_undo_full_rollback` / `track_detail`），
    改回后 177 项全绿。都不带 `--no-build`。

- **未闭合**：P2 Excel 体检宽度与链接管理；Excel 步数基线复测归因；
  `insert_table` 在文末已有表时插进上一张表内部（ADR-039 遗留）；
  PAGE 域在「多文档 / 未分页」下结果显示 0（ADR-040 遗留）；
  修订仍只有全文级 accept/reject（ADR-041 遗留）。
- **反转条件**：若某天要让用户 Ctrl+Z **逐动作**退（而不是一次退整批），
  摘掉 `Apply` 里的 Start/End 即可，但必须同时改 `WordUndoUnit` 的话术、
  Word 提示词、4 份指南、`Journal.SkippedHint` 与真机 15 条判据——
  `UndoUnitTests` 会先红。若 Word 版本不再支持 `UndoRecord`，`start_undo_record` 会记日志、
  本批降级为「无原生单元」，`detail.undo_unit` 不写，但**不许**因此把结构性改动说成「已撤销」。

## ADR-043 · P2：Excel 体检宽度、外部链接与 find_cells 精筛

**状态：已批准（用户「继续执行」，r2 §7 队列授权）· 2026-11-10 · `check.bat` 四道门（363 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 **177 项** / chat 10 项 / 步数 3·3
+ Excel 真机 **77 条** + `officeai tools` **27** / `--host word` 8**

- **背景**：r2 §3 把 Excel 侧列为「收益最小、最后做」的三项：
  ① `check_workbook` 增 `missing_sheet_ref` / `broken_defined_name` / `chart_range_off_data`；
  ② 外部链接 `read_links` / `update_links` / `break_links`；
  ③ `find_cells` 支持按单元格类型精筛与「只探规模」。
  三项都是**纯增强**：既有 6 条规则、53 个 op、journal / undo / op 契约一行没动。
  没有请用户拍板：队列明列、判据可机械验、无方向分歧、无新增依赖。

- **两轮独立 COM 探测**（`probe/excel-com/out/probe_links_com{,2}.py`，
  `DispatchEx` + `Visible=False` + 临时文件 + `finally` 全关 Quit）：

  | 探测 | 结论 |
  |---|---|
  | `Workbook.LinkSources(1)` | 无链接回 `None`；有链接回 SAFEARRAY（C# 里是 `Array`），元素是源文件**完整路径** |
  | `UpdateLink(name, Type)` | **Type 只能是 1**（`xlLinkTypeExcelLinks`），2/3 抛异常。源簿若在**同一个 Excel 实例里开着**，Excel 直接报「类 Workbook 的 UpdateLink 方法无效」；关掉源簿后改源值 42→777 一次刷新成功 |
  | `BreakLink(name, 1)` | 引用公式变缓存固定值（`HasFormula` → False）、`LinkSources` → None、保存后 `xl/externalLinks/` 部件消失。**不可逆**，所以工具层必须先要 `confirm=true` |
  | `externalLinks` 部件 | 只在源簿**未打开**时写入；第一轮源簿同实例打开导致「部件没出现」，不是 API 失效 |
  | 缺表引用 | 写 `='将被删'!A1` 再删表，公式变 `=#REF!A1`，`Value2` 是错误码 → 必须读 `Range.Formula` 才能与「普通公式算错」区分 |
  | 断定义名称 | 删表后 `RefersTo` 变 `=#REF!$A$1`；而**直接写** `='不存在的表'!$B$2` Excel 会**接受**且原样保留 → 两种脏都得查。`=#REF!` 这种非法公式反而被 Excel 拒绝 |
  | 图表源 | `SeriesCollection(1).Formula` 形如 `=SERIES(,,数据!$A$1:$A$5,1)`；`ChartObjects()` 是嵌入图表、`wb.Charts` 是图表工作表，两个集合 |
  | `SpecialCells(-4123)` | 无公式时抛「未找到单元格」，必须兜住；混合区域 `HasFormula` 回 `None`（与 `Font.Bold` 同坑） |

- **实现**（清单只从真源出，ADR-034/035 的规矩继续）：
  - `CheckRules.Excel` 6 → **9 条**；新增 `CheckRules.Describe(host)`，Excel 提示词、
    `check_workbook` 的 description、`detail.rules` 三处同源。前两条是**工作簿级**，
    单独放 `ExcelCheckExtra.cs`，不塞进 `CheckOneSheet` 的逐表循环（否则一个名称重复报 N 遍）。
    `missing_sheet_ref` 在 `CheckOneSheet` 里靠 `Range.Formula` 矩阵判，且该格不再重复报 `formula_error`。
    三条都**不发 suggest**：缺表引用/断名称要人给内容，图表源要重设图表，编一条假建议更糟。
  - 外链三工具是**独立工具而不是 op**（工作簿级、无 A1 地址）：`Contracts/Tools/LinkTools.cs`
    + `ToolRegistry.CreateDefault()` 注册 + `ExcelTools.Execute` 分发 + `ExcelLinkTools.cs` 实现。
    `break_links` 不带 `confirm` 一律回 `need_confirm` 且一个公式不动；成功后自己再读一次
    `LinkSources` 对账，不自称成功。评测夹具按同一语义补桩（不带 confirm 仍回 `need_confirm`）。
  - `find_cells`：`Query` 从 `required` 改可选，新增 `where`（值域只在 `FindCellsWhere.All` 定义）
    与 `stats`。五类分类**互斥**（error > formula > empty > number > text），
    所以 `stats` 的 `counts` 之和 == `scanned_cells`；`stats=true` 时 `items` 必为空、
    回包里不带任何单元格内容。`MaxScanCells` 提为类级常量，正则扫描与类型扫描共用。

- **验收（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **363** = 352 + 11）；
    `core-smoke` **56**（工具数 30→33 / Excel 24→27 同步）；`officeai eval` **19/19**（70.1s）；
    `verify_word_ops.py` **177 项**、`verify_word_chat.py` **10 项**、`measure_steps_word.py` **3 / 3 步**。
  - `verify_excel_ops.py` **55 → 77 条**（+22）：干净簿（正常名称 + 源范围正确的图表 + 数据）
    三条新规则零误报；三种脏各报出；`read_links` 的 path 与 COM `LinkSources` 一致；
    `update_links` 后 COM 读回 42→777；`break_links` 不带 confirm 被挡且公式未变、带 confirm 后
    `HasFormula=False` / `LinkSources=None` / zip 里 `externalLinks` 部件消失；
    五种 `where` 只回目标格（故意放在**非活动表**上验 `Range.Formula` 批量读）；
    `stats` 的五类计数 1/1/1/2/1 与 `scanned_cells=6` 对上且回包无内容。
  - **静态自证**：摘掉提示词 `{{EXCEL_RULES}}` 替换 → 红 1；摘掉 `find_cells` 的
    description 真源追加 → 红 1；改回 363 全绿。
  - **真机自证**：关掉 `AddWorkbookIssues` 调用、停用 `missingRef` 判定、让分类恒为同一类，
    重编译后真机红 **9 条**（三条规则 + 五种 where + stats 计数），改回 77 全绿。
    首轮自证因 `-warnaserror` 把不可达代码判成错误而**编译失败**，xll 仍是旧的、真机假绿——
    按 6.1「编译成败按退出码判」才没被骗，换成不产生不可达代码的变异重做。
  - 首轮真机 `workbook_context_fast` 报 444ms（阈值 400ms）是**冷启动抖动**，
    复跑 305ms、`ALL EXCEL CHECKS PASSED`；未改判据、未改用例。

- **未闭合**：Excel 步数基线复测归因；`insert_table` 在文末已有表时插进上一张表内部
  （ADR-039 遗留）；PAGE 域在「多文档 / 未分页」下结果显示 0（ADR-040 遗留）；
  修订仍只有全文级 accept/reject（ADR-041 遗留）。
- **反转条件**：若 `UpdateLink` 在用户环境下能安全刷新「同实例已打开的源簿」，
  可去掉 `update_links` 的失败提示，但 `BreakLink` 的 `confirm` 闸门不许拆——
  它把公式换成死值且不可逆。若哪天要给三条新规则发 `suggest`，
  必须先在 `OpCatalog.Fixes` 登记真能修掉的 op，`CheckSuggest.Build` 会挡住没登记的假建议；
  `ExcelP2Tests.三条新规则都不给假suggest` 会先红。

## ADR-044 · 修 `insert_table` 在文末已有表时把新表并进上一张表（ADR-039 遗留）

**状态：已批准（用户「继续执行」，队列已走完后的遗留项）· 2026-11-10 · `check.bat` 四道门（380 C#）
+ `core-smoke` 56 + `officeai eval` 19/19 + Word 真机 **192 项** / chat 10 项 / 步数 4·3
+ Excel 真机 **77 条** + `officeai tools` **27** / `--host word` 8**

- **背景**：r2 §7 队列在 ADR-043 走完，剩四项待单独处理。这一轮挑的是唯一一个**正确性 bug**：
  旧 `InsertTable` 无条件用 `doc.Range(Content.End-1, Content.End-1)` 插表，文档末尾已经有表格时
  Word 会把新表并进上一张表内部。首轮探测实测：2×2 的表再插 3×3 → 表数仍为 1、形状变成
  `5×3 / 13 cells` 的混合怪表；真机自证里带 `values` 的第二次插表更直接 `internal：
  集合所要求的成员不存在`（怪表只有 13 格，写不下 3×3 的 9 个值）。ADR-039 当时把验收改成
  「每个场景开新文档」绕开，06 章把它记成红线，一直挂着未闭合。

- **三轮独立 COM 探测**（`probe/word-com/out/probe_insert_table_com{,2,3}.py`，
  `DispatchEx` + `Visible=False` + 每场景新文档 + `finally Quit`）：

  | 探测 | 结论 |
  |---|---|
  | `Content.InsertParagraphAfter()` 追加段落后用新 `End-1` 插表 | 两张表独立（2×2 / 3×3），原表一个格子没动；表间多一个表外空段落 `\r`，这是 Word 要求的表间分隔符，不是多余空段 |
  | `Range(End, End)` / `Content.Collapse(0)` / `Range(End-2, End-2)` | 前者抛「数值超出范围」，中间两个分别把表并进上一张表、抛「对象涉及表格行尾」 |
  | **锚点 `Information(12)` / 末段 `Information(12)` 当判据** | 文末已有表时**都返回 0**——末尾那个 `\r` 在表外，锚点也落在它上面。拿它们当条件会漏判，连续插 3 张表全被合并成一张 |
  | **`Content.End - Tables(last).Range.End` 当判据** | 紧贴表尾 = **1**（要追加）；表后已有一个空段落 = 2（旧写法安全）；表后有正文 = **9**（旧写法安全）；纯文本 / 空文档无表 = 不追加。连续插 3 张表每次都是 1，三张各自独立 2×2、逐格文字不串 |
  | 打包进 `Application.UndoRecord` | 追加段落 + 插表都在单元内，一次 `doc.Undo()` 表数 2→0、正文与段数全回任务前，与 ADR-042 不冲突 |

- **实现**：判据、锚点、指南话术收敛到 `Contracts/Tools/WordTableAnchor.cs` 一处
  （`NeedsTrailingParagraph` / `AnchorOf` / `TailGapThreshold` / `GuideLine`），
  `WordOps.InsertTable` 只按 COM 真值调用；`GuideCatalog` 新增 `{{TABLE_ANCHOR}}` 渲染，
  `word_structure.md` 只留占位符。**条件式修法**：表格后本来有正文时 gap 很大、一行不改，
  现有场景行为与段数完全不变。**没动** op 契约 / 工具清单 / journal / undo / 结构性标记，
  没新增工具与依赖，也没请用户拍板（判据可机械验、无方向分歧、纯修 bug）。

- **验收（全部实跑）**：`check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **380** = 363 + 17）；
  `core-smoke` **56**；`officeai eval` **19/19**（80.1s）；`officeai tools` **27** / `--host word` 8；
  `verify_word_ops.py` **177 → 192 项**（+15）：两张独立表 / 表 1 四格不变 / 表 2 3×3 逐格值 /
  表间分隔段落 / 一次 Undo 退回 / 连续 3 张表各 2×2 且值不串 / 表格后有正文时
  `gaps=[(9,0),(1,1)]`（第一处不多补空段、第二处补分隔段落）。
  `verify_word_chat.py` **10 项**（3 步）、`verify_excel_ops.py` **77 条**、
  `measure_steps_word.py -n 2` **4 / 3 步**（模型波动，未改写基线）；Office 残留进程 0。

- **自证（四次）**：静态摘掉指南 `{{TABLE_ANCHOR}}` 渲染 → 红 1；把 `TailGapThreshold` 2→1 → 红 4；
  改回 380 全绿。真机把宿主条件改成恒 false 模拟「回到旧写法」→ **红 12 条**，
  恢复重编译后 192 全绿。编译一律按退出码判，变异不产生不可达代码（ADR-043 的假绿教训）。

- **未闭合**：Excel 步数基线复测归因；PAGE 域在「多文档 / 未分页」下结果显示 0
  （ADR-040 遗留，属宿主分页行为）；修订仍只有全文级 accept/reject（ADR-041 遗留）。
- **反转条件**：若 Word 某个版本改为允许两张表直接相邻（不再自动合并），
  `TailGapThreshold` 与 `NeedsTrailingParagraph` 可一并退役，但必须同时改
  `WordTableAnchor`、`word_structure` 话术、`TableAnchorTests` 与真机 15 条判据——
  静态自证会先红。**不许**把判据改成 `Information(12)`：三轮探测已证明它在这种情况下恒为 0。

## ADR-045 · Excel 步数基线复测归因：4 步是主路径，6 步是查修补充轮

**状态：已完成（用户「继续执行」，r2 队列走完后的遗留项）· 2026-11-10 · 纯测量 + 测量脚本口径修正，
产品代码零改动 · `check.bat` 四道门（380 C#）+ `core-smoke` 56 + `officeai eval` 19/19（84.7s）
+ `officeai tools` 27 / 8 + Excel 真机 77 条**

- **背景**：01 章的「Excel 3~4 步 / 6.7~9.0s」写于 **ADR-035 之前**。之后 ADR-036 实测
  **4 / 6 / 6 步**、ADR-037 实测 **4 / 4 / 4 步**，两次都记成「模型行为波动，新基线待单独复测归因」。
  再往后 ADR-038~044 大改 Excel 侧（check 规则 6→9、外链三工具、`find_cells` where/stats、
  规则清单与 where 值域进提示词与工具 description），一直没确认这些改动有没有让步数回退。
  这一轮不猜，直接复测并把「多出来的两步」追到具体 op。

- **复测（当前代码，同一夹具同一意图）**：
  `measure_steps.py -n 3` = **6 / 4 / 6 步**（10.9 / 6.3 / 8.8s；
  `model_ms` 9016 / 6054 / 8539，`tool_ms` 1182 / 70 / 59，cache 命中 84k~96k）；
  补一轮 `-n 1` = **6 步**（11.9s）。
  主路径固定 `get_workbook_context → load_guide → apply_ops → check_workbook` = **4 步**；
  补充轮在其后再加 `apply_ops → check_workbook` = **6 步**。

- **归因（四条硬证据）**：
  1. 日志 `apply_ops_plan` 真值：**4 步轮**第 3 步的 ops 里有 **2 条 `set_col_width`**；
     **6 步轮**第 3 步只有 **1 条**，第 4 步 check 之后第 5 步单独补一条 `set_col_width`。
     即「第一轮列宽没一次设够 → check 报 `col_too_narrow_probable`（warning 带 suggest）
     → 模型按 suggest 补一轮写批 → 再 check」。这个 suggest 是 **ADR-035** 引入的，
     早于 ADR-038~044，所以 6 步不是后续改动造成的回退。
  2. `ExcelTools.cs` 的 `col_too_narrow_probable` 分支是唯一生成 `set_col_width` suggest 的地方
     （`CheckSuggest.Excel(…)`）。查修闭环判据（造脏 → suggest 原样提交 → COM 读回列宽 →
     再 check 该 rule 消失）已在 `verify_excel_ops.py` 77 条里全绿，**本轮不重复造第二份**——
     06 章「一处判据两个调用方，迟早漂」。
  3. 只读探针在**真实 7 表夹具**上跑 `check_workbook(all=true)`：`ok=true`、issues 空、
     `fixable=0`，ADR-043 新增三条工作簿级规则 `missing_sheet_ref` / `broken_defined_name` /
     `chart_range_off_data` **零命中** → 补充轮不是新规则误报诱发的。
  4. 拆账：`model_ms` 占 96%~99%，`tool_ms` 59~1182ms。多 2 步 ≈ 多一次模型往返
     （+2.5~4.5s），**不是工具变慢**，06 章「想快只能减步数」仍成立。

- **结论（新基线判读规则，替换 01 章旧数字）**：
  | 项 | 值 |
  |---|---|
  | 主路径 | **4 步**（工具轨迹固定，`direct`） |
  | 含查修补充轮 | **4~6 步**（`suggest_fix`，比主路径多 2 步） |
  | 判「回退」的条件 | 主路径 > 4 步，**或**主路径工具轨迹变了，**或** `officeai eval` 掉出 19/19 |
  | 复测粒度 | 必须 `-n 3` 以上：单轮可能全是补充轮（脚本会提示「别用这一批判回退」） |

  同一份提示词下 4 / 6 会交替出现，是**模型第一轮列宽设得够不够**决定的双稳态，
  不是「改坏了」。ADR-036 的 4/6/6 与 ADR-037 的 4/4/4 现在都能解释了。

- **改动（只碰测量脚本，不碰产品代码）**：
  - 新增 `tools/devtools/step_trace.py`：按**工具调用顺序**分 `direct` / `suggest_fix` /
    `unknown`（没看到 `check_workbook` 不许静默当主路径），只认事实，不内嵌规则名 /
    op 名单 / 基线数字；`measure_steps.py` 与归因探针共用一份判据。
    探针的规则清单读 `check_workbook` 回包里的 `detail.rules`（`CheckRules.ForJson` 真源），
    不在 Python 侧手写第二份。
  - `measure_steps.py`：`tools_since` 增读 `apply_ops_plan`（只取 `dry_run=false`），
    每轮打印轨迹分类与「额外 op」，汇总把主路径与补充轮**分开列**；docstring 改判读说明。
  - `probe/excel-com/out/probe_step_attribution.py`：只读归因探针（真实夹具规则核对 +
    最近 3 轮日志分类 + 分类敏感性自证），不改任何 xll / Core 代码。

- **自证**：
  - 探针把补充轮的 `apply_ops_plan` 摘掉 → `kind` 从 `suggest_fix` 变 `direct`、
    `extra_ops` 为空，证明分类真的依赖真实下发 op，不是恒真判据。
  - 构造一条没有 `check_workbook` 的轨迹 → `kind = unknown`；轨迹断了不会把真回退
    静默算成主路径。
  - 分类与 `steps` 的对应断言写成 `steps == min(本批) ⟺ direct`，**不写死 4 / 6**；
    换了两批日志（`6/4/6` 与 `4/6/6`）都绿。
  - 探针跳过 `/chat` 超时的失败轮（`steps=None`），不把假失败混进基线。
  - 干净夹具判据是「零 issue + `fixable=0` + 回包带 9 条 `detail.rules`」，
    不再逐条点名新规则。

- **运维坑（本轮真撞三次，补进 08 章）**：`xl.Quit()` 留下的 `/automation -Embedding`
  隐藏 Excel 占着 18766；`ensure_excel()` 的 `ping_ok()` 为真就**复用它**，读请求能过、
  写请求与 `/chat` 卡「Excel 主线程 60 秒没有响应」→ `steps=None` 假失败。
  三种表现都撞过：复用僵尸实例跑 `apply_ops` 超时、隐藏实例「无工作簿」状态下第二次
  check 超时、复用僵尸实例跑 `/chat` 超时。处置按 08 章：确认是 `-Embedding` 且无用户窗口后
  `Stop-Process -Force`，**跑真机前后各查一次进程**。

- **范围边界**：只复测并改写 **Excel** 基线；未动 Word 侧，Word 步数仍是 `measure_steps_word.py`
  的 3~4 步（`load_guide` 与否的模型波动）。未跑 Word 真机回归（本轮没有 Word 侧改动）。

- **反转条件**：若哪天撤掉 `col_too_narrow_probable` 的 suggest、或 check 规则集变更让补充轮
  内容变了，「补充轮不算回退」要重验；`step_trace.py` 只按工具顺序分类、不认具体 op，
  分类本身不用改，但 01 章判读说明与本 ADR 必须同步。

- **未闭合（三项减到两项）**：PAGE 域在「多文档 / 未分页」下结果显示 0
  （ADR-040 遗留，属宿主分页行为）；修订仍只有全文级 accept/reject（ADR-041 遗留）。

## ADR-046 · `read_document` 按类别读：一次只取一类，默认回包一个字节不涨

- **日期**：2026-11-10（r2 §3 P1 第 7 项，S69）
- **背景**：默认 `read_document` 一次回「段落块列表 + 统计 + 表格 + 页眉页脚 + 选区」。
  用户只问「这文档有几个域 / 有哪些修订 / 第二节页脚写了什么」时，模型也得把整篇块列表
  读进上下文。队列走完后两项遗留都要方向拍板，这一项是报告明列、
  判据机械可验、**纯增强**（不新增工具、不动写层 / journal / undo / op 契约 / 提示词既有口径），
  按既定规则不拍板直接做。
- **备选**：① 新增 6 个读工具；② 加 bool 开关数组；③ 加单个 `section` 值域参数。
- **结论**：③。`section` 一次只取一类；`max_chars` 按条目 JSON 长度裁剪，超预算给
  `truncated` / `next_offset`，`offset` 可翻页；**不传 section 时原路径一行不改**，
  连 `ToWire()` 都不许多带字段。不选 ①：工具数 8 → 14，模型清单变长、注册/提示词/评测夹具
  三处都要补；不选 ②：多类混在一包里，等于把「体积不涨」的判据丢了。
- **判据（r2 §3 原文）**：一次只取一类，`max_chars` 预算不破；不取时返回体积不涨。

### 四轮独立 COM 探测钉死的事实（`probe/word-com/out/probe_read_sections_com{,2,3,4}.py`）

1. **`doc.Fields` 只含主文档 story**。造「正文 DATE + 第 2 节页眉 PAGE + 页脚 NUMPAGES」，
   `doc.Fields.Count == 1`，跨 story 汇总是 3。要拿全必须遍历 `StoryRanges`。
2. **`StoryRanges` 是按 WdStoryType 枚举值索引的稀疏集合，不是 1-based 连续集合**。
   探针三按 `1..Count` 取直接抛「集合所要求的成员不存在」；实测 `Count=11` 时只有
   1/6/7/8/9/10/11/12/13/15/16 取得到，2/3/4/5/14/17 抛异常。多节页眉页脚的域在
   `NextStoryRange` 链上（第 1 节页眉 0 个域，链上第 2 节 1 个）。实现按 17 个常量键
   逐个试、跳异常、各自走链；验收脚本用 pywin32 的 IEnumVARIANT 枚举，**两条独立路子**。
3. **`Styles` 全量 373 项、遍历一次 696ms**；文档实际用到的样式只有 2~3 项 / 54ms。
   所以 `styles` 类只按段落 `Style` 去重回，不遍历全量。
4. **`BuiltInDocumentProperties` 全量遍历里「上次打印时间 / 上次保存时间」读 Value 抛异常**；
   按 13 个名字的白名单逐个取最稳，自定义属性可全量遍历（未赋值的回空串）。
5. **脚注 / 尾注在 COM 下能读回**（Office.js 时代「能插不能读」那条已失效）。
6. **夹具顺序有坑**：`Fields.Add` 会替换给定 range 的内容；在插完分节符之后对末段调它，
   会把分节符吃掉、`Sections.Count` 从 2 退回 1。探针二就这么撞的，验收脚本把正文域
   放在所有段落操作之后、分节之前，并加一条 `read_sections_fixture_two_sections` 钉住夹具。
7. 中文 Word 里 `Styles("Heading 1")` 抛「集合所要求的成员不存在」，内置样式要用
   `WdBuiltinStyle` 索引（-1 正文 / -2 标题 1 / -3 标题 2）。

### 单一真源（`src/OfficeAI.Contracts/Tools/WordReadSections.cs`）

- 六类值域 `All` / `Description` / `IsValid` / `InvalidMessage`、内置属性白名单、
  `MaxItems=200`、`PromptLine()`、以及**预算裁剪纯函数 `Clip(items, maxChars, offset)`**
  全在这一个文件。契约校验、工具 description（`ToolRegistry.Describe`）、Word 系统提示词
  `{{WORD_READ_SECTIONS}}`、宿主读层、8 条单测共用；Python 真机脚本不手写类别清单
  （非法值判据只验「报错 + 带真源值域这句话」，清单本身由 C# 测试钉住）。
- 预算按每条 `JsonObject.ToJsonString().Length` 累加，纯逻辑不碰 COM，宿主与单测共用一份。
  真机另用 Python 按同款 `ensure_ascii=True` 规则**独立重算一遍** `<= max_chars`，
  不只信工具自报的 `chars`。
- 宿主读层单独放 `OfficeAI.WordAddIn/WordSectionRead.cs`（六类各自的方法），
  `WordTools.ReadDocument` 只在拿到 `doc` 之后加一句分支；默认路径与 ADR-045 时逐字相同。

### 验收（全部实跑）

- `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **388** = 380 + 8）·
  `core-smoke` 全绿 · `officeai eval` **19/19**（84.4s）· `officeai tools` **27** / `--host word` **8**
  · `verify_word_ops.py` **192 → 213 项**（+21）· `verify_word_chat.py` **10 项**（3 步）·
  `verify_excel_ops.py` **77 条**。每轮前后查残留进程，结束为 0。
- 真机场景 19 的关键判据：不传 section 时默认回包字段集合**精确等于**改动前 15 个字段的
  快照，且 `read_document({})` 与 `read_document({"max_chars":500})` 的 detail 逐字节相同；
  `fields` 类 `doc.Fields=1` 但 `tool.total=3` 且与跨 story 枚举的代码集合相等；
  `styles` 类内置总数 373 而 `total` 只有 2 且字号/字体逐个 COM 对账；
  `properties` 内置+自定义 15 条、`notes` 脚注/尾注各 1、`revisions` 1 条、
  `sections` 2 节边距与页眉页脚全部 COM 对账；小预算 260 字符截断后 `next_offset=4`，
  两页拼起来正好是全集且不重不漏；非法 section / `max_chars=0` 被 `invalid_args` 挡住。
- **自证三次**：静态摘掉提示词 `{{WORD_READ_SECTIONS}}` 替换与 `ToolRegistry.Describe`
  追加 → 单测红 2（提示词、工具描述各 1），恢复 388 全绿；真机把 `StoryTypes` 缩成只
  剩主文档 story（模拟「回到只看 doc.Fields」），按 build **退出码**确认编译成功后再跑 →
  **红 2 条**（`fields_cross_story` / `fields_codes_match`），恢复重编译后 213 全绿。
  变异不产生不可达代码（ADR-043 假绿教训）。

### 范围边界与反转条件

- **范围边界**：只加读层。写层 29 op、11 条 check 规则、journal / undo、`WordUndoUnit`、
  `WordTableAnchor`、工具总数、`officeai eval` 用例一字未动；Excel 侧完全没碰。
- **反转条件**：若哪天要按类别**写**（比如按节改页眉、按样式批量改格式），
  就不能复用 `section` 这个名字和这份值域——读写混在一个参数里会让模型以为传了就生效；
  应另立写工具并同步提示词、本 ADR 与 `WordReadSectionsTests`。
- **未闭合仍是两项**：PAGE 域在「多文档 / 未分页」下结果显示 0（ADR-040，属宿主分页行为）、
  修订仍只有全文级 accept/reject（ADR-041，按范围要先解决 `Range.Revisions.AcceptAll()` 留半截）。
  两项都涉及「接受宿主行为只写清边界」还是「立新契约 / 新能力」的方向选择，留给用户拍板。

## ADR-047 · 两项遗留按 **AA 收口**：边界写真话，不立新契约 / 新能力

**状态：已批准（用户「按 AA 收口」）· 2026-11-10 · `check.bat` 四道门（393 C#）
+ `officeai eval` 19/19 + Word 真机 **214 项** / chat 10 项 / 步数 [3,3]
+ Excel 真机 77 条 + `officeai tools` 27 / `--host word` 8**

- **背景**：ADR-040 / 041 留下两项未闭合——PAGE 域在「多文档 / 未分页」下 `Result` 显示 0、
  修订只有全文级 accept/reject。用户问四个 A/B 选项的区别，**没让动手**时先跑了两轮独立 COM
  取证（`probe/word-com/out/probe_decision_ab_com{,2}.py`，临时文档、跑完 Quit，进程 0），
  结论写在当天日志「决策取证 · 用户尚未拍板，仅证据」：

  | 探测 | 结论 |
  |---|---|
  | PAGE=0 的成因 | `Visible=False` 双文档下初始即 `['1','1']`；把目标文档切成**非活动**、`Fields.Update()` / `Repaginate()` / `Activate()` / 切 `wdPrintView` / `ScreenRefresh()` / `PrintPreview` / `ComputeStatistics(2)` / `Information(3)` / 保存重开**全部仍是 1**。0 只在加载项真机特定宿主状态下出现，独立 COM 复现不出来，「非活动文档」不是成因 |
  | 修订逐条 | 倒序逐条 `Revision.Accept()` 全接受 → 条数归零、正文正确；按 `Range.Start` 阈值只接受第 1 段 → 剩 1 条、正文正确。**底层 API 是干净的** |
  | 修订粒度 | 整段替换产生 `insert(type=1)+delete(type=2)` 两条，只 Accept 一条留下「删除原文」半截语义；`Paragraphs(1).Range.Revisions.AcceptAll()` 因 `InsertAfter` 落点错位可能一条都不接受（2→2）；`app.UserName='甲'` 读回是「甲」但 `Revision.Author` 仍是本机名 |
  | 文档现状 | `word_review.md` + 提示词**已写**「别逐条/按段」，缺「不支持按范围/按作者」；`word_page.md` 与提示词**完全没写** PAGE 域结果可能是 0。ADR-046 新增 `section=fields` 把 `f.Result.Text` 原样回给模型（含那个 0），只写话术不收回包，模型照样能读到 0 自行重试 |

- **决策**：两项都选 **A**。产品行为一行不改，只做三件事：① 把边界如实写进提示词与对应指南；
  ② 给 `section=fields` 回包里 PAGE / NUMPAGES 项加 `result_unreliable=true`；
  ③ 这些话术、值域、键名、打标记判据收敛到**一个真源**。
  不立新契约让工具主动重分页，也不做按范围 / 按作者接受修订。

  | 落点 | 改动 |
  |---|---|
  | `Contracts/Tools/WordHostBoundaries.cs`（新增） | **唯一真源**：`PageFieldSlot` / `ReviewScopeSlot` 两个占位符、`ResultFlag="result_unreliable"`、`PageFieldTypes=[33,26]`、`IsPageField`、`MarkIfUnreliable(JsonObject,int)` **纯逻辑**（宿主与单测共用）、`PageFieldLine()` / `ReviewScopeLine()` 两段话术 |
  | `Prompts.cs` | Word 模板的修订 / 页眉两个 bullet 各挂一个占位符，构建链加两个 `Replace`；提示词里两段话术**各只出现一次** |
  | `GuideCatalog.cs` | `Render` 按 `spec.Name == "word_page" / "word_review"` 限定替换；误放到别的指南里的占位符不会被替换、由测试抓红 |
  | `ToolRegistry.cs` | `read_document` 的 `Describe()` 追加**同一份** `PageFieldLine()`，模型每次带 schema 都看得见，不必先 `load_guide` |
  | 两份指南 | `word_page.md` / `word_review.md` 各插一个占位符，正文不手写第二份话术 |
  | `WordAddIn/WordSectionRead.cs` | `section=fields` 组装条目后调 `MarkIfUnreliable(item, type)`；**默认概要路径一行没动** |
  | `WordHostBoundaryTests.cs` / `verify_word_ops.py` | 5 条单测 + 场景 19 新增 1 条 COM 独立对账判据（213 → 214 项） |

- **关键设计判断**：
  1. **标记无条件给**，不按当前 `result` 是不是 0 判——宿主什么时候分页不可控，按值判会让判据时灵时不灵，正是 AA 要避开的形状。真机这次 `result` 是 1 / 2，照样带标记，正好验到这一条。
  2. **话术一份、多处渲染**：`PageFieldLine()` 同时进提示词页眉 bullet、`word_page` 指南、`read_document` 工具 description / schema；`ReviewScopeLine()` 同时进提示词修订 bullet 与 `word_review` 指南。单测钉住「提示词各出现一次、只进各自那份指南、Excel 侧不许带」。
  3. **验收绝不自证**：Python 真机脚本把 `33/26/31`、`result_unreliable` 独立写死，故意不引用 C# 常量；`MarkIfUnreliable` 是纯函数让单测也能钉住值域与键名同源。
  4. 修订侧话术按 ADR-037 口径「明说没有什么 + 给替代路径」，不写代码里不存在的能力名。

- **判据（全部实跑）**：
  - `check.bat` **ALL GATES PASSED**（0 警告、`dotnet test` **393** = 388 + 5、render、format）；
    `officeai eval` **19/19**（88.2s）；`core-smoke` 全绿（实际 54 条，见 S69 记的既有漂移）；
    `officeai tools` **27** / `--host word` **8**。
  - `verify_word_ops.py` **213 → 214 项**：新增 `read_sections_fields_page_types_flagged`，
    COM 独立读回 `[31,33,26]` 与回包 `type` 集合相等、`flagged` 恰好是 `[26,33]`、
    DATE 不带标记、每条 `result` 仍是字符串；默认回包字段集合仍精确等于改动前 15 个（既有判据）。
    `verify_word_chat.py` **10 项**、`verify_excel_ops.py` **77 条**、
    `measure_steps_word.py -n 2` **步数 [3,3] 平均 3.0**（基线未涨）。真机前后查进程，结束 0。
  - **改动生效看内容**：`officeai tools --host word --json` 里 `read_document.description`
    实测含 `result_unreliable` / `宿主分页行为` / `PAGE / NUMPAGES`（长度 472）。
  - **自证两次**：静态把 `Prompts.cs` 两个 `Replace`、两份指南渲染、`ToolRegistry.Describe` 追加
    全摘掉 → `WordHostBoundaryTests` **红 3**（提示词 / 指南 / 工具描述各 1），恢复 5 绿；
    真机把读层调用改成 `MarkIfUnreliable(item, 0)`（可达代码、无不可达分支，按 build **退出码**确认
    0 警告 0 错误后再跑）→ **红 1 条** `read_sections_fields_page_types_flagged`，
    恢复重编译后 214 全绿、最终门禁 393 全绿。

- **反转条件（什么时候重开 B）**：
  1. PAGE：出现「用户切到文档 / 打印后页码仍是 0」或「后台无窗口文档必须拿到可信页码」的真实场景，
     **且**先找到能稳定复现 0 的环境与可用载体，再立新契约。
  2. 修订：出现多人审阅 / 按段接受的实际需求 → **单独立 ADR** 做新能力，
     先解决 `insert+delete` 配对粒度、`Revision.Author` 不可控、按段落点错位三件事，
     再定 `scope` 值域；**不要和收口共用一批判据**（ADR-026 / 032 / 030 后记的教训）。

- **未闭合**：无。r2 §7 队列与四项遗留全部清零，反转条件挂着但不算待办。

## ADR-048 · 对话记忆按文档存

**状态：已批准（用户要求「按文档存，换文档不该看到上次的对话」）· 2026-11-10 · `check.bat` 四道门（407 C#）
+ 真机 9 条 + core-smoke 54 + eval 19/19**

- **背景**：用户问「为什么我用 Excel 一打开，OfficeAI 就有这些记录」。取证：
  `users/chat-history.json` 1249 B、只 1 轮、mtime **20:30:05.798**；
  `logs/excel-addin-probe.jsonl` 同一时刻 **20:30:05.795** 有一条 `chat_reply`（pid 19164、6 步、11.7s）。
  两者差 3 毫秒——是那次对话跑完落盘，打开面板只是**回放**，没有重新执行。
  真正的毛病是三条叠加：**按宿主存**（Excel 一份、Word 一份）、**不绑工作簿**、**消息没有时间戳**。
  所以换任何工作簿打开，看到的都是上次那段文字，且看不出它是历史。

- **参照的形态**（会话按项目存的主流做法）：
  1. 一条会话一个 `chats/<chatId>.jsonl`，每行 `{seq, ts, role, text}`；
  2. `index.json` 的 `chatIdByPath`（路径 → chatId）**首次解析时注册**，之后改名/移动只改键，
     chatId 不变（原注释：*history always follows the file*）；
  3. 路径先 `realpathSync.native().normalize('NFC')` 归一，失败则 key 落在"已解析目录 + 文件名"，
     再失败用原串；旧数据用 `sha256(canonical)[:16]` 兜底，并回看 legacy 键；
  4. 未保存文档用 temp 会话，首次落盘 `rebindChat` / `renameOrMergeChat` 搬到真实路径，
     目标已存在则**按 seq 续号合并**，不覆盖；
  5. `deleteChat` 同时摘掉指向它的映射；`listChats` 给 UI 元数据（`updatedAt`/`firstQuestion`）。

- **决定**：新增 `Core/Chat/ConversationStore.cs`，把上面 1–5 逐一落地；`PaneSupport` 的
  `HistoryFor(host)` 换成 `ChatIdFor(documentKey)` / `LoadHistory` / `AppendHistory` / `ClearHistory` /
  `RebindHistory`。文档键由宿主在 UI 线程取：
  Excel `ActiveWorkbook.FullName`、Word `ActiveDocument.FullName`（未保存时是 `Book1` / `文档1`，
  原样当键；另存为后由 `TakeDocKey` 检测"旧键非绝对路径、新键是"并 rebind）。
  `ChatTurn` 加 `Seq` / `Ts`（UTC ISO），**只给 UI，不进模型消息**（`ChatRunner` 仍只读 Content）。
  面板 `history` 回包带 `ts`/`seq`，渲染加「以下为历史 · 今天 14:32」分隔与 `.historic` 淡样式，
  同一份历史用签名去重，不重复重建。

- **旧数据**：`chat-history.json` / `chat-history-word.json` 首次访问时迁到
  `chats/unbound-excel.jsonl` / `unbound-word.jsonl`，原文件改名 `.migrated`。
  **数据不丢，但不再自动显示在任何文档上**——"换个簿还看到上次对话"正是要消掉的行为。

- **验收（全部实跑）**：
  - `dotnet test` **393 → 407**（`ConversationStoreTests` 14 条：路径归一、hash 稳定、幂等注册、
    不同文档不同会话、seq/ts、截最近、坏行跳过、rebind、合并续号、Clear 摘映射、旧 json 迁移、
    未保存文档稳定；两条首轮红是**判据写错**（`Append(user, assistant)` 写两条却断言一条），实现未动）；
  - 真机 `probe/excel-com/out/probe_chat_docs.py` **9/9**：两个已保存簿各聊一句 →
    `chat-index.json` 两个不同 chatId、两个 jsonl 各自成立、A 文件无 B 的提问；
    回 A 再聊 → A **205 → 416 B**，B **205 → 205 不变**，A 里仍无 B；
  - `core-smoke` 54、`eval` 19/19、`check.bat` ALL GATES PASSED（0 警告）。

- **已知边界（不装作一致）**：
  1. **切工作簿不会自动重绘面板**——Excel 侧没有 interop，`dynamic` 订阅不了 `WorkbookActivate`；
     现在的口径是"关开面板或发下一条消息时按当前文档取"。真要自动刷新得加事件/推送，单独立项。
  2. 未保存文档的 rebind 靠"下一次取键时发现前后形状变化"，不是保存事件；
     覆盖 `Book1 → 另存为` 的常规路径，**连续多次另存为**需要靠事件才严谨。
  3. 没有会话列表 UI（`ListChats` 已有能力）。
  4. Windows 8.3 短路径（`PROGRA~1`）没归一；Excel 给的是长路径，当前不触发。

- **反转条件**：出现"切工作簿必须自动刷新"或"未保存多次另存为丢历史"的真实抱怨 → 加
  `WorkbookActivate` / `DocumentChange` 事件（Excel 侧需要引入 interop 或换推送）；
  出现"要翻多条历史会话" → 做 `ListChats` 的 UI。

## ADR-049 · 覆盖不再问人：拆 `need_confirm`，靠撤销兜底

**状态：已批准（用户要求「写就写、错了能撤」）· 2026-11-11 ·
`check.bat` 四道门（462 C#）+ `verify_excel_ops.py` **77/77** + `verify_word_ops.py` **212/212***

### 背景

我们的写工具原先只要目标格/段有内容就回 `need_confirm`，模型的正确做法是转述给用户等答复。

代价是每改一处多一轮模型往返（整段对话重发），而用户根本看不出这一轮在等什么；
更糟的是**确认被搬到了嘴上**——用户看不到撤销按钮，AI 却在问"要不要继续"，
点"是"之后什么也不会发生，因为模型还得再发一次请求。

### 决定

把 `NeedConfirm` 一个标记拆成两类，闸门只对第二类生效：

| 类 | 判据 | 行为 | 为什么 |
|---|---|---|---|
| **覆盖** | `plan.Record` 已拍（`Snapshot` / `Record`） | **不问**，直接执行 | 快照进 journal，`undo` 能退回去 |
| **销毁** | 没有可回写的快照 | **仍然问** | journal 反推不回来，静默执行就是真丢东西 |

具体：

- Excel 覆盖类：`set_cell` / `set_values` / `set_formulas` / `clear` / `fill_range` /
  `copy_range` / `move_range` 的目标侧。
- Excel 销毁类：`delete_sheet`（整表连数据没了）、`delete_table_row`（无逐格快照）。
  `delete_table` 只去样式与筛选、数据保留，**不算**。
- Word 覆盖类：`set_paragraph_text` / `replace_text` / `set_header_footer`。
- Word 销毁类：`delete_paragraph`（Record 只有段落号、没内容）、删表行/列、
  `accept_changes` / `reject_changes`（拒绝会丢用户自己的改动）。
- **`break_links` 是唯一保留确认的独立工具**：断链把公式换成固定值、链接部件移除，
  Excel 的撤销对这一步不可靠。提示词里明写了这条例外及原因，否则模型会以为"全都不用问"。

### 三项配套（缺一条这个决定就不成立）

1. **回包自证覆盖**：写批 `detail` 带 `overwrote: [op 序号]`（哪几条盖了已有内容）、
   `journal`（undo 的 task_id）、`undo_truncated`（超大区域快照被截断，这批退不回来）。
   拆掉闸门后，`overwrote` 是用户唯一还能看见"我刚盖掉了东西"的地方。
2. **循环层汇总**：`ChatOutcome` 新增 `WriteBatches` / `AppliedOps` / `OverwroteOps` /
   `UndoTruncated`，从信封 `detail` 读，**不解析给人看的文本**。
3. **界面**：AI 消息下挂「已应用 N 项修改（其中 M 项覆盖了原有内容）[撤销]」，
   走 `.ai-auto-applied` 那套呈现。点撤销**直接调 `undo` 工具，不经模型**——
   走模型要重发整段对话（一次几秒 + 一笔钱），还可能"顺手"再改点别的。
   一轮落了多批时按**从后往前**逐个退（先退最近那批，更早的地址才还成立）。

### 真机证据（判据一律 COM 读回，不看工具自称）

- `overwrite_no_confirm_needed`：不带 `confirm` 直接 `ok`、B1 真变成 999、`overwrote=[1]`、`journal` 非空。
- `overwrite_undo_restores_com_readback`：紧跟一次 `undo`，B1 从 `999` 回到 `=A1*2`（**公式**，不是值 20）。
- `destructive_still_needs_confirm`：删表不带 confirm 仍 `need_confirm`，工作表数不变。
- Word 同款三条 + `page_header_overwrite_direct`（页眉直接覆盖）+ `undo_unit_overwrite_executes`。

### 撞出来的两个真 bug（都是"测试替 bug 站岗"）

1. **`Journal.PlanUndo` 恢复公式用了 `values`，而 `set_formulas` 认的是 `formulas`。**
   于是"撤销恢复公式"永远 `need_fix` —— 而单测 `原来是公式的恢复成set_formulas而不是写死值`
   断言的正是 `ops[0]["values"]`，**把错字段名钉成了正确**，全绿了一年。
   改：源码用 `formulas`，测试断言 `formulas` 且显式 `Assert.Null(values)`。
2. **`undo` 失败时把自己的 `detail` 盖掉了 Apply 的 detail**，`failures` 随之丢失，
   只剩一句"有 1 条 op 规划失败"。改：失败时 `detail["apply"] = result.Detail`。

### 未闭合

1. ~~**Word 的 Ctrl+Z 整批撤销没有逐一验收**~~ → **已由 ADR-050 收口**：
   五类（删段 / 删表行 / 删表列 / 接受 / 拒绝修订）逐项真机验过，一次 `Undo` 全退；
   三类销毁随之下架确认，改走宿主撤销批号。
2. **Excel 超过 2000 格的批撤不回来**（`Snapshot` 只存 `truncated` 标记）。
   这类不拦、也不挂撤销按钮，只在 `ai-auto-applied` 上写「改动范围太大，撤销记录没存全」。
   把大区域填充分片是更彻底的做法，但会动到 `apply_ops` 的批语义，单独立项。
3. 面板撤销按钮只在**当轮**有效：历史回放的对话没有 `WriteBatches`，
   想撤旧批次要用 `undo()` 传 `detail.journal`。

### 反转条件

- 出现"AI 覆盖了我重要的数据、撤销没退干净"的真实抱怨 → 先查那批的 `undo_truncated` /
  `detail.skipped`，属实的把对应 op 移回销毁类。
- Word 那三类（删段/删表行列/接受修订）真机验过 Ctrl+Z 能退 → 移进覆盖类，闸门只剩 `break_links`。

## ADR-050 · Word 写批的确认闸门拆净：宿主撤销批号 + 文档指纹

**状态：已批准 · 2026-11-11 · `check.bat` 四道门（463 C#）+ `verify_word_ops.py` **230/230**
+ `verify_excel_ops.py` **77/77**（Excel 侧未受影响）**

### 背景

ADR-049 拆掉了"覆盖要问人"，但留了三类销毁：删段 / 删表行列 / 接受或拒绝全文修订。
理由不是"Ctrl+Z 不管用"，而是 **journal 反推不了**——这几类记的是改动前的段落索引，
删一段之后后面的索引全变，按旧索引回放会把内容写到错段落上。
ADR-049 的未闭合项写的是：真机验过 Ctrl+Z 能退，就移进覆盖类。

### 先量事实，再改语义

`verify_word_ops.py` §20 第一版只做一件事：五类各跑"执行 → 一次 `doc.Undo()` → COM 读回"。

| 场景 | 一次 Undo 的结果 |
|---|---|
| `delete_paragraphs`（删带内容的段） | 回原样 ✅ |
| `delete_table_row`（删有内容的行） | 行数与逐格文字全回 ✅ |
| `delete_table_column`（删有内容的列） | 同上 ✅ |
| `accept_changes`（1 条修订） | 修订数回到 1、正文回原样 ✅ |
| `reject_changes` | 同上 ✅ |
| 一批里既有覆盖又有删段 | 也是**一步**全退 ✅ |

结论：Word 侧"撤不了"从来不是宿主能力问题，是**我们只认 journal 这一条路**。

### 决定

1. **闸门拆净**：三类销毁不再 `NeedsConfirm`，改标 `Overwrites`（回执 `overwrote` 里列出来）。
   Word 写批的 `confirm` 参数从契约里删除——闸门没了还留个字段，只会骗模型多问一句。
   `break_links` 是**唯一**保留确认的工具（不可逆、无快照、宿主也退不了）。
2. **回执给一个能再交给 undo 的批号**：`WordUndoUnit.HostIdKey = "host_undo_id"`，
   形如 `word-host-20261111-113312-0001`。`ChatRunner` 优先用它填 `write_batches`，
   journal 的 `task_id` 退居备用——**同一批只给一个**，两个都发面板会把同一批退两遍。
3. **`undo` 认这个前缀**：`WordUndoUnit.IsHostId` → 调一次 `doc.Undo()`。
   不写"A 等于 Ctrl+Z"这种话：它确实就是 Word 撤销栈里的那一步。
4. **三条硬约束**（都在 `UndoHost` 里，各有真机用例）：
   - 只认**最近一批**。Word 没有可枚举的撤销栈，"退到第 N 步"做不到；旧批号一律拒。
   - **指纹对不上就不退**。写批时记下 `Characters.Count` + 段数，撤销时再读一遍；
     变了说明写完之后文档又被编辑过，盲退一步会退掉**用户自己的编辑**——
     静默改错比撤不干净更糟（`Journal.PlanWordUndo` 的 docstring 早就立过这条）。
   - **退完作废**，再点一次不会把更早的一步也退掉。
5. **面板如实说话**：撤销被拒时不再只写"撤销没成功，改动还在"，而是把宿主给的原因
   （"这批改完之后文档又被编辑过（字数 7 → 13…）"）截 48 字显示，全文进 `title`。

### 撞出来的坑

1. **`delete_paragraphs` 的 Preflight 只认 `from` + `to`**，不认 `paragraphs`
   （虽然 `TargetIndexes` 两样都能读）。验收脚本按 `paragraphs` 传，被 `CheckFields` 挡回
   `invalid_args`——好在那次的 `detail.hints` 直接把 `usage` 和字段清单一并吐出来，一眼看懂。
   这类"规划能读、校验不认"的字段分歧，靠真机跑一遍才暴露。
2. **`NewHostId` 一开始用毫秒时间戳**，和 `Rotate` 撞 chatId 是同一个坑（Windows 时钟粒度
   约 1ms，历史上到过 15ms）。改成"秒 + 自增序号"，并加单测钉唯一性。
3. **旧验收脚本还在传 `confirm=True`**：`Confirm` 删掉后绑定器拒收未知字段，四处全变
   `invalid_args`。逐处删掉，**没有**把字段加回契约去迁就测试。
4. **Excel 的 `Confirm` 还活着**（`delete_sheet` / `delete_table_row` / `break_links` 仍是销毁类），
   别顺手一起删——两个宿主不是同一套语义。

### 判据（全部 COM 独立读回）

- `destroy_paragraph_no_confirm` / `destroy_table_row_no_confirm` / `destroy_table_column_no_confirm`
  / `destroy_accept_no_confirm` / `destroy_reject_no_confirm`：不带 confirm 直接生效。
- `destroy_*_host_undo`：拿回执的 `host_undo_id` 调 `undo`，快照比对与批前**逐字段相等**。
- `destroy_paragraph_host_undo_once`：同一条批号退第二遍 → 拒绝并说明"只能退最近一批"。
- `destroy_host_undo_refuses_after_user_edit`：写完后用户改一个字 → 拒绝，且文档一个字没动。
- `destroy_host_undo_preview`：不带 confirm 只预览，文档不动，之后还能真退。
- `destroy_mixed_batch_host_undo`：覆盖 + 结构混在一批，一个批号一次退干净。

### 未闭合

1. **`doc.Undo()` 的指纹只看字数 + 段数**。用户改了一个字但字数不变（同长度替换），
   指纹拦不住——那种情况会退掉用户那一步。要更严得记录更多指纹（如某几段的文本哈希），
   代价是每次写批多几次 COM 读，先不做。
2. **加载项重启后批号失效**（只存在内存里）。面板按钮点下去会如实报"只能退最近一批"，
   不会退错东西；但用户看到的是一次失败，需要自己按 Ctrl+Z。
3. **Excel 超过 2000 格的批**仍未解决（ADR-049 未闭合 2）。

### 反转条件

- 出现"点撤销把我自己的改动退掉了"的真实抱怨 → 指纹加严（记段落文本哈希），
  或把确认收回来，只留最贵的 `accept_changes` / `reject_changes` 两类。
- Word 后续版本给 `Undo` 加上可枚举/可按名字撤销的 API → 直接按单元名撤，
  指纹护栏可以整段去掉。

## ADR-051 · composer 头部：选区 chip / 附件 chip 与 Word 附件管道

**状态：已批准 · 2026-11-11 · `check.bat` 四道门（468 C#）+ `verify_word_ops.py` **239/239**
+ `verify_excel_ops.py` **81/81** + 无头截图 4 场景断言全绿**

### 背景

方案 §11 阶段 3 第 1 项是「选区 chip（字数 + 400 字预览 + ×）+ `<sel>` 上下文注入」，
并写明它是编辑队列的前置。盘点下来缺的是三样东西：

1. 页面拿不到选区。两侧宿主其实都在读（`ExcelTools.FreezeSelection` /
   `WordTools.SelectionInfo`），但只喂给模型，没有一条给页面的通道。
2. 附件 chip 完全没有。`attach_ok` 只往消息流里丢一行 meta，没有可移除的 chip、
   也没有用户气泡上的回显。
3. **Word 的附件管道是断的**：`WordPane` 的 `case "attach"` 直接回「这个版本还不支持附件」，
   而 `read_attachment` 的 `Host` 默认是 Excel，Word 的模型压根看不到这个工具。

### 决定

#### 1. 选区：宿主只给事实，中文只在页面

- 两侧各加 `DescribeSelection()`，回结构化 JSON：Excel `a1 / rows / cols / clamped /
  column_names / sheet`；Word `chars / text(≤400) / start / end`。
  **一句中文都不在 C# 里拼**——两个宿主共用一份 `app.js`，文案写死在页面 `T` 表。
- Excel 复用 `ClampToDataExtent`：点列头拿到的一百万行照旧收到数据区；
  表头名改成同一个 `out List<string> columnNames`，`read_selection` 的 note 与 chip 共用。
- Word 的 × 发 `selection_clear` → `Selection.SetRange(end, end)` 折叠光标；
  Excel 的 × 只记 `scopeDismissedKey`，**不碰用户的选区**，选区真变了才重新提示。
- 页面低频轮询 `selection_get`（1.2s、`busy` 时暂停）。不引 COM 事件连接点：
  STA 重入与卸载时解绑都比一次只读 COM 贵得多，而且那几十秒选区已被
  `FreezeSelection` 钉住，chip 本来就不该跟着乱点变。
- 发送那一刻把 chip 定格为 `scopeFrozen`（`.is-locked`、× 收掉），`finish()` 解锁。
  用户气泡上挂一份只读快照（照 `AiScopeQuote`），chip 随选区变，气泡不变。

#### 2. 附件：一份 Core 实现，两个宿主、两个方向都说实话

- `Core/Attachments` 补齐 `Remove(id)` / `Context()` / `ToJson()` / `ToJsonArray()` /
  `ReadForTool()`。后三者是**唯一出口**：以前附件清单只在 `PaneControl` 里手拼，
  `read_attachment` 的回包只在 `ExcelTools` 里实现，Word 想接就得复制一遍。
- `read_attachment` 改 `Host = ToolHosts.Any`，Word 工具数 8 → 9；
  `WordTools` 复用 `Files.ReadForTool`，`WordPane` 补齐
  `attach / attach_remove / attach_clear / attach_list` 四个分支；
  `WordTools.BuildContext()` 拼上 Core 的附件段，选区原文用 `<sel>…</sel>` 标出来。
- **chip 上的 × 必须真删落盘文件**。只把 chip 从界面摘掉、模型还能从系统提示的
  附件清单里读到它，是明着骗用户。这条由 `AttachmentPipelineTests` 钉住
  （删完重造一个 store 也看不到；单删不存在的 id 不许连坐）。
- **附件是会话级全局登记**（`BuildContext` 每轮从落盘清单生成），发送后只从界面清空会让
  模型清单和界面说两件事。所以 chip 一直留着，直到用户 × 真删或点「新对话」
  （`attach_clear` 同步清落盘）。用户气泡上的回显是发送那一刻的只读快照。

#### 3. 验收分三层，不靠页面自称

- 页面形状：`uishot` 四个新场景（`#scope-excel` / `#scope-column` / `#scope-word` /
  `#attachments`），断言写进 `document.title`：中文文案、整列用表头名、发送中锁定、
  400 字预览截断省略号、× 发出 `selection_clear` / `attach_remove`、气泡回显数量。
- 宿主数据源：两个诊断端点各加 `GET /selection`（token 保护、只读）。
  真机脚本用 COM 独立读回 `Selection.Address` / `Selection.Range.Text` 对账；
  Excel 侧量整列收窄与单格不挂 chip，Word 侧量字数、原文、折叠后 has=false。
- Word 附件：真机造一份 Core 落盘形状的文件 → `/tool` 调 `read_attachment`
  分页读 → 与 python 直接读到的原文逐字比对，并核 `/tools` 清单含该工具。

### 撞出来的坑

1. **`HeaderNames` 的单格 Value2 是标量**（真 bug，不是夹具问题）。
   `range.Value2 as object[,]` 在选中整列 A:A 时得 null，列名一直是空的；
   以前 `read_selection` 的说明文字里就少「这一列是「金额」」，只是没被验到。
   真机 §19 要 chip 显示表头名，一跑就红。修在唯一出口，顺带补上 note。
2. **Windows 文本模式把夹具的 `\n` 写成 `\r\n`**，8 行多 8 个字符，
   `page2_com_readback` 报 144 ≠ 136。是夹具的锅，写文件时固定 `newline="\n"`，
   没有去改产品代码迁就测试。
3. **dynamic 参数下 `out var` / `out _` 都推不出类型**（CS8183 / CS8197）。
   `ClampToDataExtent` 的注释里早就写过一条，加第二个 out 参数时又撞一次——
   改成全部显式声明局部变量。
4. **`read_attachment` 改 Host=any 牵动 4 处单测**（Word 工具清单精确数组、
   两处 `Assert.Equal(8, …)` 与注释）。它们是"加工具必须显式改这里"的防线，
   跟着掉头是对的，不该把工具藏起来绕开断言。

### 判据

- `check.bat` 四道门 EXIT=0：**468** 条 C#（新增 `AttachmentPipelineTests` 5 条）。
- `verify_word_ops.py` **239/239**（§21 共 9 条：工具清单、选区字数/原文/host、
  折叠后空、`read_attachment` 两页 + 翻页标记 + 尾页）。
- `verify_excel_ops.py` **81/81**（§19 共 4 条：块选区与 COM 地址对账、
  整列收窄、表头名、单格隐藏）。
- 无头：`scope-excel` `text="已选中 B2:D9" / locked=true / afterDismiss=""`；
  `scope-column` `text="已选中「金额」这一列"`；
  `scope-word` `previewLen=101 / ellipsis=true / clearSent=true`；
  `attachments` `before=2 / afterRemove=1 / echo=2 / removeSent=true`。
  `#applied` / `#undo-refused` / `#retry` 全部回归通过。

### 未闭合

1. **历史回放的用户气泡没有选区 / 附件回显**：`users/chats/*.jsonl` 只存角色与正文，
   这两块是当轮 DOM 快照。要补得扩 `ChatTurn` 并迁移历史文件，单独立项。
2. **附件目录按宿主共用**（`users/attachments`），没按文档隔离。两宿主同时开着时
   彼此看得到对方的附件；ADR-048 的「按文档存」还没延伸到附件。
3. **`attach` / `attach_remove` 的 WebMessage 分支没有真机 WebView2 注入验收**：
   形状由假宿主断言、落盘与工具读由真机 `/tool` 验收，中间的宿主分支靠编译 +
   `AttachmentPipelineTests` 覆盖。`/selection` 有真机对账，这条链只差这一环。
4. 队列条 / 编辑队列（阶段 3 第 4 项）仍未做；本轮只完成它的前置。
5. 选区 chip 是 1.2s 轮询，极端情况（快速拖选后立刻发送）可能拿到上一帧的范围；
   真正决定模型行为的是 `FreezeSelection`，chip 只是提示，不影响写入。

### 反转条件

- 出现「chip 说的范围和我发的不是一块」的真实抱怨 → 换成 COM 选区事件推送，
  或把 chip 降级成"发送后才显示"的只读回执。
- 出现「附件明明删了模型还在引用」→ 给 `Remove` 加日志 + 真机 WebView2 注入验收，
  并把附件目录改成按 `FullName` 归属。

## ADR-052 · Word 编辑队列：Bookmark 锚点 + 一次合并发送（2026-11-11 第六轮）

**状态**：已落地（阶段 3 第 4 项）。前置 ADR-051 的选区 chip / 附件 chip 已完成。

### 背景

需求是「批注式待办清单」：圈几段、每段写一句要求，攒成一张卡片，
最后**合成一次请求**交给模型（文案如「待发送的修改」/「原文已被删除」）。用户在方案阶段拍板「编辑队列要做」。

它的锚点是 ProseMirror `DecorationSet`，编辑时由 mapping 自动跟随。我们没有那套内存模型，
但 Word 的 **Range 书签**会跟着文字移动、覆盖文字删光后 `Exists=false`，语义对得上。
代价是要自己管一整套书签生命周期，还要先量清楚 Word 在边界插入时的真实行为。

### 决定

1. **三层分工，一条真源**
   - `Core/Model/EditQueue.cs`：条目、上限（10 条 / 指令 500 字 / 摘录 160 字）、失效判定、
     按起始段落号**倒序**、`Compose()` 合成一条请求。不碰 COM，net10 测试直接引用。
   - `Core/Model/Prompts.EditQueueInstruction`：模型看到的指令模板**只在这里**定义，
     写死三条纪律（按段落号倒序 / 只改列出的目标 / 改完简述）+ 落笔前 `read_blocks` 核对摘录。
   - `WordAddIn/WordEditQueue.cs`：书签增删、按 `FullName` 归属、失效刷新、清理时机。
   - 面板 `web/app.js` 的中文全在 `T` 表；宿主只回结构化事实。两者共用
     `EditQueueItem.ToJson()` 的字段形状，不共用文案。

2. **两个入口同一份代码**：`queue_*` WebMessage 与 `POST /queue` 都调
   `WordEditQueue.Handle(JsonObject)`。面板「点出来的」和真机脚本「验过的」不能是两套
   （ADR-026 那个坑）。诊断端点新增只读 `GET /queue`，以及 `POST /queue` 的
   `compose`（只读合成）/ `consume`（合成 + 清空，不调模型）供 COM 对账。

3. **合并发送的时序**：页面点「发送 N 条修改」只发一条 `queue_send`；宿主按**当下**
   的锚点状态合成指令、清掉全部书签，再回 `queue_started`（权威条数/条目）→ 页面才画
   用户气泡并开始转圈 → 一次 `RunChatCoreAsync`。页面那份队列可能已过期，条数以宿主为准；
   失败时只回 `queue_error`，不会留下空气泡。历史里存的是「批量修改 N 处」，不是那串长指令。

4. **清理时机**（漏一个就在用户文档里留垃圾书签）：发送后 / 清空 / 新对话 / 切到别的文档 /
   关闭文档（`Prune` 按打开文档清单扫，另存为换名也能按书签名扫掉）/ 加载项卸载
   （`OnDisconnection` → `ClearAll`）。队列按 `FullName` 归属，切回来还在；不持久化到会话文件。

5. **不做**：锚点自动重建、跨文档合并、把队列写进 jsonl、Excel 侧队列。
   书签没了就灰显「原文已被删除」，绝不按旧段号猜回去。

### 三层验收（绝不自证）

- **形状**：`EditQueueTests` 13 条（倒序、三条纪律、160 字摘录、上限 10、500 字指令、
  失效过滤、单删不连坐、字段形状一致）。
- **界面**：`uishot` 四个场景写进 `document.title` 断言——
  `queue-word` `title="待发送的修改 · 3/10" send="发送 2 条修改" dead="原文已被删除" rows=3 afterRemove=2`；
  `queue-add` `rows=1 instruction="把这段改成过去时" addSent=true`；
  `queue-collapsed` `collapsed=true rowsWhenCollapsed=0 hint="4 条可发送 · 0 条已失效" rowsAfterExpand=4`；
  `queue-send` `users=1 echo=2 text="批量修改 2 处" cardLeft=0 queueSends=1 chats=0`。
  四张截图目视确认无溢出、按钮没被挤成竖排。
- **真机**：`verify_word_ops.py` §22 共 26 条，全部用 **COM 独立读回**——书签真的存在、
  `Bookmarks(name).Range.Text` 与选区原文逐字对账、段号 2、跳回原文后 `Selection.Range.Text`
  等于书签文本、单删/清空/consume 之后 `Exists` 全 false、文档里 `__aiq_` 残留数为 0。

### 撞出来的坑

1. **真 bug：在书签起始边界插一段，Word 会把新空段「吞进」书签，而不是整体后移。**
   独立 COM 探针量到 `bm_start` 不变、`bm_text` 从 `'第2段用来圈选\r'` 变成
   `'\r第2段用来圈选\r'`。照 `Range.Start` 算段号，会把模型指到刚插进来的**空段**上。
   修在唯一出口：`Refresh` 跳过前导段落标记，从书签内**第一个非空字符**算段落号，
   `AnchorText` 前后都去掉 `\r\n\a`（`WordTools.Clean` 只去尾部）。
   真机 §22b 三条断言把「吞进去」这个 COM 事实也钉住了，将来 Word 改行为会先红。
2. **合成指令里的「原文摘录」有 161 字**（160 + 省略号），单测第一版用 `First(Contains("原文摘录"))`
   选中的是纪律段里「核对原文摘录」那句话 → `IndexOutOfRange`。改锁带引号的摘录行。
   另一条断言拿未排序的卡片首项去比已倒序的合并首项 → 改成按 `qid` 找同一条。
3. **页面是两宿主共用一份**：队列只能 Word 有，靠 `host_hello` 的 `host` 门控
   （`queueCardVisible` / `host_hello` 拉 `queue_list` / 新对话发 `queue_clear`），
   Excel 侧一个 `queue_*` 消息都不会发出去。
4. **1.2s 轮询会把正在输入的指令和光标吃掉**：`editingInHeader()` 在头部有聚焦 input 时
   跳过重绘和轮询，`queueDraft` 保留草稿；指令用 `change`（失焦即存）而不是 `input`。
5. **无头截图**：队列场景不能在 300ms 自动点一次普通发送，否则气泡被弄脏；驱动脚本要跳过。
   `--user-data-dir` 必须用 Windows 绝对路径、截图路径也要绝对，Git Bash 的 `/tmp` 会让 Edge 静默不产图。

### 判据

`check.bat` 四道门 `EXIT=0`（`dotnet test` **481** 条，468 → 481）；
`verify_word_ops.py` **265/265**（§22 新增 26 条）；
`verify_excel_ops.py` **81/81**、`verify_excel_addin.py` 10 段全 PASS（共享页面没把 Excel 带坏）；
`uishot` 四个新场景 + `applied` / `undo-refused` / `retry` 回归全绿。

### 未闭合

1. 历史回放的用户气泡没有选区 / 附件 / 队列回显（`jsonl` 只存角色与正文）——ADR-051 留下的那一条。
2. 队列不持久化，加载项重启就没了（设计里可接受的降级）；批号之类也不落盘。
3. `queue_*` 的宿主 WebMessage 分支没有真机 WebView2 注入验收：形状由假宿主断言，
   状态与书签由 `POST /queue` + COM 对账，中间那一环靠编译 + `PostChat` 共用覆盖。
4. 附件仍按宿主共用，未按文档隔离（ADR-051 未闭合）。
5. 阶段 3 第 2 项（修订开关 + 汇总条）、第 3 项（快照回滚 / 复制 / 重新生成 / 部分采用）仍未做。

### 反转条件

- 出现「改到空段 / 改错段落」的真实抱怨 → 别再猜前导空段，改成在书签里放一个
  不可见的内容锚点，或发送前用 `read_blocks` 逐条核对段号与摘录，对不上就该项不发。
- 出现「队列里的书签污染了用户文档」→ 改成把锚点放在独立 story（如文档变量 / 批注），
  不再往正文写书签。

## ADR-053 · Word 修订：面板开关就是文档级 TrackRevisions + 汇总条逐条决定（2026-11-11 第七轮）

**状态**：已落地（阶段 3 第 2 项）。前置是 ADR-041（按批 `track_changes` 落修订）与 ADR-050（拆掉 Word 确认闸门）。

### 背景

文档侧要两样 Excel 没有的东西：footer 的**修订开关**（默认关，打开后 AI 的改动落成待审修订）和 composer 上方的**修订汇总条**（「修订 · 共 N 处」+ 全部接受/拒绝 + 展开逐条，插入绿 / 删除红 / 格式中性）。方案阶段用户拍板「默认关」。

我们原本只有 `word_apply_ops.track_changes`（模型按批传），既没有用户能操作的开关，也没有汇总条；而逐条接受/拒绝在 `WordHostBoundaries` 的 docstring 里被写死成「只接受一条会留半截语义，属新能力，不在本轮做」。

### 先量事实：旧结论要翻案

独立 COM 探针（新起 Word 实例 → 改 3 处 → 逐条 reject / accept → 打印 `Revisions` 与正文）：

| 动作 | 实测结果 |
|---|---|
| 逐条 `Revision.Reject()` | 语义正确：拒绝「删除」把原文找回来 |
| 逐条 `Revision.Accept()` | 语义正确：接受「插入」保留新文字 |
| 倒序逐条 accept 清空 | 干净，条数归零 |
| **整段替换** | 产生 **insert + delete 两条**；只决定一条会同时看到新旧两段文字 |

结论：**逐条 `Revision.Accept()/Reject()` 本身是好的**；「留半截」说的是整段替换天然产生两条修订，这是 Word 的模型，不是缺陷。旧注释把两件事混成一件，封了一条本来能走的路。

但探针同时逼出另一个真陷阱：**每决定一条，后面条目的索引会前移**（4 条里拒绝第 2 条后，原第 4 条变成第 3 条）。按快照索引批量执行 = 对着错的目标动手。

### 决定

1. **开关 = 文档级 `doc.TrackRevisions`**，不是页面偏好。「默认关」是不去打开它；用户在 Word 自己的审阅选项卡里开了，面板读回来就是开——两边只有一份真值。
2. **`word_apply_ops` 的「会不会落成修订」改成 `track_changes || doc.TrackRevisions`**。第二条必须算进来：开关打开后改动本来就是修订，此时再写 journal、按旧段落索引反推，撤销会把内容重写一遍，和仍挂着的修订叠成两份。`detail` 增加 `track_source`（`batch` / `document` / `off`）、`revisions_before`、`revisions_delta`——条数报**增量**，别让「文档本来就挂着 9 条」被读成本批写了 12 处。
3. **单条决定一次一调**，且决定前**重验目标**：页面把 Get 时的 `type` + `text` 签名送回，宿主比对不上就回 `ok=false + stale=true`，**并附最新列表**，一条都不动。
4. **只有全部接受/拒绝**才走 `Revisions.AcceptAll/RejectAll`；零修订时直接拒绝，不去调。
5. **决定动作包进 `WordUndoScope`**：接受/拒绝是结构性改动，journal 反推不了，只能靠 Word 自己那一步撤销栈兜底（与 ADR-050 同一个理由）。顺手把 `Apply` 里那份内联的撤销单元也收进同一个 scope——同一件事不许有两份判据。
6. **口径只定义一处**：`RevisionView`（WdRevisionType → insert/delete/format/other、上限 50 条、摘录 120 字、签名 80 字）在 Contracts；`WordHostBoundaries.RevisionStateLine(bool)` 是提示词那一句的唯一来源；页面中文在 `T` 表。
7. **顺手清掉过期口径**：`OpCatalog` 里 6 条 Word op 说明还写着「要 confirm / 需 confirm」（ADR-050 已拆），它们会原样进模型的 `available` 提示。改掉，并用单测钉住「Word 侧 op 说明里不再出现 confirm」。

### 验收（三层，都不自证）

- **契约**：`RevisionViewTests` 14 条——类型映射、认不出的不许猜成 format、摘录截断、开关话术必须说清「没定稿 / 别用 undo」、Word 侧 op 说明不许再提 confirm。
- **页面**：`uishot` 三场景，断言写进 `document.title`：
  - `revisions-on`：`title="修订 · 共 3 处" rows=0 switch="修订：开" switchOn=true`
  - `revisions-list`：展开 3 条（`kinds="insert,delete,format"`、`para="第 3 段"`），接受一条后 `rowsAfter=2 titleAfter="修订 · 共 2 处"`
  - `revisions-stale`：`note="第 1 条的原文已经变了，列表已刷新"`，列表仍是 3 条（没被误删）
- **真机**：`verify_word_ops.py` §23 共 21 条，全用 COM 独立读回：开关两个方向都是 COM 真值；开着修订写批进 `Document.Revisions` 且 `journal=None`；汇总条的 `total/type/text/paragraph` 与 `doc.Revisions` 逐字段对账；单条接受后条数 −1 且新文字留下；单条拒绝把原文找回来；过期目标被拒且**条数没变**；关开关后写入不进修订、恢复写 journal。

判据：`check.bat` EXIT=0 / `dotnet test` **495**；`verify_word_ops.py` **286/286**；`verify_excel_ops.py` 81/81；`verify_excel_addin.py` 10 段 PASS。

### 撞出来的坑

1. **验收夹具自己动了文档**：拒绝「删除」会把原文找回来、段落整体后移，再按「第 4 段」去写正好压在一条待删修订上，把它抵消了 → `revisions_off_write_not_tracked` 误报。修法是先 `AcceptAll` 清零再测「关开关写入」，并在脚本注释里写清这个顺序为什么不能反。
2. **索引前移**（见上）：所以单条一次一调，不做批量。
3. **`State` 的 `JsonObject?` 参数**：net472 项目没开 nullable 注解，编译期直接 `CS8632`；改成不加 `?`、运行时判 null。
4. **`WordUndoScope` 缺 `using OfficeAI.Contracts.Tools`**：`WordUndoUnit` 在 Contracts 里，net472 侧不会自动可见。

### 未闭合

- 汇总条只显示前 50 条（`RevisionView.MaxItems`），更多的要看 `read_document(section="revisions")`；界面有「只显示前 N 处」提示，但没有翻页。
- 逐条决定只支持**单条**与**全部**，没有多选；索引前移这个坑决定了多选得另设计目标身份，不在这一轮。
- `author` 只有数据，没有按作者筛选/接受的入口（工具面也没有，见 `WordHostBoundaries.ReviewScopeLine`）。
- 文档级开关开着、批次里又带 `accept_changes` 时，preflight 读不到文档，只能靠运行时语义兜，没有额外护栏。
- 面板只在 `host_hello` / 每轮结束 / 决定动作后拉 `revisions_get`；用户在 Word 那边中途改开关，面板要等下一次拉取才变（没有订阅 COM 事件，理由同 ADR-051 的轮询取舍）。

### 反转条件

如果某个 Word 版本的 `Revision.Accept()` 开始留下半截修订（探针可复现），就退回「只允许全部接受/拒绝 + 让用户去 Word 里逐条处理」，并把 `ReviewScopeLine` 改成明确的能力边界。

---

## ADR-054 · 阶段 3 第 3 项：回退点凭据（不存整篇快照）+ 消息工具栏 + 历史快照（2026-11-11 第八轮）

> 承接 ADR-049 / ADR-050 留下的「撤销按钮只在当轮有效」，以及阶段 3 第 3 项的
> 「快照回滚 / 复制 / 重新生成 / 部分采用」。Word 只有 COM、拿不到整篇结构化快照，
> 所以这一条的**主要工作是证明"做不了什么"**。

### 决定

1. **快照 = 凭据，不是整篇 JSON。** `users/rollbacks/<chatId>.json` 只记「怎么退回去」：
   Excel 是 journal `task_id` 列表（倒序快照回写，能退更早的轮次）；Word 是本轮
   **撤销单元数 + 全文指纹**（`Document.Undo(n)` 一次退整轮）。只留最近 **5** 个，
   回滚成功后把该点及之后一并作废（`DropFrom`）——被丢掉的未来不该还能点。
   硬抓「正文 + 每段格式」会漏表格 / 图片 / 域 / 页眉页脚，回写就是毁文档。
2. **Word 没有指纹就不挂按钮、指纹不符一律拒绝。** 中间夹了用户手工编辑时按步数盲退
   会退掉用户自己的改动，`Undo(n)` 给多了还会把文档清空（独立 COM 探针实证）。
   Excel 的 journal 快照本身就是精确内容，不需要指纹。
3. **消息工具栏**：复制 / 重新生成 / 回滚。复制先试 `navigator.clipboard`，拿不到才走宿主 `copy`；
   重新生成先删最后一对问答（`ConversationStore.DropLastTurn`）再跑，复用**发出那一刻**的
   选区与附件，不重读当前选区；回滚退到「这一轮之前」，与 `undo`（只退最近一批）是两条路。
4. **历史气泡也能挂回滚**：凭据在盘上，面板重开还在（ADR-049 的未闭合项由此收口）。
5. **历史气泡的选区 / 附件 / 队列只读快照**存进 jsonl 的 `meta` 字段，**只给 UI、不进模型消息**。
   坏值 / 非对象一律丢掉，旧 jsonl 没有这个键照常读。形状只在页面 `chatMeta()` 一处定义，
   回包组装只在 `PaneSupport.HistoryTurnJson()` 一处（两个宿主共用）。
6. **「长文流式写作 + 部分采用 / 放弃」不做，且方向留给用户拍板**：我们是 `stream=false`、
   没有 `write_document`、没有块级流式写入，也不存在「已收到 N 块」这个状态。
   按 ADR-037「改真话」口径不挂孤儿 UI；要做先立 ADR 定载体，不许只在页面上摆一张卡片。

### 改了什么

- 新增 `Core/RollbackStore.cs`（`RollbackPoint` / `MaxPoints=5` / `For` / `Append` / `DropFrom` /
  `Clear`，原子写 tmp 再替换，坏文件当空）；`PaneSupport` 增 `Rollbacks` / `RollbacksForHistory` /
  `NextAssistantIndex` / `RememberRollback` / `DropLastTurn` / `HistoryTurnJson`。
- `WordOps` 记本轮 `WriteUnits` + `Snapshot()`（digest / 字数 / 段数）与 `HostRollback(units, digest, …)`；
  `WordPane` / `PaneControl` 在 `PostChat` 收尾落回退点、history 回包带 `rollbacks`、
  新增 `copy` / `rollback` / `regen` 消息；两侧诊断端点加 `GET /rollbacks` + `POST /rollback`
  （`prepare=true` 是验收夹具，产品路径仍是 `PostChat` 的 `RememberRollback`，落到同一个 store）。
- `POST /pane`（两侧）：把 JSON 交给页面执行 `window.chrome.webview.postMessage(...)`，
  **不绕开 `OnWebMessage`、不复制分支实现**；`WordPane` / `PaneControl` 的 `InjectWebMessage`
  各只负责派发一行脚本。真机用它驱动 `attach` / `chat` 分支，再独立读落盘文件与 jsonl 对账。
- `ConversationStore` 加 `DropLastTurn` 与 user 行 `meta`；`ChatTurn.Meta` 带 `[JsonIgnore]`，
  `ChatRunner` 组装 messages 只用 `Role` / `Content`；页面 `app.js` 加工具栏、历史回显、
  发送时把快照随 `chat` 一起交给宿主。

### 验收（全部实跑，判据一律独立读回）

| 层 | 结果 |
|---|---|
| `check.bat` 四道门 | EXIT=0，`dotnet test` **510**（495 → 506 为第七轮前的 ADR-054 主体，本轮再 +4） |
| `verify_word_ops.py` | **313/313**（§24 共 19 条：写批报 `host_undo_id` / `write_units`、`prepare` 落点、`GET /rollbacks` 读回、一次退正文逐字回到写前、退过作废、夹了用户手改被拒且两边都不动、无凭据不许造点、**同长度替换也被拒**；§25 共 8 条：真机 WebMessage 注入 → 附件逐字读回 / `chat` 的 `meta` 落进 jsonl / 坏消息被拒） |
| `verify_excel_ops.py` | **95 条 ALL PASSED**（§20 共 7 条：journal 回退 → COM 值逐格回到写前、退过作废、无凭据不许造点；§21 共 7 条：同款 WebMessage 注入对账） |
| `uishot` | 6 个新场景断言全绿：`toolbar` / `toolbar-rollback` / `rollback-stale` / `history-rollback` / `meta-send` / `history-chips`；另回归 `applied` / `queue-send` |
| `officeai eval` | **19/19**（84.4s），提示词未改，模型链路无连带 |
| 自证 | ①摘掉 `send()` 的 `meta` → `meta-send` 由 `hasMeta=true` 变 `false`；②把 `AppendOne` 写成空快照 → `用户行的快照原样读回` 红 1；③把注入脚本换成 `void(0)`（端点仍回 `ok=true`）→ 真机 `attach_file_readback` / `chat_row_landed` 红 2，**证明判据盯的是落盘不是端点自称**；三次都恢复后 510 全绿 |

### 撞出来的坑（接手时上一轮留下的半成品）

1. **`verify_excel_ops.py` §20 从没跑过**：整块缩进脱出主 `try`（`finally` 悬空 → `SyntaxError`）、
   `_grid()` 未定义、`set_range` 是**编出来的 op 名**（真源是 `set_values` + `address`）。
   三处一起修：缩进归位、加 COM `Value2` 归一的 `_grid`、op 改从 `OpCatalog` 真源取。
   **凭印象写的验收脚本 = 没有验收**；这次是跑起来才照出来的。
2. **新用例首轮红是判据写错**：`快照只进界面回包_不进模型消息` 对全部消息做
   `DoesNotContain("B2:D9")`，而 system 提示词的示例里本来就有这个地址。改成只钉
   「历史那条 user 消息」——实现一行没动（与 ADR-046 的 `returned` 同类）。
3. **net472 宿主没开 nullable 注解**：`string? userMeta` → `CS8632`，两处改回 `string`（ADR-053 撞过同一条）。
4. `Assert.Single(messages.Where(...))` 被 xUnit2031 判成错误（`-warnaserror`），
   改成带筛选谓词的重载。
5. **把两条撤销路混成一条，写成假未闭合**：`HostRollback` 明明是 SHA256(`Content.Text`)
   （实现注释里就写着「不用字数+段数，因为同长度替换拦不住」），第八轮却记成
   「指纹只看字数+段数+文本哈希，同长度替换仍可能漏」——那其实是 ADR-050 `UndoHost` 的护栏。
   按「改真话」纠正文档，并把「能拦」补成 §24h 六条 COM 判据
   （`chars 27→27`、`paragraphs 5→5`、digest 变 → 拒绝且用户改动保留）。
   **照印象写结论 = 没量活代码**，与 §20 那段没跑过的脚本同源。

### 未闭合

- **真机 WebView2 注入验收已补齐**（§25 / §21，`POST /pane` 走真通道，不复制分支实现）：
  注入 `attach` → 从 `users/attachments/<id>/extracted.txt` 逐字读回；
  注入 `chat` 带 `meta` → 在 `users/chats/*.jsonl` 里逐字段对账，且 `text` 不含快照内容；
  缺 `type` 的坏消息被拒。自证把注入脚本换成 `void(0)` 后端点仍回 `ok=true`，
  而两条独立读回判据红 2 —— 判据盯的是落盘，不是端点自称。
- **两条撤销路的护栏强度不同，别混成一条**：ADR-050 的 `UndoHost`（只退最近一批，`undo` 按钮）
  仍只比字数 + 段数，**同长度替换拦不住**——那是 ADR-050 的遗留，本轮未动；
  ADR-054 的 `HostRollback`（消息下「回滚」）用 SHA256(`Content.Text`)，
  **同长度替换能拦**：`verify_word_ops.py` §24h 六条 COM 判据钉住
  （`chars 27→27`、`paragraphs 5→5`、digest 变 → 拒绝且用户改动保留）。
  回退点凭据仍会过期：加载项重启后 Word 撤销栈没了，按钮会如实报"已失效"；
  Excel 超 2000 格的批仍不入栈。
- 历史快照只在**用户气泡**上回显，助手气泡不带；队列合并发送由宿主把权威 `items` 写进 `meta`。
- 「部分采用 / 放弃」待拍板（见决定 6）。

### 反转条件

- Word 侧出现可靠的整篇读回 + 无损回写（或改用 OOXML 差量），才考虑把凭据换成真快照；
  当前 COM 路径下不做。
- 若要做长文写作，先把「块级流式写入 + 断流状态」做成真能力，再谈采用 / 放弃卡片；
  只加 UI 不改提示词 / 工具 / ADR 的反转一律不接受。

---

## ADR-055 · 待拍板项一次做完（2026-11-11 第十轮）

用户拍板原则：**「哪些需要拍板的，一次性执行完，别问我了」**。
本轮据此把第九轮留下的方向项一次做完，不中途再问。取证只看真实行为，不凭印象。

### 决定

| 项 | 决定 |
|---|---|
| 部分采用 / 放弃 | **做，按真值映射**：我们 `stream=false`、无 `write_document` 与块级写入，不编造流式状态。真实等价状态 = `finish_reason=length`（`warnings:["truncated"]`）+ 本轮真有写批 → 卡片的 N 取 `applied_ops`；放弃走现有 `undo` 通道，采用只收卡片。空结果自动重试 1 次（`Prompts.EmptyReplyRetry`，不把空 assistant 写进上下文） |
| 选区浮层快捷入口 | **做**：没有浮层，挂在选区 chip 下方（与 ADR-052 同一处刻意偏差），Word 润色/精简/扩写、Excel 分析/校验，点一下按当前选区发一条预设指令 |
| 修订多选 / 按作者 | **做**：`WordRevisions.DecideMany` 支持 `indexes[]` 与 `author`；索引前移是硬约束 → 按身份（type + text 签名）记目标、**倒序**执行、每条动手前重验，跳过项回 `skipped[]`；页面汇总条加勾选与作者下拉 |
| 同长度替换护栏 | **修**：`UndoHost` 与 `HostRollback` 统一到 `WordOps.DocumentDigest`（SHA256 全文），字数/段数只留在 detail 做诊断 |
| Excel 超 2000 格不入栈 | 不做分片 |
| 附件按文档隔离 | 不做目录隔离（语义同为会话级） |
| 思维导图 | 保持不做，已拍板项不重开 |

### 验收（全部实跑）

`check.bat` **512** 条（新增空回复重试 2 条）· `verify_word_ops.py` **322/322**（§20i 护栏 4 条、
§23b 批量决定 5 条）· `verify_excel_ops.py` **95 条 ALL PASSED** · `officeai eval` **19/19**（82.1s，
提示词正文未改）· `uishot` 新增 `partial-adopt` / `partial-discard` / `scope-presets` /
`revisions-many` 四场景 + 原有回归全绿。

**自证**：把 `UndoHost` 的指纹比对摘掉 → 真机 6 条判据红，且用户手改被 `undo` 退掉
（`p1='工具改的'`）；恢复后 322 全绿。这条把「两条撤销路同一份判据」钉死。

### 反转条件

- 若真要做流式长文写入，先把「块级流式写入 + 断流状态」做成真能力，再把卡片的 N 换成内容块数；
  只改 UI 文案、不改工具/提示词/判据不算落地。
- 多选若改用稳定 id（而非签名重验），要先证明 Word 的 `Revision.ID` 在决定后不漂移，否则退回一次一调。

---

## ADR-056 · 修订列表上限对齐 200，并把两处 O(n²) 读法改掉（2026-11-11 第十一轮）

上一轮把「修订多选 / 按作者」做了，但列表**只给 50 条**，与目标上限 200 不一致。
这轮把数字对齐——顺带量出两个**会把面板焊死**的读法问题。

### 取证

- 目标形态：**上限 200 + 截断提示，没有翻页**。所以我们对齐的是"上限 200、截断提示"，不是造翻页。
- 我们：`OfficeAI.Contracts/Tools/RevisionView.cs` `MaxItems = 50`，页面 `T.revTruncated`
  自己按 `items.length / total` 说话——数字只有一处真源，改一个常量即可。

### 两个真问题（先把数量出来，再动手）

把上限提到 200 后先量耗时，结果两处都随条数超线性增长，**直接提上限等于把面板焊死**：

| 夹具（真实修订） | 改前 |
|---|---|
| 10 条 | 0.18s |
| 30 条 | 1.28s |
| 60 条 | 7.60s |
| 200 条（按此外推） | ~85s |

1. **`doc.Revisions[i]` 逐条索引是 O(i)**：Word 每次按索引取都从头枚举一遍，累计 O(n²)。
   改成一次 `foreach`（`IEnumVARIANT`）遍历，索引仍按枚举顺序给 1..n（与 `Revisions[i]` 同序，
   逐条决定的语义不变）：**200 条 1.58s**（单文档会话实测）。
2. **`WordEditQueue.StartParagraph` 逐条算段号是 O(文档段数)**：200 条修订要 7.4s。
   段号只是列表上"第 N 段"的标签，于是定策略：**条数 < 20 才逐条算**（几毫秒），
   条数多时 `paragraph = 0`，页面这一栏**不显示**——不猜、也不给错的号。
   （试过"预枚举段首 + 二分"，单文档快，但验收会话开 20 个文档时枚举本身就要 8s，不划算。）
3. 顺带：`revision.Range` 每条只取一次（原来 `.Range.Text` 与 `.Range.Start` 各建一个 COM 对象）。

### 判据（都实跑）

| 判据 | 结果 |
|---|---|
| `check.bat` 四道门 | **EXIT=0 / ALL GATES PASSED，513 条**（+1：`修订列表上限是两百`） |
| `verify_word_ops.py` | **336/336**（§23c 六条：造满 200 条真修订 → 全给 / `max=200` / 未截断 / 15s 预算内 / `Items(1)` 对齐 / 多时不报段号） |
| `verify_excel_ops.py` | **99 条 ALL PASSED**（新增 `attach_remove` 注入 2 条：真删落盘目录） |
| `uishot` | 15 场景全绿，新增 `revisions-nopara`（`rows=3 paras=3 allEmpty=true`） |
| 自证① | 循环体内退回 `doc.Revisions[index]` → 100 条 49.3s、200 条直接超时，**4 条判据红** |
| 自证② | 页面文案改回"段号未知" → `revisions-nopara` `allEmpty=false`；恢复后 `true` |

### 踩过的坑（都记下来，别再踩）

1. **`win32com` 的 `obj[i]` 对 COM 集合走 0 基序列**：`capdoc.Revisions[1]` 拿到的是第二条，
   用 `Revisions.Item(1)` 才是一基。判据里若拿它当锚点，会"看着绿其实是另一条"。
2. **构建"已成功生成"不等于产物是新的**：Word 占着 `bin\Debug\...\OfficeAI.WordAddIn.dll` 时
   拷贝失败，但日志仍报 0 错误。判据是**产物时间戳 + 退出码**，不是那行中文。
3. **崩掉的验收 Word 会占着固定端口 18767**：新实例绑不上，于是 COM 驱动新文档、
   工具请求打到旧进程，判据集体对着错的文档说话（症状：`read_document` 段数/文档名对不上、
   `insert_toc` 集合不存在）。`verify_word_ops.py` 现在启动先探端口：**占着就直说 PID 并退出**，
   确认是验收实例才用 `--force-restart`——绝不擅自 kill 用户正在编辑的 Word。
4. **"增长比"不是好判据**：100 条 vs 200 条的耗时比在两次都被同一个大常数主导（变异时反而 1.22），
   骗过判据。改成**绝对预算 15s**：正常会话 1.6s，验收会话 6.6~8.9s，变异 60s+ 或超时。

### 反转条件

- 若以后要显示全部段号，先证明"一次枚举段首"在**多文档会话**里也够快（本轮实测不够），
  或改用稳定的段落标识（书签/`Revision.ID`），否则维持"多时不报"。
  > **已结案（2026-11-11，ADR-058）**：Word 的 `Revision` 本身没有跨编辑稳定的 id，
  > 按文档顺序每次重编；段号对我们是每条一次跨进程问答。
  > 维持"条数多不显示"，这是载体限制，不再挂未闭合。
- 若把上限继续往上提（>200），必须重跑 §23c 的 15s 预算；`revision_cap_max_is_200` 与
  单测 `修订列表上限是两百` 要同步改，两处都改才算改对。

---

## ADR-057 · 队列三条消息逐条验，顺带挖出两条假绿判据（2026-11-11 第十二轮）

上一轮的未闭合第 4 条：`queue_update` / `queue_remove` / `queue_goto` **只由 `queue_add` /
`queue_clear` 代表验过**。通道通了不等于这三条各自对——它们是三条不同的破坏面。

### 三条消息各自的破坏面（判据按这个设计）

| 消息 | 写错的后果 | 判据怎么咬住 |
|---|---|---|
| `queue_update` | 1) 指令没落 → 用户白改；2) **顺手把书签覆盖的文字改掉** → 用户圈的原话被工具吃掉 | 1) `GET /queue` 读回 `instruction`；2) COM 直接读书签 `Range.Text`，改指令前后逐字相等、且等于宿主回报的 `text` |
| `queue_remove` | 队列里删了、文档里留着 `__aiq_n` 死书签 → 用户文档平白多垃圾，且下次 `NextFreeName` 要绕 | `Bookmarks.Exists(name)` 为假 + 开 `ShowHidden` 扫全量 |
| `queue_goto` | 选中别的文档的范围（验收会话开了一堆文档，`ActiveDocument` 一直在切） | 选区文本 == 书签文本，且选区落在书签 `Start/End` 内，且 `ActiveDocument.Name` 就是本篇 |

再补两条**反向**判据（注入通道最容易"看起来 ok 其实没校验"）：
空白指令（`"   "`）必须被同一份 `SetInstruction` 拒；不存在的 `qid` 不许凭空改到别的条目上。

### 序栅栏代替 sleep 猜

注入是异步派发，回包只发到页面，Python 看不到。上一轮靠轮询等状态变；这一轮多了一个难题：
**"被拒绝"是没有状态变化的**，轮询等不到任何信号。做法是拿后一条消息当**序栅栏**——
同一 UI 线程、同一队列，后一条处理完就意味着前一条已经处理完。于是：
注入空白 update → 紧接着注入 `goto` → 等选区真挪过去 → 再读 `instruction`，仍是上一条合法值
= 空白确实没写进去。不用 `sleep(0.5)` 赌时间。

### 自证挖出的真问题：两条判据一直是假绿

变异 `remove` 分支（不调 `DeleteBookmark`）后重跑，预期 3 红，实际只红 2 条——
`*_no_leftover_in_com` 还是绿的。查到原因：

> **Word 把下划线开头的书签当隐藏书签**：`Bookmarks.Count` 不计入、按索引枚举看不到，
> 但 `Bookmarks.Exists(name)` 照样为真。

`__aiq_` 恰好是双下划线开头。所以凡写成 `for i in range(1, Count + 1)` 的"扫全部书签"
永远是空列表、永远绿——**从 §22i 写下那天起就是假绿**。修法是先置
`doc.Bookmarks.ShowHidden = True`，再用集合的 `_NewEnum` 迭代（`for bm in doc.Bookmarks`，
不依赖索引是 0 基还是 1 基）。修完同一变异下 4 条全红（`queue_remove_one_com_readback`、
`queue_no_leftover_bookmarks_in_com`、`pane_inject_queue_remove_bookmark_gone_com`、
`pane_inject_queue_remove_no_leftover_in_com`），恢复后 347 全绿。

这条比"判据写错"更隐蔽：**判据本身在描述一个 Word 不提供的视图**。教训与 ADR-056 的
`Revisions[i]` 同源——**先量 COM 的集合语义，再写"扫全部"**。

### 判据（都实跑）

| 项 | 结果 |
|---|---|
| `check.bat` 四道门 | **EXIT=0 / ALL GATES PASSED，513 条**（本轮没加 C# 单测） |
| `verify_word_ops.py` | **347/347**（§25c 新增 11 条；§22i 的假绿判据同时改成 `ShowHidden` + 迭代） |
| 自证 | 变异 `remove` 不删书签 → **4 条红**（含修好的两条）；恢复后 347 全绿 |
| 环境 | 真机前后 `WINWORD` / `EXCEL` 均为 0，18767 未被占 |

### 反转条件

- 若把 `__aiq_` 前缀改成不以 `_` 开头，隐藏书签这个坑消失，但**用户可见书签列表里会多出
  `aiq_n` 垃圾**，更糟：维持双下划线 + 判据用 `ShowHidden`。
- `queue_send`（consume）仍走一条既有判据（§22h 三条），若以后改合并发送的语义，
  必须补一条"注入 `queue_send` → 队列清空 + 书签全消失"的落盘判据（页面侧另有 `queue-send` 场景）。

---

## ADR-058 · 三个「不做」的决策收口（2026-11-11 第十三轮）

ADR-056 的反转条件里留了一句"或改用稳定的段落标识（书签 / `Revision.ID`）"，于是未闭合清单一直挂着
"换 `Revision.ID` 前先证明它不漂移"。这轮把三项一直悬着的收口。

### 1. 不引入 `Revision.ID`：Word 给的 id 本身就是位置序号

Word 的 `Revision` 没有跨编辑稳定的标识，按文档顺序每次重编。所以我们维持 `index`，
并加一层保障：`DecideMany` 每条落笔前重验 `(type, text)` 签名，位置漂了就**拒**而不是改错目标
（§23b 五条判据）。结论：不引入 `Revision.ID`，也不去证它漂不漂。

### 2. 段号维持「条数多就不显示」：COM 每条一次跨进程问答

`WordEditQueue.StartParagraph` 每条都要跨进程读 COM，200 条实测 7.4~8s，
验收会话开着 20 个文档更慢（ADR-056 量过）。段号对我们是"每条一次跨进程问答"，不是顺带就有。
故 `exactParagraph = total < 20` 保留、`MaxItems = 200` 不变。这条从"未闭合"**结案**，不再是待办。

### 3. 脱敏（redaction）不做：用户早已拍板，不重开

「只有选区脱敏（B5）按用户要求不做（自用，不考虑数据安全）」。
完整脱敏（标记私有 → 所有读路径回占位符 → 聚合排除防反推）是完整功能，
不是小补丁。与思维导图同属"已拍板不做"，**不进待办清单**。

### 判据

本轮只做决策收口，没有改代码，因此没有新增判据；第十二轮的 `check.bat`（EXIT=0 / 513 条）与
`verify_word_ops.py`（347/347）仍然代表当前代码状态。

### 反转条件

- Word 若提供 O(1) 的段号/块号（或 `Revision.Range` 能一次批量给出所有段落起点），段号策略要重估。
- 用户若改口要脱敏：B5 方案是 `users/redactions.json` 存 `{sheet, range, label}`、
  读工具回 `<已隐藏:标签>`、聚合排除该格、`apply_ops` 禁写该区——
  四个面缺一不可，只做读侧等于没做（`sum` 能反推）。
- 若把 `DecideMany` 的签名重验摘掉换成纯 index，`§23b` 与 `rollback_*` 会集体变松，别这么改。

---

## ADR-059 · 合并发送的注入判据，与一个顺序陷阱（2026-11-11 第十四轮）

ADR-057 收尾时留的最后一条：`queue_send` 只有 §22h 三条既有判据，没有 `POST /pane` 注入版。

### 它和其余队列消息不一样：注入一次就会真跑一轮模型

`WordPane` 的 `queue_send` 分支在清队列、删书签之后 `await RunChatCoreAsync(...)`。所以判据
**只断宿主侧**，不断模型说了什么——那属于 `verify_word_chat.py`，混进 ops 脚本会让"不花钱的门禁"变花钱。

5 条判据（§25d）：种子就绪 / 派发了 / `GET /queue` 清空 / 每枚 `__aiq_` 书签 `Exists` 为假 /
jsonl 落盘那条 user 行的 `meta.queue` 与发出的条数对得上。

### 坑：`meta.queue` 的顺序和 `/queue` 的 `items` **相反**

- `GET /queue` 的 `items` 是队列顺序（先加的在前）；
- `queue_send` 落盘的 `meta.queue` 来自 `queue.Compose()` 的 `Items`——按**段号倒序**
  （合并指令要求倒序落笔，§22c 已单独验过）。

第一次跑就看到 `meta.queue` 是 `qid 2` 在前、`qid 1` 在后。判据若按顺序比会莫名其妙变红，
所以用**集合 + 长度**比：断言"这两条都在、条数对"，顺序交给 §22c 那条专门的判据。

### 自证

把 `["queue"] = result["sent"]?.DeepClone() ?? new JsonArray()` 改成 `["queue"] = new JsonArray()`
（即不写留痕）→ `pane_inject_queue_send_history_has_queue_meta` **1 红**（`meta=null`），恢复后 352 全绿。

### 顺带查清：端口被用户 Word 占着时，**不要**换个端口跑验收

`WordDiagEndpoint.cs:31` 确实支持 `OFFICEAI_WORD_PORT` 环境变量，技术上能让验收实例绑 18768。
但 `users/word-bridge.json` 是**两个进程共用的**：验收实例会把端口写成 18768，用户那个 Word 的
token/端口记录就错位，他下次点面板会 401。所以脚本维持固定 18767 + "占着就打印 PID 并 `EXIT=2`"，
**不引入换端口**。要跑就先关掉那个 Word，或等它关。

### 判据（都实跑）

| 项 | 结果 |
|---|---|
| `check.bat` 四道门 | EXIT=0 / **ALL GATES PASSED**，513 条 |
| `verify_word_ops.py` | **352/352**（+5：§25d） |
| 自证 | 摘掉 `queueMeta` 的 queue 留痕 → **1 红**；恢复后全绿 |

### 反转条件

- 若把 `queue_send` 改成"先调模型再清队列"，`queue_cleared` 与 `bookmarks_gone` 的等待预算要重估
  （现在它们发生在调模型之前，200×0.1s 足够）。
- 若 `meta.queue` 改成队列原序，判据可以收紧成顺序比较；但那时 §22c 的倒序断言必须一起改，
  两处只能有一种顺序说法。

---

## ADR-060 · 顶部两枚按钮的箭头规则，与"能力不存在就不摆按钮"（2026-11-11 用户报的 bug）

用户报三件事（附截图）：
1. 点「移动到左侧」只弹「这个宿主不支持把面板停到另一侧」，而且弹了好几条；
2. 「移动到左侧」的箭头方向不对，应该朝左；
3. 面板移到左侧后，那颗向左箭头的按钮应该变成「收起面板」，右侧同理。

### 根因（三条都在同一处：图标与状态各写一份）

1. **图标与文案不同源**。`app.html` 里 `title="移到左侧"` 是写死的，SVG 底稿画的是"箭头向右"；
   而翻转条件写在 `applyPaneSide` 里，**只有收到宿主回话才执行**。于是在 Word 上（宿主回
   `unsupported`，函数提前 return）图标永远是底稿的"箭头向右"，跟"移到左侧"当场矛盾。
2. **收起按钮的图标从不镜像**。它的底稿是"面板在左、箭头向左"，面板明明在右侧也照画——
   于是两枚按钮一个说"移到左"、一个说"收起"，箭头却都朝左。
3. **不支持时既不禁用也不去重**。`unsupported` 分支只插一条提示就返回，按钮仍可点，
   点五次就是五条一模一样的黄字（用户截图里正是五条）。

### 修法：一条规则 + 一个能力字段

**规则**：`paneSide` 是唯一状态，两枚按钮的图标都由它推出，**同条件镜像**（面板在右则两枚都翻）：

| 面板在 | 移到另一侧 | 收起 |
|---|---|---|
| 右 | 箭头左（目标左） | 箭头右（往右收） |
| 左 | 箭头右（目标右） | 箭头左（往左收） |

两个箭头永远相反；"面板在左时那颗左箭头按钮是收起"是这条规则的推论，不是特例。
页面加载即 `syncSideButton()` 跑一次，不再等宿主回话；文案、`aria-label`、`disabled`、
`hidden`、`flipped` 全在同一处算（`syncSideButton`），别处不许再写第二份。

> **⚠ 本条这段是错的，见 ADR-061。** 当时把"`move_pane` 每次回 `unsupported`"读成
> "Word 只能右停靠"，实际是 Core 用 `pane.GetType().GetProperty("DockPosition")` 反射——
> COM 对象（RCW）的类型是 `System.__ComObject`，**一次都没真正设置过**。两个宿主实测都支持左停靠。
> 现行为：`host_hello` 只报当前侧；`pane_side_movable=false` 只作兜底路径（老宿主 / 真不支持）。

**能力字段**（保留原文，作为"别拿工具的返回值当宿主能力"的反例）：Word 的 CTP 只有右停靠，
设 `left` 会被静默忽略（`move_pane` 每次都回 `unsupported`，用户实测），所以 `host_hello`
直接带 `pane_side_movable=false`，页面把按钮 `hidden` 藏掉——**能力不存在就不要摆一颗点了
只会报错的按钮**。兜底路径（老宿主没有这个字段，点了才回 `unsupported`）也收敛成
"藏起来 + 提示只说一次"。

### 判据（都实跑）

| 项 | 结果 |
|---|---|
| `uishot` `#pane-right` | `title="移到左侧" moveFlipped=true moveHidden=false collapseFlipped=true warns=0` |
| `uishot` `#pane-left` | `title="移到右侧" moveFlipped=false moveHidden=false collapseFlipped=false warns=0` |
| `uishot` `#pane-word-nomove` | `title="这个宿主不支持换侧" moveHidden=true warns=0`（握手就藏，不给人点） |
| `uishot` `#pane-unsupported` | 点一次后 `moveHidden=true warns=1`（只一条，不刷屏） |
| `verify_word_addin.py` | **11/11**，新增 `host_hello_reports_no_side_move`：日志里 `pane_side_movable=false`、`pane_side=right` |
| 自证 | 摘掉 `collapseEl.classList.toggle('flipped', …)` → `#pane-right` 由 `collapseFlipped=true` 变 **false**（正是用户看到的"两个箭头同向"）；恢复后为 true |
| 视觉 | `pane-right.png` 放大：左按钮"竖线左+箭头左"、右按钮"竖线右+箭头右"；`pane-left.png` 恰好相反 |

### 未验 / 不做

- ~~**Excel 侧到底支不支持换侧，没有实测**~~ → **ADR-061 已实测：支持**
  （`result=left`，`side_now=left`）。当时"不写死字段、点一次探测"的选择是对的，
  但探测返回的 `unsupported` 其实是自家 bug，不是宿主能力。
- `check.bat` 本轮**没跑成**：用户正开着 Excel（`输电部项目清单汇总表（技改）-2025.12.17.xlsx`），
  加载项锁着 `bin\Debug\net472`，`ExcelDnaBuild` 拷 `.xll` 失败。Word 侧单独构建通过，
  `verify_word_addin` 也是新 DLL 跑的。Excel 关掉后要补跑一次四道门。

### 反转条件

- ~~若 Word 某版本真的支持左停靠~~ → **已发生，见 ADR-061**：不是"某版本"，是**一直支持**，
  错在我们没发出去。`pane_side_movable` 已从 Word 握手移除，判据改为两枚按钮可点、
  移位后互换箭头，真机断"真的挪过去了"。
- 若把收起按钮的底稿改成"面板在右"那一档，两枚的翻转条件就不再相同，必须同时改 `#pane-*`
  四个场景的期望值——两处只能有一种画法。

---

## ADR-061 · 换侧能力从来没试过：`__ComObject` 反射拿不到属性（2026-11-11 修 ADR-060 的假结论）

### 怎么发现的

用户报「点移动到左侧只显示不支持」，ADR-060 据此写下"Word 只能右停靠"，并把按钮藏了。
本轮补跑门禁后想给 Excel 补同一条判据，先数日志：

```
2026-11-11T09:03:37.610Z to=left result=unsupported pid=31532   ← 用户点的五次
… 五条全 unsupported
```

`PaneDock.Move` 返回 `unsupported` 有两个来源：属性**不可写**、或**写进去但读回来不是那个值**。
于是去看反射代码：

```csharp
var prop = pane.GetType().GetProperty("DockPosition") ?? pane.GetType().GetProperty("Position");
if (prop == null || !prop.CanWrite) return "unsupported";   // ← 每次都走这里
```

`pane` 的类型在编译期是 `ICustomTaskPane` / `Microsoft.Office.Core.CustomTaskPane`，
但运行时拿到的是 **RCW**，`GetType()` 返回 `System.__ComObject`——**上面一个属性都没有**，
`GetProperty` 必然 null。也就是说：**代码一次都没有尝试过设置停靠**，
`unsupported` 是"我没找到属性"，不是"宿主做不到"。

反编译确认能力是有的（`ilspycmd`，Excel-DNA 1.9.0）：

```
ICustomTaskPane.DockPosition  MsoCTPDockPosition  [DispId(7)]  get; set;
```

### 修法：能力由持有类型引用的那一层给，判据留在 Core

`PaneDock` 不再反射，改成接收两个委托：

| 参数 | 谁实现 | 干什么 |
|---|---|---|
| `SetCode(object pane, int code)` | 各宿主 add-in 项目 | 用**自己那份强类型 API** 写（`((CustomTaskPane)pane).DockPosition = (MsoCTPDockPosition)code`） |
| `GetCode(object pane)` | 同上 | 读回来，**判成败必须用它** |

Core 只管两件事：`0 = 左 / 2 = 右` 的码值映射、以及"设完再读一遍，读回来才是真的"。
两个宿主的枚举值一致（`msoCTPDockPositionLeft = 0`、`msoCTPDockPositionRight = 2`），
但类型不同，所以不能放进 Core——这也是当初误用反射的动机，现在用委托把类型留在宿主侧解决。

### 真机结论（这次是真发了）

| 宿主 | `result` | `pane_type` | `restrict` | 读回 |
|---|---|---|---|---|
| Excel | `left` / `right` | `System.__ComObject` | — | `side_now=left/right`，`pane-layout.json` 跟着写 |
| Word | `left` / `right` | `Microsoft.Office.Core.CustomTaskPaneClass` | `msoCTPDockPositionRestrictNone` | 同上 |

**两个宿主都支持左右停靠**。`pane_side_movable=false` 从 Word 握手移除（页面重新摆出那颗按钮），
只在"老宿主 / 真不支持"时作兜底。

### 判据（都实跑）

| 项 | 结果 |
|---|---|
| `verify_excel_ops.py` §22（+6） | `pane_side_left_supported` / `right_supported` / 两侧 `readback` / `pref_restored` 全绿 |
| `verify_word_ops.py` §26（+6） | 同上（Word 一侧还带 `restrict` 进日志） |
| `verify_word_addin.py` | 11/11，`host_hello_reports_side` 断言 `pane_side` 合法且**不带** `pane_side_movable=false` |
| `dotnet test`（`PaneDockTests` 11 条） | 524 全过。假 delegate 钉住四种结局：成功 / **静默忽略→unsupported** / 抛异常→failed / 没能力→unsupported；自证：删掉读回比较 → `宿主静默忽略写入时判成不支持_而不是成功` 立刻红 |
| `uishot` | `#pane-nomove-host`（原 `#pane-word-nomove`，改为兜底语义）`moveHidden=true warns=0` |
| `verify_word_addin.py` 旧判据 | 删掉 `host_hello_reports_no_side_move`（它把假结论钉成了契约） |

### 教训（已写进 06 章 6.2 第 5 条）

**凡"宿主不支持"的结论，先问一句：我们真的发出去了吗？** 特别是跨进程调用——
工具返回的 `unsupported` 可能来自我们自己的探测失败，而不是宿主能力缺失。
落日志时把 `pane_type` 这类**能证伪推断**的字段一起打出来，下一次才不用重新猜。

### 反转条件 / 仍未闭合

- 若某天真的遇到不支持的宿主：它会在 `host_hello` 里给 `pane_side_movable=false`（或点了回
  `unsupported`），页面走兜底隐藏 —— 这条路有 `#pane-nomove-host` 与 `#pane-unsupported` 守着。
- 面板宽度、位置在不同 DPI 下未做视觉验收（只断读回值，不做像素比对）。

---

## ADR-062 · Word 没有「打开面板」入口；补 Ribbon 时撞到 IDispatch 只有一份（2026-11-11 用户报的 bug）

### 用户报的现象

「Excel 有这么个按键可以打开 AI 面板，Word 没有，导致收起 AI 面板后，没法调出来。」

Excel 侧一直有（ADR 更早）：`TabHome` 的 `OfficeAI` 组里一颗「打开面板」。Word 侧**从来没有**
实现 `IRibbonExtensibility`——面板是加载项在 `PollDocument` 里自动建的，收起之后确实没有任何入口。

### 修法

`WordAddIn` 实现 `IRibbonExtensibility`，XML 与 Excel 同形（`TabHome` / `OfficeAI` 组 /
`id='officeaiPane'` / `label='打开面板'` / `onAction='OnShowPane'`），
`startFromScratch='false'`（否则会把 Word 自带选项卡全拆掉）。
`ShowPane` 改成返回 bool 并落 `pane_shown` 日志，`OnShowPane` 落 `ribbon_show_pane`（带 `button` / `visible`）。

### 撞到的坑：按钮画出来了，点下去毫无反应

第一版按"正规写法"给回调单独声明一张 `[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]`
接口，类保持 `[ClassInterface(ClassInterfaceType.None)]`。真机表现：

| 观测 | 结果 |
|---|---|
| `ribbon_get_custom_ui` 日志 | 有（XML 被取了，**按钮真的画出来了**） |
| UIA 找 `Button(Name='打开面板')` | 找到，enabled，不在屏幕外 |
| 点下去 | 面板没回来，`ribbon_show_pane` **一条日志都没有**，Word 也不弹错 |

根因用一句 COM 查询就能钉死（不要凭猜）：

```python
obj = win32com.client.Dispatch('{7A2E4C6B-1D3F-4A8E-9B2C-5D6E7F8A9B01}')
obj._oleobj_.GetIDsOfNames('OnConnection')   # -> dispid 1        （IDTExtensibility2 那份）
obj._oleobj_.GetIDsOfNames('OnShowPane')     # -> 未知名称（-2147352570）
```

> **CCW 只暴露一个 IDispatch，而且不一定是新加的那个接口。** `ClassInterfaceType.None` 下，
> QI 到的是 `IDTExtensibility2` 那份；自己声明的 dispinterface 根本没被选中。Word 按名字找
> `OnShowPane` 找不到，**静默失败**（不弹「无法运行宏」）。

改用 `[ClassInterface(ClassInterfaceType.AutoDispatch)]` 后：

```
OnShowPane     -> dispid 1610743819
GetCustomUI    -> dispid 1610743818
ShowPane       -> NOT FOUND          （internal，不该暴露，正好）
```

**对标证据**：Excel-DNA 的 `ExcelRibbon` 本来就是
`[ComVisible(true)] [ClassInterface(ClassInterfaceType.AutoDispatch)]`（`ilspycmd` 反编译 1.9.0
`ExcelDna.Integration.CustomUI.ExcelRibbon`）——所以 Excel 侧从来没出过这个问题，
不是"Word 特殊"，是我们自己写错了。

### 判据：只能从界面上点

面板是 WebView2，里面是 DOM。**加载项自己说 `visible=true` 不算数**（ADR-037），
而 Word 的对象模型里**没有** `Application.CustomTaskPanes`（Excel 才有），
UIA 是唯一的外部读法。`verify_word_addin.py` 新增 6 条（11 → **17 项**）：

| 判据 | 读的是什么 |
|---|---|
| `ribbon_get_custom_ui` | 加载项日志：Word 真的来取了 XML |
| `uia_available` | 缺 `uiautomation` 直接红，不静默跳过 |
| `ribbon_button_present` | UIA 在功能区找到「打开面板」且 enabled、不在屏幕外 |
| `pane_collapsed_by_uia` | 点面板里的「收起 AI 面板」→ 页面根 `Document(Name='OfficeAI')` 从 UIA 树消失 |
| `ribbon_reopens_pane` | 点功能区按钮 → 该 Document 节点重新出现 |
| `ribbon_callback_fired` | 日志 `ribbon_show_pane.visible is True`（回调**真的进了 IDispatch**） |

### 自证（两次，都要能红）

| 变异 | 期望 | 实测 |
|---|---|---|
| `ClassInterface` 改回 `None` | 按钮在、点了没反应 | `ribbon_reopens_pane` + `ribbon_callback_fired` 红，其余 15 绿 |
| 按钮 `label` 改成 `打开面板X` | 根本找不到按钮 | `ribbon_button_present` 红 + 三条流程判据显式红（共 4 红，总数仍是 17） |

第二个变异还暴露了判据自身的问题：按钮找不到时 `GetInvokePattern()` 抛 LookupError，
把后面三条判据和 `no_internal_errors` 一起跳过——**红一条掩盖四条，总数还从 17 缩到 16**。
已改成"按钮不在时三条流程判据显式报红"，并给 `uia_window` 单独一条兜底。

### 未验 / 不做

- **CTP 上没有 ✕**：UIA 里 CTP 内部只有 WebView2（`Chrome_WidgetWin_0` → `Chrome_WidgetWin_1`
  → `RootView`），没有标题栏关闭按钮。用户关面板的唯一路径就是面板里那颗「收起 AI 面板」。
- 若 CTP 因换文档窗口等原因失效，`ShowPane` 会 `catch` 后置空重建（有兜底，但这条**没有判据**，
  因为没有可稳定复现的触发方式）。
- Excel 侧未改（用 Excel-DNA 的 `ExcelRibbon`，本来就是 AutoDispatch，用户的截图就是证据）。

### 反转条件

- 若将来把 `ClassInterface` 改回 `None`（例如为了减少暴露面），**必须同步手写 IDispatch**，
  否则 Ribbon 回调立刻静默失效；`ribbon_callback_fired` 会红。

---

## ADR-063 · 面板顶部那行「OfficeAI ⌄ ✕」不是我们的，但可以收掉（2026-11-11 用户报的 bug）

### 用户报的现象

「顶部这里有两个 OFFICE AI，显得重复，上边那行能不能直接去掉，连带那个 X 还有下箭头符号，
以及空白区域。」另一条：「这个按钮能不能加点标志」。

重复的是两样东西：**Office 自己的 CTP 标题栏**（`OfficeAI　⌄　✕`，粗体、无品牌色方块）
和**页面自己的那一行**（蓝方块 + OfficeAI + 换侧/收起两枚按钮）。
Ribbon 上的「打开面板」只有文字（`size='large'` 且没有图标），Excel 侧同样。

### 取证（先量，再定做法）

`CustomTaskPane` 没有隐藏标题栏的 API（只有 Title/Width/Height/DockPosition/Visible），
把 Title 设成空串照样留一条 28px 空白。但标题栏是**独立的子窗口**，两个宿主实测结构一致：

```
MsoCommandBar 'OfficeAI'              ← CTP 帧
  NetUINativeHWNDHost 'OfficeAI'  28px  ← 标题栏（⌄ 和 ✕ 都画在这一层）
  MsoWorkPane                           ← 工作区，我们的控件挂在它下面
    NUIPane → NetUIHWND → NetUICtrlNotifySink → CMMOcxHost → WindowsForms 控件
```

| 宿主 | 帧客户区原点 | 标题栏 | 工作区 |
|---|---|---|---|
| Word | (1500,180) | (1508,187)-(1912,215) | (1508,215)-(1912,1003) |
| Excel | (1500,223) | (1508,230)-(1912,258) | (1508,258)-(1912,1003) |

两处都是「标题栏 28px、左右内缩 8px、工作区紧贴标题栏下沿」。
**别按 `MsoCommandBarDock` 找帧**：那是 Word 的泊坞容器类名，Excel 里换成 `EXCEL2`，
按它找在 Excel 上必然"找不到面板"（验收脚本第一版就这么假失败过一次）。
从控件往上爬、认「同时有 `NetUINativeHWNDHost` 和 `MsoWorkPane` 两个直接子窗口的那层」才对。

### 决策

`Core/Pane/PaneChrome.cs`：**先上提工作区，再藏标题栏**，顺序不能反。

1. 先藏的话，工作区不动，顶上留一条 28px 空白——正是用户说的"空白区域"；
2. 先挪再藏，万一挪失败还能把标题栏放回来，退化成今天的双行，不会留半拉子；
3. 设完**读回来对账**（`GetWindowRect` 相等 + 标题栏 `WS_VISIBLE` 为 0），不对就 `Restore` 并报 `failed`。
   判"标题栏可见"用 `GetWindowLong(GWL_STYLE) & WS_VISIBLE`，**不能用 `IsWindowVisible`**：
   父窗口（整块面板）收起时它恒为 false，会把"面板收起"误判成"已经藏好"。

两个宿主各挂一条 700ms 看门狗（`PaneControl` / `WordPane`），因为 Office 在换侧、改宽、
DPI 变化、面板重建时都会把标题栏重新摆出来。`NeedsWork` 是"要不要动"的唯一判据：
`标题栏可见 || 工作区顶 != 标题栏顶`。只在状态变化时落 `pane_chrome` 日志，否则 700ms 一行。

Ribbon 图标：`Core/Brand/BrandIcon.cs` 用 GDI+ 现画品牌标记（颜色/圆角照抄
`web/app.css` 的 `.panel-mark`：`#2f6fed → #7b5cf0`、圆角 5/16），`AxHost.GetIPictureDispFromPicture`
转 `IPictureDisp`，两个宿主的 Ribbon 都改用 `getImage` 回调。
**不存 PNG 资源**：两处样式同时改不会漂。

### 验收（`tools/devtools/verify_pane_chrome.py`，两宿主各 11 条，共 22）

| 判据 | 读什么 |
|---|---|
| `ctp_found` / `header_window_found` | 外部进程遍历窗口树，禁用 Word 专属类名 |
| `header_hidden` | 标题栏窗口 **WS_VISIBLE 位为 0** |
| `work_pane_flush` | 工作区顶 == 标题栏顶（空白被补掉，不是留一条灰条） |
| `work_pane_grew` | 工作区高度为正且标题栏高度为 28 |
| `log_ends_covered` / `log_never_failed` | 日志最后一态是 `covered`/`already`，全程没有 `failed` |
| `log_detail_has_frame` | 日志 detail 里有 `frame=MsoCommandBar`（真值，不是我写的常量） |
| `ribbon_button_found` | UIA 按名字找到按钮（顺带证明名字没改坏） |
| `ribbon_button_has_icon` | 按钮矩形里品牌色像素数 ≥ 200（只有文字时是 0） |

头一次 tick 常在控件挂进 CTP 之前（那层还没有 `MsoCommandBar`），记 `no_ctp` 属正常生长，
所以判的是**最后一态**，不是"全程不许出现 no_ctp"。

### 自证（两次，都要能红）

| 变异 | 实测 |
|---|---|
| 注释掉 `ShowWindow(header, SwHide)` + 去掉 Ribbon 的 `getImage` | 5 红：`header_hidden` / `work_pane_flush` / `log_ends_covered` / `log_never_failed` / `ribbon_button_has_icon`（`brand_pixels=0`） |
| `plan.Y` 不减标题栏高度（只藏不挪） | 只红 `work_pane_flush`（`work.top=215 header.top=187`），其余全绿 |

另：`PaneChromeTests` 7 条钉住算术（两组真机坐标 + 零高度 + 零尺寸 + 帧原点为 0 + 看门狗判定）。

### 未验 / 已知代价

- **内层窗口链没有跟着长高**：`MsoWorkPane` 上提 28px、高度 +28 之后，里面的 `NUIPane`/`CMMOcxHost`/
  我们的控件仍是原来的 788px。结果是页面底部比面板底边少 28px——那一条是页面底色（白），
  肉眼等同底部留白。没有去逐层 `SetWindowPos`：8 层 Office 内部窗口各挪一次，
  Office 一重排就得重来，收益不抵风险。
- **✕ 和 ⌄ 一起没了**：面板再也没有 Office 自带的关闭/拖动菜单，收起只能点页面里那颗「收起 AI 面板」，
  换侧只能点页面里那颗箭头。这是用户明确要的（"连带那个 X 还有下箭头符号"）。
- 高 DPI（125%/150%）和换主题时只做了算术正确性验证，没做像素级比对。
- Office 版本把结构改了（类名/层级变了）→ `no_ctp`，**自动退回双行**，不会白屏也不会崩。

### 反转条件

- 若某天 Office 提供了隐藏 CTP 标题栏的正式 API，立刻改用 API，删掉 `PaneChrome` 的 Win32 部分。
- 若去掉了看门狗（只在 Load 时做一次），换侧/改宽之后标题栏会重新冒出来——`header_hidden` 会红。
- 若把 `SelfVisible` 换回 `IsWindowVisible`，面板一收起就会被判成"已藏好"，再展开时标题栏回来没人管。

---

## ADR-064 · 打开 Office 时默认不弹面板，做成开关（2026-11-27 用户要求）

### 用户原话

「把他改为打开 office 时，默认没打开 AI 窗口。」随后补一句：
「或者这样，搞成一个选项，可以改为默认打开，和默认不打开。」

也就是说：**默认收起**（打开文档先看内容），但要有地方能改回自动弹。

### 取证：先确认"收起"不会把功能一起关掉

面板是 CTP + WebView2，工具执行与 `/pane` 注入都要经过它。真机量了一遍
（Word 03:14、Excel 03:17 两轮日志，截图 `logs/pane-startup-hidden.png` /
`logs/pane-after-ribbon.png` / `logs/excel-startup-hidden.png` / `logs/excel-after-ribbon.png`）：

| 事实 | Word | Excel |
|---|---|---|
| `ctp_created.visible`（读回值） | **False** | **False** |
| 建完是否仍然 `webview2_ready` + `page_ready` | 是（20.5s / 22.6s） | 是（10.6s / 12.7s） |
| 面板收起时 `/tool` 能不能执行 | 能（`read_document` ok） | 能 |
| 外部枚举可见 CTP 帧 | 无 | 无 |
| 点 Ribbon「打开面板」后 | 帧出现（w=420）、页面正常 | 帧出现（w=420）、页面正常 |

关键结论：**CTP 不可见时控件照样实例化、页面照样加载**。所以"默认收起"不会砸掉
`/pane` 注入、`/chat`、`Write` 这些依赖面板的通道（Word 的 `WordThread` 借控件
`BeginInvoke`，句柄已创建）。这是被量出来的，不是推的——若哪天宿主改了这个行为，
`verify_pane_startup.py` 的 `*_page_loaded` 会红。

### 决策

**配置项**：`users/pane-layout.json` 加一个键，和停靠偏好同住一个文件：

```json
{ "side": "right", "auto_open": false }
```

- **缺键 = 关**。老配置（只有 `side`）升级后自动落到"不弹"，不需要迁移代码；
  用户要弹就勾一次菜单，写进去 `true`。
- 读写必须**保留对方**：`SavePaneSide` 早先是整份重写，加第二个键之后那样写会把
  另一个键抹掉。现在是 `MergeLayout(root, side?, autoOpen?)`，`null` 表示"这次不改"。
- 写盘失败**不许静默**：`WriteLayout` 的 catch 里落 `core-*.log` 一行
  `写 pane-layout.json 失败`；页面只认宿主**读回**的值，写不进去就显示旧状态（不骗人）。

**两个宿主各两处调用点**：

| 位置 | 启动期 | 「打开面板」重建时 |
|---|---|---|
| Excel `AddIn.CreatePane(tag, show)` | `show = PaneSupport.AutoOpenOnStart()` | `show = true` |
| Word `WordAddIn.CreatePane(bool show)` | 同上（`PollDocument` 里） | `show = true` |

重建必须 `true`：否则「打开面板」重建出来的面板照样不显示，按钮就成了死键。

**显示之后补一次停靠**：面板不可见时 `DockPosition` 设了会被宿主忽略（只有读回才看得出来，
ADR-061 同一课），所以 `ShowPane` 在确认 `visible == true` 之后调
`AlignSideToPreference()`——偏好是"左"而当前在"右"才挪一次，支持不了就什么也不做。

**界面开关**：⋯ 菜单第三项「打开 Office 时自动显示面板　开/关」。

- 状态**只有一个来源**：`host_hello.auto_open`，值来自宿主读盘；点击发
  `pane_auto_open {on}`，宿主写盘后**读回**再回包，页面照回包改字。
- 不做"先改界面再等回包"：写盘失败时页面会显示"开"、下次启动还是不弹——界面骗人比没有开关更糟。

### 验收

**真机（新脚本 `tools/devtools/verify_pane_startup.py`，两宿主各 8 条，共 16，全绿）**

| 判据 | 读什么 |
|---|---|
| `*_startup_hidden` | 外部遍历主窗口，**没有**可见 CTP 帧（420 宽、同时有 `NetUINativeHWNDHost` 与 `MsoWorkPane` 的父层） |
| `*_log_created_hidden` | 本次运行日志 `ctp_created.visible == false`（证明是我们设的，不是宿主没画） |
| `*_ribbon_click` / `*_ribbon_opens` | UIA 的 `InvokePattern` 点「打开面板」→ 帧真的出现（**界面入口只能从界面点**，ADR-062） |
| `*_page_loaded` | `webview2_ready` + `page_ready` 都在（收起状态不影响功能） |
| `*_switch_on` / `*_switch_off` | 注入 `pane_auto_open`（与页面点击同一条 WebMessage 路径）后，**盘上** `auto_open` 跟着变，且 `side` 不被抹掉 |

脚本自带 `pane-layout.json` 备份/还原、置为出厂状态（删掉 `auto_open` 键），并按自己拿到的
PID 清理 Quit 之后仍活着的 `/automation -Embedding` 实例（ADR-056 的同一课：不清就会占
18766/18767 与 net472 的 dll，下一轮 build 报 MSB3026）。

**无头（`tools/devtools/uishot/`，四个场景，断言写进 `document.title`）**

```
auto-open-off    : state="关" menuOpen=true sent=0
auto-open-on     : state="开" menuOpen=true sent=0
auto-open-toggle : state="开" sent=1 lastOn=true
auto-open-fail   : state="开" sent=1 lastOn=false   ← 宿主写失败，页面保持旧值，没自己先改
```

截图 `logs/auto-open-menu.png`（三项菜单、"关"右对齐）。

**别的脚本为什么要改**：`verify_*_addin.py` / `verify_*_ops.py` / `verify_pane_chrome.py` /
`measure_steps_word.py` 验的是"面板在"的场景，默认收起会让它们找不到 CTP。
统一在起宿主前调 `tools/devtools/pane_layout.py` 的 `force_auto_open()`
（写的就是产品这个配置项，跑完逐字节还原）——**不是给验收另开入口**。

### 代价与已知

- 启动时**仍然**创建 WebView2（进程/内存和以前一样），只是不显示。省的是视觉干扰，不是资源。
- Excel 的停靠偏好在不可见时可能设不上，靠 `ShowPane` 里那次补写兜住；
  若某天宿主连 `Visible=true` 之后也不接受 `DockPosition`，`AlignSideToPreference` 会
  记 `move_pane result=unsupported`（不假装成功）。
- 面板一旦被用户关掉，回来仍然只能点 Ribbon（ADR-062 的结论没变）。

### 反转条件

- 想回到"打开就弹"：把 `users/pane-layout.json` 改成 `{"side":"right","auto_open":true}`，
  或在面板 ⋯ 菜单里勾一下。代码不用动。
- 若某宿主变成"不可见时控件不实例化"（`webview2_ready` 不出现）→ 改成"建好立刻隐藏"
  （`Visible = true; Visible = false`），或改成首次点击才建 CTP；`verify_pane_startup.py`
  的 `*_page_loaded` 会是第一个红的。
- 若把 `CreatePane` 的重建路径也写成 `show = false`，「打开面板」会变成死键——
  `*_ribbon_opens` 会红。

---

## 附：被推翻过的决策（保留记录，防止反复摇摆）

| 决策 | 曾经的结论 | 推翻原因 |
|---|---|---|
| 桥的语言 | v1："优先 .NET 8" | 单机不需服务化；批量已是 Python；双语言双打包无收益 |
| 桥的语言（三次） | ADR-002-R："Python（弱偏好）" | 判据层次用错：优化了**维护者的迭代成本**，而用户要的是**使用者侧的稳定与易用**。→ .NET 10 自包含单文件（ADR-002-S） |
| 桥的语言（二次） | ADR-002："Python + stdlib" | 原论证循环论证（用"批量必须 Python"反推桥），已降级为弱偏好并重写为 ADR-002-R |
| 桥的 HTTP 实现 | ADR-002："stdlib `http.server`" | 为"零依赖"过度妥协，SSE 手写 chunked、TLS 原始；已改 Kestrel |
| 打包 | v1/v2.1："PyInstaller 单文件" → ADR-017："venv + bat" | 前者杀软误报；后者依赖系统 Python，"几年后打不开"。→ 自包含单文件 exe（ADR-017-S） |
| 交互层 | 评审版："建议 WPF + COM" | 那是基于"批量授权 + 内网管控"的假设；实测是 M365 零售 + WebView2，假设不成立 |
| 批量模式 | v1："openpyxl / xlwings + 并发" | openpyxl 非无损且不支持 `.xls`；xlwings 必须有 Excel，与"无 Office"自相矛盾 |
| Excel 工具数 | v1："25 个" | 实际列了 29 个（数错了）+ `apply_ops` = 30 |
