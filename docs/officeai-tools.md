# OfficeAI · 工具规格（契约）

> 这是**实现依据**，不是介绍文档。写代码时逐条对照，不许"差不多就这样"。
> 数量更正：v1 写"Excel 25 个"，实际列了 **29 个**，加 `apply_ops` 共 **30 个**。

## 先看清哪节是现状（2026-11-10 校准）

| 节 | 状态 |
|---|---|
| 一~五（`/api/*` 传输层、SSE、证书、窗格侧执行） | **历史**：Bridge / Office.js 那套已随 ADR-032 退役。页面 ↔ 加载项走 WebView2 `WebMessage`，端点见 `officeai-runbook.md` |
| 六（Excel 工具，ADR-024） | **现状**：Excel-DNA + 纯 COM |
| 六（历史）（Excel 30 工具，Bridge / Office.js 版） | 历史，勿照它写代码 |
| 七（Word 工具，ADR-028/034/035/038/039） | **现状**：纯 COM 加载项 + 4 份按需指南 + 查修闭环 + 编辑已有表 |
| 八（PPT） | 计划，未实现 |

**数字一律以代码 / CLI 为准**（文档曾多次落后于实现）：
`officeai tools` = Excel **24**、`officeai tools --host word` = Word **8**、
`OpCatalog.Excel` = **53 op**、`OpCatalog.Word` = **29 op**（模型可见 27）、
`check_workbook` **6 条**规则、`check_document` **11 条**规则（清单都在 `CheckRules`）。
ADR-034 起 `ExcelOps.Implemented` / `WordApplyOpsArgs.KnownOps` 都只是 `OpCatalog.Names(host)` 的别名，
不是另一份词表；13 份指南按 host 分发（Excel 8 / Word 5）。
ADR-035 起两个 check 的 issue 带 `suggest`（一条能原样进 `ops[]` 的 op），
规则→修复 op 与结构性标记也登记在 `OpCatalog`。
带「历史」标注的节里保留旧数字，仅供追溯，不是现状。

---

## 一、传输层

| 端点 | 方法 | 用途 |
|---|---|---|
| `/taskpane.html` | GET | 窗格页面（桥自己托管，同源） |
| `/api/run` | POST | 发起任务，返回 `text/event-stream` |
| `/api/tool_result` | POST | 窗格回传单个 tool_call 的执行结果 |
| `/api/health` | GET | 桥存活 + 当前任务状态 + 版本 |
| `/api/history` | GET | 读对话记忆（`users\chat-history.json`） |
| `/api/history` | PUT | 覆盖写对话记忆，上限 60 条、单条 4000 字 |
| `/api/history` | DELETE | 清空对话记忆（窗格「清空对话」会调它） |
| `/api/model` | GET / PUT | 读 / 保存模型端点配置（含供应商切换，见下） |
| `/api/model/test` | POST | 用**未保存**的配置试连一次厂商 `/models`，顺带回模型清单 |
| `/api/dev/reload-pane` | POST | 让窗格 `location.replace(href+"?r="+ts)` 自刷新（改完 addin 的 JS 不用求人关开窗格） |

### 模型配置：多供应商，但只存一个文件

`GET /api/model` 返回三块：当前生效值（`supplier` / `model` / `base_url` / `has_key` / `max_tokens`）、
`templates`（7 个预设：deepseek / dashscope / zhipu / hunyuan / minimax / kimi / custom），
`suppliers`（每家一行：`base_url` / `model` / `has_key` / `is_current` / `models` 候选 / `note`）。

`PUT /api/model` 带 `supplier` 就**先切到那家**（把它存档投影成当前配置），再按 `ModelPatch` 的字段保存。
`api_key` 留空 = 不改；`clear_extra_body: true` 才算清空（`null` 表达不了"清空"）。

存储仍然是 `%USERPROFILE%\.officeai\model.env` 一个文件，两类键：

```ini
OFFICEAI_CURRENT_SUPPLIER=deepseek      # 当前用哪家
OFFICEAI_SAVED_deepseek_KEY=sk-...      # 各家存档，切回来不用重填
OFFICEAI_SAVED_dashscope_MODEL=qwen-max
OFFICEAI_MODEL_KEY=sk-...               # 当前那家的投影（运行时只读这几行）
OFFICEAI_MODEL_BASE_URL=https://api.deepseek.com/v1
```

**运行时只读投影**，所以 `ModelConfig` / `DeepSeekClient` 一行没改——切供应商只是改写投影。
好处是手改配置文件的习惯不变；代价是"手改投影"和"各家存档"可能不同步，切一次供应商就以存档为准。

几条硬规矩：

- **切到没配过 key 的家，投影成空**，绝不拿上一家的 key 顶替。否则会把 DeepSeek 的 key 发给通义，
  401 返回后用户以为是配置页坏了
- 只做 OpenAI 兼容（`/chat/completions`）。anthropic / gemini 协议不实现，需要的人选「自定义」填镜像端点
- 不做视觉模型分流：`deepseek-flash` 本身支持 Vision，额外的视觉模型是多余的一层
- `templates` 里千问必须带 `/compatible-mode`、智谱必须带 `/paas/v4`——少一段就是 404，
  而 404 在窗格里只会显示"连不上"，看起来像 key 错了

`POST /api/run` 请求体：

```jsonc
{
  "mode": "direct",              // "direct" 直调工具 | "chat" 走模型
  "tool": "read_range",          // mode=direct 时必填
  "args": { "sheet": "Sheet1", "address": "A1:D20" },
  "intent": "把 D 列单价乘以 1.1",  // mode=chat 时必填
  "context": "活动工作表：电气；已用区域：A1:J174",  // mode=chat 时可选：现场描述
  "history": [                   // mode=chat 时可选：最近几轮对话（只带文字）
    { "role": "user", "content": "把 B2:B3 加粗" },
    { "role": "assistant", "content": "已加粗 B2:B3" }
  ],
  "screen": false,               // mode=chat 时可选：先截一张 Excel 窗口当图片发出去
  "task_id": "uuid-v4"           // 客户端生成，用于日志关联与幂等
}
```

> **`context`（现场描述）**：窗格在发消息前采集「活动工作表 / 已用区域 / 用户当前选区」，
> 拼成一段塞进系统提示的「当前上下文」。**没有它，模型听到"这个表"只能自己猜**——
> 实测同一句话（"这个表有什么问题吗"）在 7 张表的工作簿上：
>
> | | 工具调用 | 结果 |
> |---|---|---|
> | 不带 context | 12 步，7 张表各读一遍 + 3 张 check | 预算用光，正经分析没做完 |
> | 带 context | 8 步，全在「电气」一张表上，且更深（get_layout + 连续 get_cell_meta） | 13 秒给出完整结论 |
>
> 采集失败或超时（3 秒）就传 null，不能因此发不出消息。窗格只报**区域**不报单格选区——
> 谁点开窗格前都停在某一格，那种"选区"是噪音。
>
> **`history`（多轮）**：窗格在每次答复后把「用户这句 + 答复正文」存进内存，下次请求带最近 3 轮。
> **只带 user/assistant 的文字，不带工具往返**——`tool_calls` 与 `tool` 结果必须严格配对，
> 裁剪切在半路会让下一次请求直接 400；而"再加个边框"这类指代只需要文字就能接上。
> 代价是模型不知道上一轮调过哪些工具，它会自己重读一遍，比 400 便宜。
> 实测：第一轮问"这表多少行"、第二轮只带 history 问"那它几列"，**零工具调用**直接答对。
> 失败的那一轮不进历史（没有 assistant 文本可记，记成半个来回会让下一次出现连续两条 user）。
>
> **`unchecked_changes` 的判据**：只认**真的落盘**（写工具没有显式 `dry_run=true` 且成功——ADR-025 之后默认就是执行）。
> 只跑了预演不算——预演一个格子都没动，挂这条警告是误报。
> 另一个 warning 是 `unverified_claim`：答复声称改了但本轮零改动（也没有产出文件）。
> 桥会先纠正一轮（附 `Prompts.ClaimCorrection`），纠过还不改就挂这条警告把真相交给用户。

> **`screen`（看这屏）——历史能力，现已下线**：Bridge / Office.js 时代，桥在**开流之前**
> 用 `PrintWindow` 截 Excel 主窗口（`XLMAIN`，不抢焦点），
> 成功则作为第一条 user 消息里的图片（`image_url` data URL）发出去；失败直接 503 并说明原因
> （最小化/锁屏会截到全黑，会被挡下）。它只拿**可见区域**——滚动出去的、被窗格挡住的部分都没有，
> 所以当时"看完整版式"走 `export_pdf`（PDF→PNG）。刻意**不做成模型可调用的工具**：
> 截图会把工作簿内容送到云端，什么时候截必须由用户按按钮决定。
>
> **ADR-032 退役 Bridge 后截图与 PDF→PNG 一并下线，ADR-037 明确不补回。**
> 当前 `export_pdf` 只返回 PDF 路径，没有任何工具写 `detail.images`；版式判断走
> `get_layout` + `check_workbook`，提示词第 7 条已写明「没有看图能力」。


### 对话记忆：`users\chat-history.json`

窗格启动时 `GET /api/history` 把记忆摊回对话区，每成功一轮 `PUT` 一次，「清空对话」发 `DELETE`。
**只存 user/assistant 的文字**：`tool_calls` 与 `tool` 结果必须严格配对，存下来再回放很容易 400，
而指代（"那它几列"）只需要文字。给模型的上下文仍截最近 3 轮，文件本身留最近 60 条。

### `mode=undo`：按 journal 撤销一次任务

```jsonc
{ "mode": "undo", "args": { "task_id": "要撤销的任务 id", "confirm": false } }
```

做过的写操作会把**改动前值**记进 `data/journal-*.jsonl`。撤销就是把它读回来、
反推成一批 `set_values` / `set_formulas` / `set_number_format`，交给 `apply_ops` 执行。

**和写操作一个规矩：默认只预览**（`confirm:false`），看得清要恢复哪些区域再 `confirm:true`。
窗格的气泡下有个「撤销这次改动」：点一次出预览，同一个按钮变成「确认恢复」，再点才落盘。

几条刻意的设计：

- **逆序恢复**。同一区域被改过两次（原值 1 → 2 → 3），倒着恢复才回到 1；正序会停在 2，看着像没撤干净
- **原来有公式就恢复成公式**。journal 的 `before` 同时记 `values` 与 `formulas`——
  只记值的话，撤一个"把公式换成值"的操作会把公式位置变回一个死数字，看着"还原了"，其实丢了可追溯性
- **恢复不了的如实报**。格式、列宽、行高、冻结、插删行列、表格、透视、图表这些 journal 不记
  （Office.js 没有一次拿全格式的 API），会列进 `detail.skipped` 并挂 `undo_partial`。
  **"撤销" ≠ "回到任务之前"**，这个错觉必须自己戳破
- **不检测冲突**。任务之后用户手改过的区域也会被覆盖——返回里明说了，选择权在用户
- 撤销本身也是一次写操作，所以它自己也会进 journal（可以撤销撤销）

`final.detail.undoable` 表示这一轮有没有留下 journal 记录，窗格靠它决定要不要显示撤销按钮。

SSE 事件（`event:` / `data:`）：

| event | data | 说明 |
|---|---|---|
| `ready` | `{task_id, host, api_set}` | 流建立，附带能力自检结果 |
| `tool_call` | `{id, name, args}` | 桥要求窗格执行。窗格**必须**回 `POST /api/tool_result` |
| `log` | `{level, message}` | 过程日志，窗格显示在折叠区 |
| `ping` | `{}` | 每 15s 一次，防 WebView2 空闲超时 |
| `cancel` | `{reason}` | 桥要求窗格停止后续执行（超时/用户取消） |
| `final` | `{reply, tool_calls, elapsed_ms}` | 任务结束（成功或失败都发这个） |
| `done` | `{}` | 流结束标记 |

> **`final` 里的错误码位置（T2 定死）**：`code` 只在 `final.reply.code`，**顶层不再放一份**。
> 两处各放一个 code 迟早会不一致，那样窗格就会显示一个和日志对不上的原因。
> 超时的样子：`{"reply":{"ok":false,"code":"timeout","suggestion":"立即执行 check_workbook..."},"tool_calls":1,"elapsed_ms":120034}`

`POST /api/tool_result` 请求体：

```jsonc
{ "task_id": "uuid-v4", "id": "call-3", "ok": true, "result": { ...工具返回信封... } }
```

**并发规则（ADR-009）**：`task_lock` 占用中收到新 `/api/run` → 立即 HTTP 409 + `{"ok":false,"code":"busy","detail":{"retry_after_ms":800}}`。**不排队**——排队会让窗格看上去卡死。

**SSE 响应头**（缺一个都可能被中间层攒住或缓存）：`Content-Type: text/event-stream; charset=utf-8`、`Cache-Control: no-cache`、`X-Accel-Buffering: no`、`Connection: keep-alive`。

**错误分支必须在开流之前**：状态码一旦写出就改不了。所以 `mode`/`tool` 缺失、未知 `mode`、锁被占，一律 4xx + JSON，不进 SSE 流。

---

## 二、返回信封

```jsonc
// 成功
{ "ok": true,
  "op": "write_range",
  "plan": ["B2:D10 ← 9 个值"],
  "detail": { "cells": 9, "undo_records": 1 },
  "warnings": [] }

// 失败 / 需确认 / 需修正
{ "ok": false,
  "code": "need_fix",
  "message": "有 1 条 op 规划失败，atomic 模式下整批未执行",
  "suggestion": "按 detail.failures 修正后重提；确实要部分成功就用 commit_mode=best_effort",
  "detail": { "failures": [ {
      "index": 2, "op": "set_values", "code": "invalid_range", "message": "第 2 条（set_values）：…",
      "fix": "检查工作表名与 A1 地址；跨表写用 \"表名!A1:B2\"",
      "usage": { "op": "set_values", "guide": "writing", "note": "…",
                 "guide_call": "load_guide([\"writing\"])", "fields": [ … ], "submitted": { … } },
      "valid_range": { "address": "A1 记法；跨表写用 表名!A1:B2", "sheet": "必须是 available.sheets 里的名字" },
      "available": { "ops": [ … ], "guides": [ … ], "sheets": [ … ] },
      "did_you_mean": [ … ] } ] } }
```

- `plan` 是**给人看的**一句话列表，必须能对上用户的心智（"B2:D10 ← 9 个值"而不是 "range_write ok"）。
- `detail` 给**模型和程序**，字段名固定，不许自由发挥。
- `warnings` 不阻断，但模型必须转述。
- **失败详情（ADR-036）**：`detail.failures[]` 与开流前的 `detail.hints` 都由
  `Contracts/Tools/FailureHints.cs` 一处生成：`usage`（op 的 guide / note、`OpCatalog` 字段组、
  契约 `[Description]`、`submitted` 原文）、`valid_range`（宿主传进来的 COM 真实段数 / 表数 / 地址口径）、
  `available`（`OpCatalog.Names(host)` / `GuidesFor(host)` + 宿主动态表名）、
  `did_you_mean`（编辑距离最近的 op 名）；未知字段另有 `detail.hints.did_you_mean_fields`。
  `fix` 是工具给的改法。**这些清单不许手写第二份**——字段名、类型、命名策略全部与 function schema 同源
  （`ContractFields`，指南 `{{FIELDS}}` 表也用它）。`ChatRunner.Compact` 会把 `suggestion` 压成 `fix`、
  `detail` 原样回灌给模型，所以改这里就是改模型能看到的那一轮。

---

## 三、错误码表

| code | 含义 | retryable | 模型该怎么做 |
|---|---|---|---|
| `need_confirm` | 会覆盖已有内容/公式，需用户确认 | 否（先问人） | 原样转述 `message`，得到同意后带 `confirm:true` 重提 |
| `need_fix` | `atomic` 模式下规划有 failures，整批拒绝执行 | 是 | 按 `detail.failures[]` 的 `usage` / `valid_range` / `available` / `did_you_mean` / `fix` 一轮改对后重提 |
| `invalid_args` | 参数不合法 / 枚举值非法 / 缺必填 | 是 | 按 `message` 修参数 |
| `invalid_range` | 地址越界或不合法 | 是 | `read_used_range` 重取 `dims` 后再算地址 |
| `sheet_not_found` | 表名不存在 | 是 | `list_sheets` 取准确名 |
| `cell_locked` | 工作表/区域被保护 | 否 | 提示用户解除保护 |
| `op_rejected` | 宿主拒绝该操作（合并单元格、透视源区域等） | 视情况 | 换位置重试，或改 `best_effort` |
| `file_open_in_gui` | 文件被 Excel 占用（批量模式） | 是（延迟） | 稍后重试该文件，不许跳过不报 |
| `busy` | 已有任务在跑 | 是 | 等 `retry_after_ms` 后重试 |
| `timeout` | 任务超时，**可能已部分执行** | 否 | 立即 `check_workbook`，不许假设什么都没改 |
| `unsupported` | 宿主 API 不支持 | 否 | 告知用户升级 Office |
| `backup_failed` | 快照/journal 写失败，拒绝执行 | 否 | 报告磁盘/权限问题，不许绕过 |
| `internal` | 桥内部异常 | 视情况 | 报告 `message`，附 `detail.trace_id` |
| `repeated_calls` | 同一只读工具用**完全相同的参数**调了 5 次 | 否 | 换参数（换区域/表/offset），或直接用已有结果回答 |

`warnings` 里的非错误标记：

| warning | 含义 |
|---|---|
| `undo_group_downgraded` | `UndoNotSupported` 触发，已降级为逐 op，撤销粒度变了 |
| `col_too_narrow_probable` | 列宽启发式判定不足，可能误报 |
| `truncated` | 返回数据被 `maxRows` 截断，`detail.next_offset` 可取下一页 |
| `unchecked_changes` | 真落盘过但收尾前没跑 `check_workbook`（预演不算改动） |
| `unverified_claim` | 答复声称改了，但本轮零改动也没产出文件。桥已纠正过一轮仍如此 |
| `undo_partial` | 撤销时有一部分恢复不了（格式/列宽/结构/超上限），见 `detail.skipped` |
| `undo_nothing_restorable` | journal 里有记录，但一条也恢复不了 |

---

## 四、`apply_ops` 与 ops 词表（53，ADR-024 现状）

```jsonc
{ "name": "apply_ops",
  "args": {
    "ops": [ { "op": "set_values", "address": "D2:D10", "values": [[1],[2]] } ],
    "commit_mode": "atomic",     // atomic（默认）| best_effort
    "dry_run": false,            // 默认 false：直接执行（ADR-025）；规划失败整批不落盘
    "confirm": false             // 覆盖已有内容时为 true
  } }
```

**ops 是封闭集合**（只允许写操作，读操作不许放进批里）。53 个 op 分 8 组，
字段定义与"该选哪个"的判据写在 `load_guide` 的 **13 份指南**里（Excel 8 / Word 5，按宿主分发），**schema 里只有字段名**。
ADR-034 之后目录、op 名、字段名只在 `Contracts/Tools/OpCatalog.cs` 定义一次：
提示词目录 = `GuideCatalog.Directory(host)`，`load_guide` 的 description = `GuideCatalog.ToolDescription()`，
指南正文里的 op 表与字段表 = 渲染 `{{OPS}}` / `{{FIELDS}}` 时从契约 record 反射生成。
字段组用 `nameof(OpItem.Xxx)` 强绑定，改属性名会在编译期跟着变，不会留下手写第二份。

| 组 | op | 说明 |
|---|---|---|
| 写内容 | `set_values` `set_formulas` `set_cell` `fill_range` `copy_range` `move_range` `convert_to_values` `clear` `find_replace` | `fill_range`/`copy_range`/`move_range`/`convert_to_values`/`clear` **单 op 到 20 万格**，豁免 2000 格批次上限 |
| 行列 | `insert_rows` `delete_rows` `insert_cols` `delete_cols` `set_row_height` `set_rows_hidden` `set_cols_hidden` | `at` 1-based；`height` 单位是磅 |
| 工作表 | `create_sheet` `rename_sheet` `delete_sheet` `move_sheet` `copy_sheet` `set_sheet_hidden` `protect_sheet` | `create_sheet` 必须排在本批最前；`move_sheet` 的 `position` 写 `before:表名` / `after:表名` |
| 格式 | `set_number_format` `format_range` `merge` `unmerge` `set_col_width` `freeze_panes` | `set_col_width` 是**字符宽**，`set_row_height` 是**磅** |
| 表格与筛选 | `create_table` `add_table_row` `delete_table_row` `delete_table` `sort` `remove_duplicates` `filter` `set_filter_criteria` `clear_filter` | 区域必须含表头且覆盖所有列 |
| 图表图形 | `create_chart` `edit_chart` `delete_visual` `add_sparkline` `add_shape` | `edit_chart`/`delete_visual` 的 `address` 先当对象名、再当锚点格 |
| 透视 | `create_pivot` `refresh_pivot` | 字段一律用**列名**，不用列号 |
| 数据与元信息 | `conditional_format` `clear_conditional_formats` `set_data_validation` `set_hyperlink` `set_note` `add_defined_name` `delete_defined_name` `set_page_setup` | 改之前先 `read_sheet_features` 看现状 |

### 写前对账（`expected_value` / `expected_formula`）

`set_cell` / `set_values` / `set_formulas` 可带 `expected_value`（或 `expected_formula`）：
目标格当前的值得对上才写，对不上该条 op 失败并回报"现在是 X"。
挡的是"模型读完 → 用户手改 → 模型照旧覆盖"。

### 历史（Bridge 版）词表

> **Bridge 已于 2026-11-09 退役（ADR-032）**，下面这一节是留作对照的记录，不是现状。

下面是改造前的 24 个 op，留作对照。**上表才是现状**：

| op | 参数 | undo 安全 |
|---|---|---|
| `set_values` | `address, values[][]` | ✅ |
| `set_formulas` | `address, formulas[][]` | ✅ |
| `clear` | `address, what?`（`contents`/`formats`/`all`，默认 `contents`） | ✅ |
| `format_range` | `address, format{}` | ✅ |
| `set_number_format` | `address, format`（本地化串） | ✅ |
| `set_col_width` | `columns, width`（字符宽） | ✅ |
| `merge` | `address, across?` | ✅ |
| `unmerge` | `address` | ✅ |
| `insert_rows` | `sheet, at, count`（1-based，`at` 前插入） | ✅ |
| `delete_rows` | `sheet, at, count` | ✅ |
| `insert_cols` / `delete_cols` | `sheet, at, count` | ✅ |
| `create_sheet` | `name, position?` | ✅ |
| `rename_sheet` | `sheet, name` | ✅ |
| `sort` | `address, keys[{col, order}], has_header` | ✅ |
| `filter` | `address, col, criteria` | ✅ |
| `remove_duplicates` | `address, columns[], has_header` | ✅ |
| `create_table` | `address, name, has_header` | ⚠️ 部分 |
| `conditional_format` | `address, rule{}` | ✅ |
| `pivot_style` | — | ❌ **黑名单，会清用户撤销栈** |
| `query_refresh` | — | ❌ 黑名单 |
| `slicer_style` | — | ❌ 黑名单 |
| `doc_properties` | — | ❌ 黑名单 |

`format{}` 的字段（固定，不许扩）：

```jsonc
{ "bold": true, "italic": false, "fontSize": 11, "fontColor": "#FF0000",
  "fill": "#FFFF00", "hAlign": "center", "vAlign": "middle",
  "wrapText": true, "border": { "style": "continuous", "edges": ["top","bottom"] } }
```

`dry_run` 的返回必须带：

```jsonc
{ "ok": true, "op": "apply_ops", "plan": ["将写 B2:D10 (9 格)", "将覆盖 D2:D10 的 3 个公式"],
  "detail": { "op_count": 4, "estimated_undo_records": 1, "failures": [], "available": ["E2:E10"] } }
```

`commit_mode=atomic` + `failures` 非空 → 拒绝执行，回 `need_fix`。

---

## 五、参数命名约定（全局，不遵守就是 bug）

| 规则 | 说明 |
|---|---|
| 地址 | A1 记法字符串 `address`；跨表写 `"Sheet1!B2:D10"`；省略表名 = 活动表 |
| 行列索引 | **一律 1-based**，与 Excel 一致。禁止 0-based（这类 off-by-one 是最贵的 bug） |
| 数量 | 字段名 `count`，不是 `num`/`n`/`qty` |
| 布尔 | 不加 `is_`/`has_` 前缀（`has_header` 例外，保留语义） |
| 表名 | `sheet`；集合用 `sheets[]` |
| 路径 | 绝对路径，正斜杠归一；返回时也归一 |
| 空值 | 用 `null`，不用空字符串（空串是有意义的单元格值） |
| 颜色 | `#RRGGBB` 大写下发，接受大小写输入 |

---

## 六、Excel 工具（27，ADR-024/043 · Excel-DNA + 纯 COM）

**这一节是现状。** 下面"六（历史）"那节是 Bridge/Office.js 版的清单，留作对照，不要按它写代码。

口径：CLI `officeai tools`，与 `ToolRegistry.CreateDefault().ForHost(excel)` 一致。
总数 **27**（含 `undo`，`Host=any` 与 Word 共用；ADR-043 加了外链 3 个）；清单本体由注册表生成，文档不再手抄——
`ExcelTools.Implemented` 曾手写漏掉 `undo`，诊断端点因此一直报 23。
下面这张表是 2026-11-09 补齐的 10 个。

### 新增的 10 个

| 工具 | 作用 | 判据/边界 |
|---|---|---|
| `get_workbook_context` | **一次看清整本工作簿**：所有表的名称/尺寸/**表头列名**、活动表、当前选区 | 返回**文本行**不是 JSON；表头给**每张表**（12 张/220 个列名封顶）——实测省掉 6 次 read_range；"多少行"直接用它答 |
| `load_guide` | 按需加载操作指南（12 份，`Host=any` 按宿主分发） | 正文放 `src/OfficeAI.Core/Guides/*.md`（嵌资源），`users/guides/*.md` 可覆盖；跨宿主的名字与认不出的名字一律只回 `missing`，不失败。执行体 `GuideCatalog.LoadForTool` 两个宿主共用 |
| `select_range` | 选中并滚动到目标 | 答复里说"已选中"必须有它成功；`VERIFY` 用 COM 读 `Selection.Address` 对账 |
| `find_cells` | 跨表查找 / 类型精筛 / 规模探查 | `text`/`exact` 走 Excel `Find`，`regex`/`errors` 走矩阵扫描；`where=formula\|error\|empty\|number\|text` 五类互斥精筛（可省 `query`），`stats=true` 只回各类数量、`items` 为空且不回任何单元格内容；上限 200 条 |
| `read_sheet_features` | 读条件格式/验证/名称/冻结/隐藏/图形/页面设置 | 改这些设置前必须先读 |
| `aggregate_range` | 宿主内算好只回一个数 | `sum/avg/count/counta/min/max/median/distinct/stdev`，可 `group_by_column` |
| `read_formats` | 只回"设过格式"的格 | 用于"照这个格式来"，上限 1000 格 |
| `trace_precedents` | 公式引用了谁 + 当前值 | 解析 A1 引用，`Sheet1!A1:B2` / `$A$1` 都认 |
| `trace_dependents` | 谁引用了我 | 扫全簿公式；Excel 的 `Dependents` 依赖界面状态，脚本里不可靠 |
| `export_sheet` | 单表导出 xlsx/csv | 用 `sheet.Copy()` 造新簿再另存——**不能直接 SaveAs 当前簿**，那会把用户的文件改名存走 |

### P2 新增的 3 个（ADR-043 · 外部链接）

| 工具 | 作用 | 判据/边界 |
|---|---|---|
| `read_links` | 列出 `Workbook.LinkSources(1)` 的完整路径 | 无外链回空数组，不是错误 |
| `update_links` | 从磁盘源文件刷新外链缓存值 | `source` 省略则刷全部；**Type 只能是 1**；源簿在同一 Excel 实例里开着时 Excel 会报「UpdateLink 方法无效」，如实回 `need_fix` |
| `break_links` | 断开外链，引用公式换成缓存固定值 | 不可逆：不传 `confirm=true` 只回 `need_confirm` 且一公式不动；成功后自己再读一次 `LinkSources` 对账，保存后 `xl/externalLinks/` 部件消失 |

这三个是**独立工具不是 op**：作用在整个工作簿上，没有 A1 地址，不该混进 `apply_ops` 的写批。

### 便捷写工具已补齐实现

`write_range` / `set_formula` / `clear_range` 折成一条 op 走 `apply_ops` 同一条路径（默认值、预演、覆盖确认完全一致）；
`export_pdf` 用 COM 的 `ExportAsFixedFormat(0, path)` 一行完成——比旧 Office.js 版的分片回传简单一个数量级。

### `check_workbook` 的 9 条规则（`CheckRules.Excel`）

| rule | 判定 |
|---|---|
| `formula_error` | 7 种 Excel 错误值（`#REF!` / `#VALUE!` / `#NAME?` / `#DIV/0!` / `#N/A` / `#NUM!` / `#NULL!`）；公式文本含 `#REF!` 的格子归下面 `missing_sheet_ref`，不重复报 |
| `placeholder_left` | 文本含 `待定 / 待补 / 待确认 / TBD / TODO / ??? / xxx` 一类残留 |
| `merged_in_table` | 区域落在 Table 内且存在跨到数据行的合并（表头整块横跨不算问题） |
| `inconsistent_format` | 同一列 `numberFormatLocal` 出现 >1 种（空格子不参与） |
| `inconsistent_visual_format` | 同一列可见格式（加粗 / 字号 / 填充等）不统一 |
| `col_too_narrow_probable` | 文本估算宽度 > 列宽——**只报 warning**，COM 看不到 `###`，必然有误报 |
| `missing_sheet_ref` | 公式文本含 `#REF!`（删掉被引用的表后 COM 会把 `='表'!A1` 改写成 `=#REF!A1`）；逐表扫 `Range.Formula` 矩阵 |
| `broken_defined_name` | 定义名称 `RefersTo` 含 `#REF!` **或**指向 `Workbooks.Worksheets` 里不存在的表名；工作簿级，只报一次 |
| `chart_range_off_data` | 图表 `SERIES` 公式引用的末行 < 该列 `End(xlUp)` 的数据末行（后面几行没进图里）；嵌入图表与图表工作表都扫 |

> **清单只有一份**：`CheckRules.Excel` 是唯一真源，`detail.rules` 走 `ForJson`，
> Excel 提示词与 `check_workbook` 的 description 都由 `CheckRules.Describe(excel)` 生成（ADR-043）。
> 前 6 条在 `CheckOneSheet` 的逐表循环里，后 3 条里的**工作簿级**两条单独放 `ExcelCheckExtra.cs`——
> 定义名称和图表不属于任何一张表，塞进逐表循环会把一个名称重复报 N 遍。
>
> **查修闭环（ADR-035）**：`detail.fixable` 是带 `suggest` 的 issue 条数。
> `col_too_narrow_probable` 的 warning 里 `suggest` 是一条现成的
> `set_col_width`（`sheet` / `columns` / `width`），**原样放进 `apply_ops.ops[]` 就能修**，改完再 check 一次。
> 其余 8 条需要内容或判断，不给 suggest——别编（新 3 条尤其：缺表引用/断名称要人给引用，
> 图表源要重设图表）。`col_too_narrow_probable` 只是 warning，要不要改由用户定。
>
> 下面「六（历史）」里那张 5 条规则表是 Bridge / Office.js 时代的规格，不是现状。

---

## 六（历史）、Excel 工具（30，Bridge/Office.js 版，已下线）

### 读（4）

| 工具 | 作用 | 参数 | `detail` |
|---|---|---|---|
| `list_sheets` | 列出工作表 | — | `sheets[{name, index, visible, used_range}]` |
| `read_range` | 读区域（TSV 序列化） | `sheet?, address, max_rows=500, offset=0, include_formats=false` | `tsv, rows, cols, truncated, next_offset, formats?` |
| `read_used_range` | 读已用区域摘要 | `sheet?, max_rows=500` | `dims{rows,cols}, address, tsv, truncated` |
| `get_cell_meta` | 单元格元信息 | `sheet?, address` | `{value, text, formula, number_format_local, locked, merged, has_comment}` |

### 写（3）

| 工具 | 作用 | 参数 | `detail` |
|---|---|---|---|
| `write_range` | 写值 | `sheet?, address, values[][], confirm` | `cells, overwrites[]` |
| `set_formula` | 写公式 | `sheet?, address, formulas[][], confirm` | `cells, overwrites[]` |
| `clear_range` | 清除 | `sheet?, address, what` | `cells` |

### 结构（7）

| 工具 | 参数 | `detail` |
|---|---|---|
| `insert_rows` | `sheet, at, count` | `shifted_range` |
| `delete_rows` | `sheet, at, count` | `removed` |
| `insert_cols` | `sheet, at, count` | `shifted_range` |
| `delete_cols` | `sheet, at, count` | `removed` |
| `create_sheet` | `name, position?` | `sheet` |
| `rename_sheet` | `sheet, name` | `old_name, new_name` |
| `copy_sheet` | `sheet, new_name, position?` | `sheet` |

### 格式（5）

| 工具 | 参数 | `detail` |
|---|---|---|
| `format_range` | `sheet?, address, format{}` | `cells, applied[]` |
| `set_number_format` | `sheet?, address, format` | `cells, format` |
| `set_col_width` | `sheet?, columns, width` | `columns[]` |
| `merge_cells` | `sheet?, address, across` | `merged` |
| `freeze_panes` | `sheet?, rows, cols` | `frozen`（RS 1.7） |

### 数据（4）

| 工具 | 参数 | `detail` |
|---|---|---|
| `sort_range` | `sheet?, address, keys[{col,order}], has_header` | `rows` |
| `filter_range` | `sheet?, address, col, criteria`（RS 1.9） | `visible_rows` |
| `remove_duplicates` | `sheet?, address, columns[], has_header` | `removed` |
| `find_replace` | `sheet?, find, replace, address?, match_case, whole_cell` | `replaced, cells[]` |

> `find_replace` 注意：`Range.find` 只能查，**替换是"读→改→写回"**，会清掉被改单元格的公式。命中公式单元格时返回 `need_confirm`。

### 对象（4）

| 工具 | 参数 | `detail` |
|---|---|---|
| `create_table` | `sheet?, address, name, has_header, style?` | `table_name, rows` |
| `create_pivot` | `sheet?, source, destination, rows[], cols[], values[{field,agg}]`（RS 1.8） | `pivot_name` |
| `create_chart` | `sheet?, source, chart_type, position{sheet,address}, title?` | `chart_name` |
| `conditional_format` | `sheet?, address, rule{type,operator,formula,format{}}`（RS 1.6） | `rules` |

### 交付（2）

| 工具 | 参数 | `detail` |
|---|---|---|
| `export_pdf` | `path, sheet?, area?, page_setup?` | `path, bytes, pages, elapsed_ms` |
| `check_workbook` | `sheets?, rules[]?`（默认 5 项全跑） | `issues[{code,severity,sheet,address,message,fix_suggestion}], summary{error,warning}` |

`check_workbook` 的 5 项（ADR-012）：

| code | severity | 判定 |
|---|---|---|
| `formula_error` | error | 值匹配 `#REF! #VALUE! #DIV/0! #NAME? #N/A #NUM! #NULL!` |
| `placeholder_left` | error | 文本含 `{{...}}` |
| `merged_in_table` | error | 区域落在 Table 内且存在合并单元格 |
| `inconsistent_format` | warning | 同列 `numberFormatLocal` 出现 >1 种 |
| `col_too_narrow` | warning | `len(text) * charwidth > column.width`（启发式，允许误报） |

### 批（1）

`apply_ops` —— 见第四节。

---

## 七、Word 工具（8，ADR-028/034/035/036/038/039/040/041/042 · 纯 COM 加载项）

> **这一节是现状**（2026-11-10 校准）。宿主是 `IDTExtensibility2` + CTP + WebView2 的 COM 加载项，
> 数据通道是 `Microsoft.Office.Interop.Word` + `dynamic`，**不是** Office.js 任务窗格。
> 数字来源：`WordTools.Registry.ForHost("word")` = 8 工具（ADR-034 起 `load_guide` 也是 `Host=any`）、`OpCatalog.Word` = **29 op**
> （`restore_block` / `delete_comment` 是撤销专用，模型可见 **27** 个）、`CheckRules.Word` = 11 条。
> 真机判据：`verify_word_ops.py` **358 项**、`verify_word_chat.py` **10 项**、`verify_word_addin.py` **17 项**，
> 全部用 COM 独立读回对账；步数基线 `measure_steps_word.py` = **3 步**（ADR-040 实测 3~4 步，多的一轮是 `load_guide`）。
> 旧的 Office.js 版（`verify_word.py 29 项`、API 版本支持矩阵）已随 ADR-032 退役，
> 只留在 ADR 与对标文档里作历史记录。

### 工具（8）

| 工具 | 作用 | 要点 |
|---|---|---|
| `read_document` | 段落块列表（1-based 索引 / 样式 / 80 字预览）、统计、表格尺寸、选区 | 索引空间 = COM 的 `Document.Paragraphs`；表格单元格里的段落也在列表里 |
| `read_blocks` | 按 `paragraphs[]` 或 `from` + `to` 读全文 | `max_chars` 预算；改写前必读，preview 是截断的 |
| `word_probe` | **现场诊断**：Word 版本、是否开着文档、目录 / 批注 / 域 / 节是否可用、段落数、`comment_count` / `revision_count` / `track_revisions` | 纯 COM 没有 API 版本矩阵；契约 description 与实现同口径（ADR-041 补的三个字段） |
| `list_comments` | 读批注：`index` / 内容 / 作者 / 被批注原文 / `done` / `is_reply` / `reply_to` | `index` 是 1-based 顶层集合序号，增删会重排；`done` 是线程级（ADR-041） |
| `word_apply_ops` | 写批：29 个 op（模型可见 27）+ 批次参数 `track_changes` | `dry_run` 默认 false；规划与真实执行同一份 plan；覆盖非空先 `need_confirm`；按行列坐标的表格编辑只支持规整表；按节定位的 op 用 1-based `section`；`track_changes=true` 整批落成修订、开关结束后恢复 |
| `check_document` | 体检：11 条规则 | 改完收尾前必跑；`issues[].suggest` 可直接进 `ops[]`（ADR-035/038）；查编号要给足 `max_paragraphs` |
| `undo` | 撤销一次写批（`Host=any`，Excel 共用） | 不给 `task_id` 就撤最近一次；传写工具 `detail.journal` 原值也行（`Journal.NormalizeTaskId` 去掉 `:N` 后缀）；默认预览，`confirm=true` 才真撤 |
| `load_guide` | 按需取 5 份 Word 指南（`word_writing` / `word_formatting` / `word_structure` / `word_page` / `word_review`） | 与 Excel 共用执行体；Excel 的 8 份在 Word 里读不到，反过来也一样 |

**Word 的 5 份指南**（`src/OfficeAI.Core/Guides/word_*.md`）：改正文与结构性 op 次序 / 样式字体与两种对象字段 /
表格（新建 + 编辑已有表）、目录与刷新、书签 / 页眉页脚、页面设置与分节 / 批注回复与解决、修订、
体检 11 条规则、撤销边界。每份末尾的 op 表与字段速查表由契约生成。

### 写批的 29 个 op（`OpCatalog.Word`，模型可见 27）

| op | 目标 | 要点 |
|---|---|---|
| `set_paragraph_text` | 单段 | 覆盖有内容段落需 `confirm`；`text` 必填（清空传空串） |
| `replace_text` | 逐段 | `find` / `replace` / `match_case`；零命中不报失败 |
| `set_style` | 多段 | `style_built_in` 用英文内置名白名单；中文样式名走 `style` |
| `set_font` | 多段 | `{bold, italic, underline, size, name, color}` |
| `set_paragraph_format` | 多段 | `{alignment, space_before, space_after, line_spacing, left_indent, first_line_indent}` |
| `insert_paragraph` | — | `at` 1-based；**结构性**，必须本批最后一条 |
| `delete_paragraphs` | — | `from` + `to`（不是 `paragraphs` 数组），单次 ≤50 段，倒序执行 |
| `insert_table` | — | 插在文末，`rows`×`columns`，`values` 形状必须对齐；结构性。**文末已有表时自动补一个表间分隔段落**（ADR-044）：判据是 `Content.End - Tables(last).Range.End < 2`，表格后本来有正文时不追加；连续插多张表各自独立 |
| `delete_table_column` | 已有表 | `table` / `column` 1-based，`count` 连续删几列；只删空列安全，有内容需 `confirm`；结构性，倒序删；混合宽度的表在规划阶段被拒 |
| `insert_table_row` | 已有表 | `table` / `row` 1-based，`count` 连续插几行；`row=行数+1` 插末尾；结构性 |
| `delete_table_row` | 已有表 | `table` / `row` / `count`；只删空行安全，有内容需 `confirm`；不能把整张表删光；结构性，倒序删 |
| `insert_table_column` | 已有表 | `table` / `column` / `count`；`column=列数+1` 插末尾；结构性 |
| `merge_table_cells` | 已有表 | `row,column → to_row,to_column` 矩形合成一格，**内容是拼接不是覆盖**；单格矩形会被拒；结构性 |
| `split_table_cell` | 已有表 | 把一个格子拆成 `rows`×`columns`（各 1..10）；拆完表不再规整；结构性 |
| `set_table_cell_format` | 已有表 | 给矩形区域设 `cell_format` 对象：底色 / 字体 / 垂直对齐 / 段落对齐；非结构性，可与别的 op 同批 |
| `set_table_style` | 已有表 | `table_style` 用本地化样式名或别名 `table_grid`；英文 `Table Grid` 中文 Word 不认，规划阶段会拒并给可用清单 |
| `insert_toc` | — | `TablesOfContents.Add`；结构性，须最后一条。**插完当场生成标题条目**（真机 3 标题 → 3 条 / 5→8 段），别再说"空目录"（ADR-038） |
| `update_fields` | — | 零参数；逐个 `TOC.Update()` → 主文域 → 页眉页脚域。标题改动后用；`doc.Fields.Update()` 刷不动目录。结构性，须最后一条 |
| `insert_bookmark` | 单段 | `bookmark_name` + `paragraph`（1-based）；同名会被拒（COM 会静默覆盖），插入后读回范围文本对账 |
| `set_header_footer` | 某节的页眉/页脚 | `section` 1-based（默认 1）、`target` header/footer、`kind` primary/first/even、`text` 可含 `{PAGE}` / `{NUMPAGES}`（落成真域）。第 2 节起自动断开 `LinkToPrevious`；`link_to_previous=true` 表示沿用前一节且不能带文字；覆盖已有内容需 `confirm` |
| `set_page_setup` | 某节 / 所有节 | `page_setup` 对象：四个页边距**单位厘米**（0..30）、`orientation` portrait/landscape、`paper_size` a4/a3/letter、两个文档级开关。不给 `section` 就是所有节；一律走 `Sections(i).PageSetup` |
| `insert_section_break` | — | `at` 1-based（插到该段之前，不传插文末）、`break_type` next_page/continuous/even_page/odd_page；节数与段数各 +1，**结构性**，一批一条且必须最后一条 |
| `add_comment` | 多段 | 整段范围挂批注；COM 没有稳定 Id，撤销记录里回填的是 `comment_index`（1-based，会重排） |
| `reply_comment` | 批注线程 | `comment_index` + `text`；回复进顶层集合让后续序号 +1，**结构性**，须本批最后一条 |
| `resolve_comment` | 批注线程 | `comment_index` + `done`（省略 = true）；`Done` 是线程级，改一条整条线程一起翻 |
| `accept_changes` | 全文修订 | `Revisions.AcceptAll()`；影响全文且不可逆，需 `confirm`；**结构性**，须本批最后一条 |
| `reject_changes` | 全文修订 | `Revisions.RejectAll()`；同上，需 `confirm`；**结构性**，须本批最后一条 |
| `restore_block` | 单段 | **撤销专用**，模型不直接调：一次恢复正文 + 样式 + 字体 + 段落格式 |
| `delete_comment` | — | **撤销专用**，按 `comment_index` 精确删除；带回复的主批注用 `DeleteRecursively()` |

**批注与修订的边界（ADR-041）**：批注按 `comment_index`（1-based 顶层 `Comments` 集合顺序，
与 `list_comments` 的 `index` 同源）寻址，越界在规划阶段用 COM 真值拒并在
`valid_range.comment_index` 给出当前条数。`reply_comment` 会插进集合，所以它是结构性 op；
`accept_changes` / `reject_changes` 影响全文，也是结构性 op、且需 `confirm`。
用户要「按修订模式改」时给 `word_apply_ops` 传 **`track_changes: true`**：整批以修订落下、
`undo_records=0`，开关在 `finally` 恢复文档原值；同批不许再提交 accept/reject（Preflight 会拦）。
track 批次不能 `undo`，去留由之后单独提交的 accept/reject 决定。

**表格结构 op 的边界（ADR-039）**：按 `table` + `row` / `column` 坐标编辑已有表的 8 个 op
（含 `delete_table_column`）一律要求**规整表**——`Table.Range.Cells.Count == Rows.Count × Columns.Count`。
合并或拆分过的表在**规划阶段**被拒，不会写坏。理由是真机 COM 实测：合并后这一行的坐标会被重排
（`Cell(1,2)` 读回来的是原来的第 3 格），且 `Columns.Add` / `Columns(n).Delete()` 在混合宽度表上直接抛异常。
其中 5 个增删/合并/拆分 op 是结构性 op（一批一条、必须最后一条）；
`set_table_cell_format` / `set_table_style` 不是，可与别的 op 同批。

**四条 COM 段落语义**（真机试出来的，见 ADR-029）：`Paragraphs.Add()` 会**覆盖最后一段**，
所以插段用 `InsertBefore(text + "\r")` / 末尾 `InsertParagraphAfter()`；结构性 op 会挪动后面所有索引，
因此必须本批最后一条、一批只能有一条。

**页眉/页面设置/分节的边界（ADR-040）**：`section` 一律 1-based、按批前状态解释。
真机探测过的四条硬事实：新节页眉默认链接到前一节（工具自动断开，否则第 1 节会被一起改）；
`Application.CentimetersToPoints` 在这台机器上报 `0x80004005`，换算用 `72/2.54`；
多节时 `doc.PageSetup` 读回 `9999999`（未定义），必须按 `Sections(i).PageSetup` 走；
改 `Orientation` 会旋转四个页边距，所以实现固定「方向/纸型 → 边距」的顺序，不按 JSON 键顺序遍历。
分节符让段数 +1，插完必须重新 `read_document` 拿新索引。

**撤销边界**：正文 / 样式 / 字体 / 段落格式可撤；改动过段落结构的任务整批不撤并如实说明
（"请用 Word 自己的 Ctrl+Z 退回去"）——按旧索引回放会把内容写到错段落上（ADR-030）。
页眉页脚、页面设置、分节也不进 journal，同样撤不了。

### `check_document` 的 11 条规则（`CheckRules.Word`）

| rule | 判据 |
|---|---|
| `placeholder_left` | 残留占位文字（`待补充` / `请填写` / `TODO` / `TBD` / `×××` / `【】`） |
| `heading_level_skip` | 标题层级跳级（Heading1 之后直接 Heading3） |
| `empty_paragraph_streak` | 连续 ≥3 个空段落 |
| `font_size_variety` | 正文出现过多字号种类 |
| `table_too_wide` | 表格列数过多（A4 纵向装不下） |
| `table_col_blank` | 表头以下整列空白 |
| `table_sparse` | 空格子占比过高 |
| `heading_number_level_mismatch` | 编号层次 ≠ 标题样式层次 |
| `heading_number_dup` | 同级重号 |
| `heading_number_gap` | 同级断号 |
| `toc_stale` | 目录条目数 / 文本与标题对不上（标题改过没刷新）；suggest = `{"op":"update_fields"}` |

> **查修闭环（ADR-035）**：`issues[]` 里带 `suggest` 的条目，那条 `suggest` 就是能**原样放进
> `word_apply_ops.ops[]`** 的 op（由契约 record 序列化，字段名与工具 schema 同源）；
> `detail.fixable` 是这类条目的条数，`detail.rules` 由 `CheckRules.For(host)` 生成。
> 规则→修复 op 登记在 `OpCatalog.Fixes`：`empty_paragraph_streak`→`delete_paragraphs`、
> `heading_number_level_mismatch`→`set_style`（候选，先问人）、
> 三条表格规则→`delete_table_column`。没有 `suggest` 的规则要内容或判断，不许编。
> `truncated=true` / `next_offset` 表示只扫了前 N 段，"没断号"不能当结论。
> 三条保守决定：目录条目 / 表格里的段落一律不参与编号判定；单级数字只有标题样式才算编号；换章即重置序列。

---

## 八、PPT 工具（8，P1 阶段）

`read_slides()` / `add_slide(layout)` / `set_text(slide, shape, text)` / `add_table(slide, rows, cols, data[][])` / `add_image(slide, path, position{})` / `set_layout(slide, layout)` / `apply_theme(theme_path)` / `check_deck(rules[]?)`

**范围约束（ADR 未列但已定）**：`set_layout` 与 `apply_theme` 是母版泥潭，M7 先只做前 6 个里的 4 个（`read_slides` / `set_text` / `add_table` / `add_image`）+ `merge_template`，`set_layout`/`apply_theme` 视需要再做。
