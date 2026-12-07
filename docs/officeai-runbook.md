# OfficeAI · Runbook（怎么起 / 怎么测 / 怎么修）

> **读者是 AI（下一次会话的我），不是人。** 这里只写"动作 + 可观察结果"，原理在 `officeai-adr.md`。
> 改动前必读顺序：`officeai-adr.md` → `officeai-tools.md` → 本文。
> **技术栈（ADR-024 之后）**：Excel = Excel-DNA `.xll`（net472，纯 COM）；Word = COM 加载项
> （net472，`IDTExtensibility2` + CTP + WebView2）；两者共用 `OfficeAI.Core`。
> CLI/MCP = `officeai.exe`（net472）。测试项目 = net10。
> **Bridge / Office.js / 绿色包 / 侧载 已全部退役（ADR-032）**，别再按旧写法找它们。

---

## 一、一次准备

```bat
cd <仓库根>
dotnet restore
dotnet build -c Debug            :: 首次编译即确认 SDK 与 TFM 正常
```

| 宿主 | 一次性准备 | 要管理员吗 |
|---|---|---|
| Excel | 不用。`%APPDATA%\Microsoft\Excel\XLSTART\OfficeAI.xlam` 里调 `RegisterXLL` 指向 `bin\Debug\net472\...-AddIn64.xll` | **不要** |
| Word | 跑一次 `src\OfficeAI.WordAddIn\install.ps1` | **要一次**（ADR-027：HKCU 注册实测走不通） |

## 二、日常启动

| 场景 | 动作 |
|---|---|
| 用 | 直接开 Excel / Word，功能区点 OfficeAI |
| 改完代码 | **关掉宿主再重开**——xll / dll 被进程锁着，`dotnet build` 会报 MSB3026 |
| 只想看工具清单 | `officeai tools`（不连 Excel，本地生成 schema） |

`users\` 是全部个人数据（`model.env` 含 key、`chats\` + `chat-index.json`（对话按文档存，ADR-048）、`attachments\`、`journal-*.jsonl`）；
`logs\` 是证据（`excel-addin-probe.jsonl` / `word-addin-probe.jsonl` / `core-*.log`）。
**根目录靠 `RootMarker` 认**：`portable` 文件 / `OfficeAI.slnx` / 老布局的 `addin\` 任一存在即可，别删。

## 三、改动必须过的门（不过不许说 done）

```bat
check.bat        :: 等价于下面四步
dotnet build -c Debug -warnaserror
dotnet test
node tools\devtools\test-render.mjs
dotnet format --verify-no-changes
```

四条硬约束：

1. **`-warnaserror`**：编译器警告当错误处理，这是 .NET 版的 `mypy --strict`；
2. **契约类型单一事实源**：所有工具入参/返回值定义在 `src\OfficeAI.Contracts`，JSON schema 从 `record` 生成，**不许手写第二份**；
3. **测试要测活的那份**：C# 测试指向 **Core**（加载项真正跑的），自证法——改一下 Core 的数字，`dotnet test` 必须变红。
   测死的代码比没测试更糟（ADR-026 / ADR-032 各栽过一次）；
4. 涉及**宿主真实行为**的改动（COM 语义、错误码、覆盖确认），四门之外必须跑第四节的真机脚本。

> 判据：**能在纯逻辑层算出来的，绝不留给人点**；只有 Office 自己的行为才值得开一次真机。

## 四、跑到"我看见结果"（真机验收）

| 脚本 | 验什么 | 什么时候跑 | 花钱 |
|---|---|---|---|
| `python tools\devtools\verify_excel_ops.py` | **Excel 105 条**：工具 / CLI / MCP 全链路（含覆盖确认、9 条 check 规则与查修闭环、外链三工具 COM 对账、`find_cells` where/stats、失败详情、§20 回滚 7 条、§21 WebMessage 注入 9 条：注入 → 落盘读回 / `attach_remove` 真删 / §22 换侧 6 条：左/右真挪 + 读回 + 偏好复位） | 动 Excel 侧工具或端点 | 否 |
| `python tools\devtools\verify_excel_addin.py` | 面板本身：CTP + WebView2 + WebMessage + 读选区 | 动 PaneControl / 页面 | 否 |
| `python tools\devtools\verify_word_addin.py` | Word 面板（**17 项**：CTP / WebView2 / 页面 / 停靠握手 / Ribbon「打开面板」/ UIA 点收起再点开） | 动 WordPane / WordAddIn 的 Ribbon / 页面 | 否 |
| `python probe\excel-com\out\probe_chat_docs.py` | 对话按工作簿分开（**9 条**，ADR-048）：两簿两 chatId / 两 jsonl 互不串 / 回 A 只长 A | 动 `ConversationStore` / 面板历史 / `ChatTurn` | 是（两条 chat） |
| `python tools\devtools\verify_word_ops.py` | **Word 358 项**：写批 29 op（含编辑已有表、页眉/页面设置/分节、批注回复与解决、修订）+ 体检 11 规则 + 查修闭环（含目录刷新/书签）+ 撤销 + 宿主撤销单元（一次 `doc.Undo()` 全退）+ 文末已有表时新表独立（ADR-044）+ `read_document` 按类别读六类（ADR-046，跨 story 域 / 预算翻页 / 默认体积不涨）+ 页码类域 `result_unreliable` 标记（ADR-047）+ 失败详情 + chip 数据源（§21）+ 编辑队列（§22）+ 修订（§23）+ **回滚（§24 19 条：回退点 / 指纹护栏 / 退完作废 / 同长度替换）+ WebMessage 注入（§25 15 条：真通道 → 落盘读回 / `attach_remove` 真删 / `queue_*` 与 GET /queue 对账）+ **修订列表上限（§23c 6 条：200 条全给 / 15s 预算 / Items(1) 对齐 / 多时不报段号）+ 队列余下三条消息（§25c 11 条：update 不动原文 / 空白与幽灵 qid 被拒 / remove 真删隐藏书签 / goto 落在本篇书签内）+ 合并发送（§25d 5 条：队列清空 / 书签全删 / 历史 meta 留痕）+ 换侧（§26 6 条：左/右真挪 + 读回 + `restrict` 落日志 + 偏好复位）**，全部独立读回对账 | 动 WordOps / WordCheck / WordSectionRead / WordTools / WordPane | 否 |
| `python tools\devtools\verify_pane_chrome.py` | **面板标题栏 / Ribbon 图标 22 项**（两宿主各 11）：Office 那行 `OfficeAI ⌄ ✕` 的 `WS_VISIBLE` 为 0、工作区顶 == 标题栏顶（空白被补掉）、日志最后一态是 `covered`/`already`、Ribbon 按钮矩形里品牌色像素 ≥ 200 | 动 `PaneChrome` / `BrandIcon` / 两个 Pane 控件 / Ribbon XML | 否 |
| `python tools\devtools\verify_pane_startup.py` | **启动行为 16 项**（两宿主各 8，ADR-064）：出厂状态起宿主 → 外部枚举"没有可见 CTP 帧"、日志 `ctp_created.visible=false`；UIA 真点 Ribbon「打开面板」→ 帧出现 + `webview2_ready`/`page_ready`；`pane_auto_open` 写盘往返并保留 `side` | 动 `CreatePane` / `PaneSupport` 的布局偏好 / ⋯ 菜单 | 否 |
| `python tools\devtools\verify_word_chat.py` | Word 一句话驱动（10 项） | 动提示词 / ChatRunner | 是 |
| `python tools\devtools\measure_steps.py -n 3` | Excel 一句话几步：**主路径 4 步**，含查修补充轮 4~6 步（只比主路径，见 ADR-045） | 改提示词或写工具 | 是 |
| `python tools\devtools\measure_steps_word.py -n 2` | Word 一句话几步（基线 3） | 同上 | 是 |
| `officeai eval` | **19 条评测**：意图 → 它选的工具/op 对不对 | 改提示词 | 是 |

**面板没出现？** ADR-064 之后**默认不弹**（`users/pane-layout.json` 缺 `auto_open` 键即为关）。
点 Ribbon「开始 → OfficeAI → 打开面板」；想每次打开 Office 都自动弹，就在面板 ⋯ 菜单里勾
「打开 Office 时自动显示面板」，或把 `auto_open` 写成 `true`。

**验收铁律：每条判据都用 COM 独立读回对账。工具自称成功不算数。**
脚本都会自己起宿主、自己清场；跑之前先确认没有你正在编辑的 Excel / Word 开着。

日志：`logs\excel-addin-probe.jsonl` / `logs\word-addin-probe.jsonl`（JSONL，一行一个事件）、
`logs\core-*.log`（模型与工具耗时、评测判定）。

## 五、手工验收清单（每次涉及写操作都要跑）

自动脚本已经覆盖绝大部分（第四节），这一段是**人手点一遍**的补充——用来确认"用户视角"没坏。

| 验什么 | 怎么验 | 通过标准 |
|---|---|---|
| 直接执行（默认） | `officeai ops '[{"op":"set_cell","address":"B2","value":1}]'` | COM 读回就是新值；`detail.dry_run=false` |
| 只看不改 | 同一条加 `"dry_run":true` | 值不变，`detail` 里能看到规划结果 |
| 覆盖保护 | 往**有内容**的格子写 | 先回 `need_confirm`；确认后才改（ADR-025 之后这层仍在工具内部） |
| 撤销 | 写一格 → `officeai call undo '{"confirm":true}'` | COM 读回原值；`detail.task_id` 与写批的 `journal` 对得上 |
| 体检生效 | 造一个 `#REF!` 单元格 | `check_workbook` 命中 `formula_errors`；模型不许说"弄好了" |
| Word 结构性 op | 插一段再改"第 2 段" | 改的是插完之后的第 2 段（索引即时生效），不是旧的 |

## 六、故障速查（症状 → 处置）

| 症状 | 原因 | 处置 |
|---|---|---|
| `dotnet build` 报 `MSB3026/MSB3027 ... 被 Microsoft Excel / WINWORD 锁定` | 加载项把 `OfficeAI.Core.dll` 加载进宿主进程了 | 关掉 **你自己** 的那个 Excel / Word 再 build。**不要** `taskkill` 用户的工作簿——可能没保存，先问一句。独立 COM 探测脚本用 `DispatchEx` + `Visible=True` 也会留 `/Automation -Embedding` 隐藏 WINWORD，同样会锁 dll（ADR-038 真撞过两个） |
| 目录插了但标题改完条目没变 | `doc.Fields.Update()` 不包含 `TablesOfContents`，返回 0 也不代表刷过 | 用 `word_apply_ops` 的 `update_fields`（工具内部逐个 `TOC.Update()`）；`check_document` 的 `toc_stale` 会给可直接提交的 suggest |
| 验收脚本报"面板还没建好" | 脚本读的是**整个日志的最后若干行**，会看到上一次跑留下的 `ctp_created`，于是提前开跑 | 已修：先记字节游标、只认本次运行（`verify_word_ops.py` / `verify_word_chat.py`）。再出现就确认 Word 是不是 60 秒内都没建出面板 |
| `/tools` 回 401 | 上一个 Excel 没退干净：旧进程还占着 18766，新进程 bind 失败却把新 token 写进了 `bridge.json` | `taskkill /IM EXCEL.EXE /F` + 删 `users\bridge.json`，再跑一次（验收脚本会自己重建） |
| Word 里「加载项」显示已启用，但一条日志都没有 | Word 是原生宿主：`AppContext.BaseDirectory` 指向 WINWORD 目录，根目录找不到 → 日志写进"我的文档"还被吞 | 已在 `WordAddIn` 静态构造里用 `RootMarker` 修掉；再出现就查根目录还有没有 `portable` / `OfficeAI.slnx` |
| 打开另一个工作簿还能看到上次的对话 | 老版本按**宿主**存（Excel 一份、Word 一份），不绑文档 | ADR-048 已改成按**文档**存：`chats\<chatId>.jsonl` + `chat-index.json`。`HistoryFor(host)` 已删，别再按宿主存回去 |
| 换工作簿后面板还是旧内容 | Excel 侧没 interop，订阅不了 `WorkbookActivate` | 已知边界：关开面板或发下一条消息即按当前文档取；要自动重绘得加事件/推送（ADR-048 反转条件） |
| 面板打开但内容是空白/404 | `web\` 资产没进 `bin`（csproj 里 `CopyToOutputDirectory=PreserveNewest` 自动拷） | `dotnet build` 后确认 `bin\Debug\net472\web\app.html` 存在、时间戳是这次 |
| 页面改了但宿主里没变 | WebView2 缓存了旧文件（静态文件必须 `no-store`） | 关宿主重开；或确认 `render.js`/`app.js` 的 `Cache-Control` 头 |
| `unsupported`：这个宿主还没实现 XX | 工具名 / op 名写错，或该能力尚未在 COM 侧实现 | 看错误信封里的「当前支持」清单（由 `ForHost` / `OpCatalog.Names(host)` 生成，不会漏工具）；照实告诉用户，**不要**换个说法糊过去（模型会反复重试到预算耗尽） |
| 撤销回"结构性改动整批不撤" | 插段/删段/插表改变了后面所有段落索引 | 如实说"请用 Office 自己的 Ctrl+Z"；按旧索引硬撤会把内容写到错段落 |
| `0x800A03EC`（1004） | Excel 拒绝操作（地址非法/保护/合并单元格） | 转 `op_rejected` 并附原 HRESULT；不要吞异常 |
| `0x8001010A`（RPC_E_SERVERCALL_RETRYLATER） | 宿主正忙/有模态对话框 | 重试 3 次间隔递增；仍失败回 `busy` 类错误 |
| `measure_steps.py` 之后 `/chat` 卡「Excel 主线程 60 秒没响应」、回 `steps=None`，或下一次 build 又报 MSB3026 | 脚本结尾 `xl.Quit()` 常留下一个 `/automation -Embedding` 的**隐藏** Excel，占着 18766 与 net472 的 dll；**下一轮 `ensure_excel()` 的 `ping_ok()` 为真会复用它**（日志显示「加载项已就绪，复用当前 Excel」），读请求能过、写请求与 `/chat` 卡 60 秒假失败。ADR-045 一轮里三种表现都撞过 | `Get-CimInstance Win32_Process -Filter "Name = 'EXCEL.EXE'"` 看命令行，确认是无窗口、无工作簿的自动化实例后 `Stop-Process -Id <pid> -Force`，**再 build / 再测**。别把用户正在编辑的窗口一起杀掉；真机前后各查一次进程 |
| `RPC_E_WRONG_THREAD` | 在 WebMessage 回调里 `Task.Run` 包了 COM | 回调本来就在主线程，别包；跨线程只走 `ExcelThread` / `WordThread` |
| `HasFormula`/`NumberFormatLocal` 读出 `null` | 混合区域返回 `Null` 而不是 `False`，`Convert.ToBoolean` 会抛 | 先判 `DBNull`/`null` 再转 |
| 中文乱码 / 列错位 | TSV 编码或转义错 | UTF-8 无 BOM；`\t`→`\\t`、`\n`→`\\n` |
| 测试全绿但真机行为没变 | 改的是死代码，或测试指向了副本 | 自证：改一下 Core 的数字，`dotnet test` 必须变红（ADR-026） |
| Python 脚本报 `ConnectionRefused` | 宿主没开，或加载项没加载 | 先看 `officeai ping`；`netstat -ano \| findstr 18766`（Word 是 18767） |

**清状态（什么时候要清什么）**

| 清了什么 | 什么时候清 | 后果 |
|---|---|---|
| `users\bridge.json` / `users\word-bridge.json` | 401、端口对不上 | 加载项下次启动重新生成，脚本会重建 |
| `users\journal\*.jsonl` | 撤销记录脏了 | 历史撤销能力丢失（不可恢复） |
| 面板 ⋯ →「清空对话」 | 想清空**当前文档**的对话记忆 | 只删当前文档那条会话并摘映射；旧 `chat-history*.json.migrated` 与 `chats\unbound-*.jsonl` 不会被碰 |
| `bin\` `obj\` | 编译出莫名其妙的类型错误 | 重新 restore + build |
| Word 的注册表项 | 换目录 / 重装后加载项"在列表里但连不上" | 重跑 `install.ps1`；`uninstall.ps1` 是它的逆操作 |
| `logs\` | 排查完清理 | 无（但证据没了） |

## 七、最小复现约定

每个 bug 修完，必须在 `tests\OfficeAI.Tests\` 留一个测试：

- 能 `dotnet test --filter "FullyQualifiedName~Repro_<issue>"` 单独跑；
- **修之前必须失败，修之后必须通过**（顺序不能反，否则不知道修没修对）；
- 能用断言就别打日志；涉及宿主真实行为、无法单测的，在 `tools\devtools\` 留一个能自己起宿主的验收脚本（照 `verify_word_ops.py` 的写法：**用 COM 独立读回对账**）。

## 八、我每次改动的固定动作

1. 读三份文档（本文在最后，防遗漏）；
2. **先写失败的复现**（或先确认现有测试仍绿）；
3. 改代码，只改必要范围；
4. `check.bat` **四道门**全绿；
5. 涉及宿主行为的，跑第四节对应的真机脚本（Excel / Word 各一套）；
6. 确认这次改动**有一条判据能红**（新行为真的发生了、旧闸门没拆过头），没有判据就等于没改。

**第 6 步不做，等于下次会话从零开始——这是这个项目最大的维护风险，不是语言选择。**

## 九、运行与运维细节

### 9.1 加载项怎么被加载

| 宿主 | 机制 | 改动生效条件 |
|---|---|---|
| Excel | `%APPDATA%\Microsoft\Excel\XLSTART\OfficeAI.xlam` → `Application.RegisterXLL("...-AddIn64.xll")` | 重开 Excel |
| Word | HKLM 两个 CLSID（加载项 + 面板控件）+ HKCU `Word\Addins`（LoadBehavior=3），`CodeBase` 指 `bin\Debug\net472` | 重开 Word；**换目录要重跑 `install.ps1`** |

Word 那条**要一次管理员**：ADR-027 实测 `HKCU\Software\Classes` 只能让系统找到 `InprocServer32`，
但 mscoree 不从 HKCU 读 `Assembly`/`CodeBase`（错误码永远是 `0x80070002`）。
Excel 没有这个问题，因为 `.xll` 是它自己的免注册格式。

### 9.2 改前端后的判据

`web\` 由 csproj 的 `Content` 自动拷进 `bin\Debug\net472\web\`，**不用手工 xcopy**。
但"构建跑过了"不等于"宿主里生效了"，判据只能是**内容**：

```bat
findstr /c:"这次新加的字符串" src\OfficeAI.ExcelAddIn\bin\Debug\net472\web\app.js
```

在就说明拷贝对了；宿主里还看不到，才是缓存/没重开的问题。

### 9.3 端点与 token

两个宿主各起一个只认回环的极简 HTTP 服务（`Core/Http/LocalEndpoint`）：

| 宿主 | 端口 | token 文件 | 额外端点 |
|---|---|---|---|
| Excel | 18766 | `users\bridge.json` | `POST /goto`、`GET /skills`、`POST /chat`、`GET /rollbacks`、`POST /rollback`、`POST /pane` |
| Word | 18767 | `users\word-bridge.json` | `POST /chat`、`GET /selection`、`GET/POST /queue`、`GET/POST /revisions`、`GET /rollbacks`、`POST /rollback`、`POST /pane` |

**文件名保留 `bridge.json` 是刻意的**（ADR-031）：CLI 与所有验收脚本都读它，改名是破坏性变更且无收益。
页面 ↔ 加载项**不走这个端口**（走 WebView2 `WebMessage`），它只在验收与 CLI/MCP 时被碰。

---

## 十、对外接口：命令行与 MCP（ADR-024 之后，2026-11-09）

加载项启动时会在 **127.0.0.1:18766**（Word 是 **18767**）起一个只认回环的极简 HTTP 服务，
端口和 token 写在 `users\bridge.json` / `users\word-bridge.json`（加载项生成，不用手配）。
两个宿主可以同时开——端口不同，互不抢。

为什么不是 `HttpListener`：Windows 上 http.sys 要 URL 保留（管理员配 `urlacl`），
普通用户第一次监听必 `0x80070005`。裸 `TcpListener` 没有这个要求，请求又只有三个端点。

| 端点 | 说明 |
|---|---|
| `GET /ping` | 加载项在不在。不带 token 只回 `{ok,app,port}`，带 token 才回工作簿名 |
| `GET /tools` | 工具清单（OpenAI function schema 形状） |
| `POST /tool` | `{"name":"read_range","args":{...}}` → 回工具信封原样 |
| `POST /goto` | `{"address":"汇总!B2:D9"}` → 跳过去并选中。窗格里点位置链接走的就是这条路 |
| `POST /chat` | `{"message":"..."}` → 跑一次完整对话，回 `steps / tool_calls / model_ms / tool_ms / cache_*`。**和窗格走同一个 `RunChatCoreAsync`**，专门给"量步数"用 |
| `GET /rollbacks` | 读当前文档会话在盘上的回退点（ADR-054），只读、token 保护 |
| `POST /rollback` | `{"turn":0}` 真退一整轮；`{"turn":0,"prepare":true,"ids":[...],"units":1}` 是**真机验收夹具**（面板不在场时造点，等价于 chat 收尾那一刻）。产品路径永远是 `PostChat` 的 `RememberRollback`，两者落到同一个 `RollbackStore` |
| `POST /pane` | 把请求体交给页面执行 `window.chrome.webview.postMessage(...)`，经 `OnWebMessage` 走**真实** WebMessage 通道（不复制分支实现）；只回「派发了没」，结果由脚本独立读回。缺 `type` 会被拒 |

**撤销**：`POST /tool {"name":"undo","args":{"confirm":true}}`（不给 `task_id` 就是最近一次写批）。
预览传 `confirm=false`，走 `dry_run`，一个字不改。两侧各有 4 条真机判据。

### 10.1 命令行（`src\OfficeAI.Cli` → `officeai.exe`）

```
officeai ping                       # 加载项在不在、当前工作簿
officeai tools [--json]             # 工具清单（本地生成，不用 Excel 在跑）
officeai read A1:D10 --sheet 汇总    # 读一块
officeai call read_range {"address":"A1:D10"}
officeai ops '[{"op":"set_cell","address":"B2","value":1}]'   # 默认直接执行（ADR-025）；加 dry_run:true 才只预演
officeai goto "汇总!B2:D9"          # 跳过去并选中
officeai eval [-v] [集]             # 跑评测集（意图→ops 对不对），不需要 Excel，但会花钱
officeai mcp                        # MCP server（stdio）
```

退出码：`0` 成功 / `1` 参数错 / `2` 连不上加载项 / `3` 工具执行失败。
**连不上和工具失败必须分开**，否则脚本没法判断"该重试还是该改参数"。

### 10.2 MCP（Claude Code / Cursor / Claude Desktop）

```json
{ "mcpServers": { "officeai": { "command": "E://WorkBuddy//officeai//src//OfficeAI.Cli//bin//Debug//net472//officeai.exe" } } }
```

只实现 `initialize` / `tools/list` / `tools/call` / `ping` 四个方法，其余回 `-32601`。
**stdout 只能有 JSON**，任何调试输出走 stderr。

### 10.3 验收

```
python tools\devtools\verify_excel_ops.py          # 105 条，全用 COM 独立读回对账（含 P2 的 22 条：三种脏簿 / 干净簿零误报 / 跨簿引用 break 后部件消失 / 五类 where / stats 不回内容；§20 回滚 7 条、§21 WebMessage 注入 9 条：注入 → 落盘读回 / `attach_remove` 真删、§22 换侧 6 条）
python tools\devtools\verify_excel_ops.py --keep   # 跑完不关 Excel，手工看一眼
```

判据一律"COM 读回 vs 工具说"两边比：`fill_range` 要 `B5.Formula == "=A5*2"`、
`select_range` 要 `Selection.Address == $B$2:$C$4`、`aggregate_range` 的 `sum` 要对
`WorksheetFunction.Sum`。**工具自己说成功不算数。**

## 十一、ADR-024 现状速查（跟旧文档冲突时以本节为准）

| 项 | 现状 |
|---|---|
| 宿主形态 | `.xll`（Excel-DNA 1.9.0，net472），不是 manifest 侧载的 Office.js 加载项 |
| 自动加载 | 唯一可行：`%APPDATA%\Microsoft\Excel\XLSTART\OfficeAI.xlam` 的 `Workbook_Open` 调 `RegisterXLL` |
| 与宿主通信 | 窗格 ↔ xll 走 WebView2 `WebMessage`；外部进程走 127.0.0.1:18766 |
| 端口 / 证书 | **没有 HTTPS、没有自签证书**（18765 + dev-certs 那套是 Bridge 时代的，已废弃） |
| 撤销 | Excel 侧 COM 没有 `mergeUndoGroup`；`atomic` 只表示"失败就停"，撤销走任务级 journal（`warnings` 里会写 `undo_via_journal_only`）。Word 侧另有 `Application.UndoRecord` 自定义撤销单元：一次 Ctrl+Z 全退整个写批（ADR-042） |
| 工具数 | Excel **27** / Word **8**（两边都含 `undo` 与 `load_guide`，`Host=any`；ADR-043 加了外链 3 个）；op 词表 Excel 53 / Word 29（模型可见 27）；指南 13 份（Excel 8 / Word 5） |
| 查修闭环 | 两个 check 的 issue 带 `suggest`（契约 record 序列化，可原样进 `ops[]`）；`detail.rules` / `detail.fixable`；规则→op 与结构性标记在 `OpCatalog` —— ADR-035 |
| 提示词 | 铁律 + 指南目录常驻（目录由 `OpCatalog` 生成）；op 字段定义按需 `load_guide` 取（**13 份 md = Excel 8 + Word 5**，按 host 分发，`users\guides\` 可覆盖；ADR-040 新增 `word_page`）。指南末尾的 op 表 / 字段速查表从契约 record 渲染 —— ADR-034 |
| 步数 | 7 张表汇总类任务主路径 **4 步**；含查修补充轮 **4~6 步**（6.3~11.9s，**只比主路径**，ADR-045）。历史 3~4 步 / 6.7~9.0s 是 ADR-025 当时、写于 ADR-035 前，已废弃（此前 12 步 / 17.8s） |
| 写批提交 | `dry_run` 默认 **false**（直接执行）。安全网在工具内部：规划失败整批不落盘、覆盖要先 `need_confirm`、写完回读报 `formula_errors` |
| 撤销 | 工具 `undo`（`Host=any`，两个宿主共用），计划来自 `Journal.PlanUndo`；结构性改动整批不撤 |
| 已退役 | Bridge（独立进程 + HTTPS + SSE）、`addin\`（Office.js）、绿色包与侧载脚本——ADR-032 |

### 常见症状

| 症状 | 原因 | 处置 |
|---|---|---|
| `OA_INFO()` 返回 `#NAME?` | xll 没注册上 | 看 `logs\excel-addin-probe.jsonl` 有没有 `auto_open`；确认 XLAM 在 XLSTART；`RegisterXLL` 的路径存在 |
| 打开面板没反应 | CTP 挂在 `parent_hwnd=0` 的假宿主窗口上 | 已在 `AddIn.ShowPane` 处理：判 hwnd 并 `Delete()` 重建；日志看 `ctp_rebuilt` |
| CLI 报"找不到 bridge.json" | 加载项没启动过 | 先在 Excel 里开一次；文件在 `users\bridge.json` |
| CLI 报连不上 / 超时 | 端口被占，或 Excel 被模态对话框挡着 | `netstat -ano \| findstr 18766`；Macro 队列 60s 超时会明确报"被对话框挡住了" |
| `dotnet build` 报 xll 被占用（DNA-323454390） | Excel 还开着 | 关 Excel；`verify_excel_ops.py` 默认会自己清理自己起的实例 |
| 面板顶部又冒出 `OfficeAI ⌄ ✕` | Office 重排了 CTP（换侧/改宽/DPI），看门狗 700ms 后自己补上；一直不补就是结构变了 | 看 `pane_chrome` 的 `state`：`no_ctp` = 找不到帧（类名/层级变了），`failed` = 挪不动已自动还原成双行 |
| `dotnet build` 报 `OfficeAI.Core.dll` 被 `Microsoft Excel` 锁定 | 同上，只是锁的是 Core 的 dll（加载项把它加载进进程了） | 关 Excel。**不要 taskkill 用户自己的文件**：先问一句，他的工作簿可能没保存 |
| 测试全绿但真机行为没变 | 改了 Core，但测试引的是 Bridge 那份副本 | 2026-11-09 起已修（ADR-026）：Core 多目标 net10.0，测试指向 Core。自证：改一下 Core 的数字，`dotnet test` 必须变红 |
| `load_guide` 返回空 / `missing` | 指南没打进程序集，或把 Excel 指南名传给了 Word（反之亦然） | `grep -a "OfficeAI.Core.Guides.writing.md" bin\Debug\net472\OfficeAI.Core.dll`；跨宿主名字一律回 `missing`，看 `GuideCatalog.NamesFor(host)` |
| `/tools` 回 401 | `users\bridge.json` 的 token 和活着的那个 Excel 不一致。常见于**上一个 Excel 没退干净**：旧进程还占着 18766，新进程 bind 失败但写了新 token | `taskkill /IM EXCEL.EXE /F`，删 `users\bridge.json`，再跑一次（`verify_excel_ops.py` 会自己重建） |

## 十二、答复里的位置引用（sheetnav）

模型在答复里写 `[C42](sheetnav://C42)`，前端 `web/render.js` 渲染成可点链接，
点击走窗格 `goto` 消息 → `ExcelTools.NavigateTo`。

- **不花工具调用**：指五处就是五条链接；用 `select_range` 指五处是五轮模型往返（每轮约 1.5s）。
- **用户点才跳**：模型跑的时候不会抢走用户的选区。
- **`render.js` 只认这一种语法**，其余全是文本。气泡走 `innerHTML`，不整体转义就是注入口子
  （`<img onerror=...>` 能直接执行）——所以先 `escapeHtml` 再拼 `<a>`，属性值再转义一次。
  判据：`node tools\devtools\test-render.mjs`（15 条，含注入、残缺语法、多链接）。
- **UDF 那条路不通**：`=OA_PANE("goto:...")` 试过，Excel 在自定义函数运行期间不许改选区，
  函数返回 `ok` 但 `Selection` 一动没动。这种"看着成功实际没做"比没有更糟，整块去掉了。
  要脚本跳转用 `POST /goto` 或 `officeai goto "汇总!B2:D9"`。
- 答复里"已选中 [链接]"**不算空口声称**：链接本身就是兑现方式，`ClaimDetector` 放行。

真机判据：`verify_excel_ops.py` 的 `goto_navigates` / `goto_cross_sheet` / `goto_range`
（走 `POST /goto`，用 COM 读 `Selection.Address` 对账）。

## 十三、上下文缓存（DeepSeek）——实测与误伤清单

DeepSeek 的缓存**默认开启**，不需要改代码。规则（[官方文档](https://api-docs.deepseek.com/guides/kv_cache)）：

- 只有**完整匹配某个"缓存前缀单元"**才算命中；单元在三个时机产生：请求边界（用户输入结束、
  模型输出结束）、被识别出的公共前缀、长输入按固定 token 间隔切分。
- 响应 `usage` 里给 `prompt_cache_hit_tokens` / `prompt_cache_miss_tokens`。
- best-effort，不保证 100%；不用了会自动清，几小时到几天。

### 我们现在的实测（7 张表汇总任务，12 步）

| | 值 |
|---|---|
| 命中 | **158 848 ~ 165 248** |
| 未命中 | 4 997 ~ 6 592 |
| 命中率 | **96~97%** |

**并且未命中 ≈ 步数 × 每步增量**（4997 ÷ 12 ≈ 416 token/步，正好是一轮 tool 结果的大小），
说明**系统提示词那段是 100% 命中的，miss 全部来自新内容**。

原因是结构天然友好：`ChatRunner` 的循环只往 `messages` **追加**（assistant + tool 结果），
从不修改前面的内容，所以第 N 步的请求完整包含第 N-1 步 → 正好匹配"边界前缀单元"。

### 结论：不需要优化

prefill 已经便宜到可以忽略，每步 1.5s 的时间花在**生成**和网络往返上。
想再快只能减步数或减输出长度，不是缓存的事。

### 会让缓存整段失效的操作（改之前知道一下）

| 操作 | 影响 |
|---|---|
| 改提示词 / 改指南 md | 全部任务首步 miss 一次（system 变了） |
| 换模型或换供应商 | 缓存按模型存，换了就是全 miss |
| 在 system 里塞时间戳 / 随机 id / 每次都变的字段 | **每个任务都断一次**，禁 |
| 中途裁剪或改写 messages 前面的内容 | 前缀断在裁剪点之后全部 miss |

`CacheHitTokens` 为 `null` 表示**这个供应商不给这两个字段**（不是命中 0）；
为 `0` 才是"给了但一次没命中"。两者在日志里必须分开看。

## 十四、技能（SKILL.md）怎么加

### 三种放法，都能读

| 位置 | 格式 | 说明 |
|---|---|---|
| `users\skills\任意名.md` | 旧格式：第一行当标题、其余当指令 | 我们原来的土规矩，老文件继续能读 |
| `users\skills\任意名.md` | `SKILL.md` 格式（YAML front matter） | 推荐 |
| `users\skills\<名字>\SKILL.md` | 同上 | 技能包的标准结构，解压一个目录扔进来就行 |

**不需要重启**：切回窗格点「技能」会现读目录。

### 界面导入

「＋」→ 技能 → 列表最底下「＋ 导入技能（.md / SKILL.md）」→ 选文件（可多选）。

导入行为：解析出 `name` 就按它落盘成 `users\skills\<name>.md`，**同名覆盖**（是"更新"，不是多一份）。
导出/删除没做界面，直接在资源管理器里删文件即可。

### SKILL.md 格式

```markdown
---
name: 月度对账
description: 把两个月台账按单号比对，列出只在一边出现的记录
---

正文：给模型看的指令。可以写步骤、边界、不要做的事。
```

- `name` 缺省时用正文第一行；`description` 缺省时不显示。
- front matter 没闭合就整份拒绝，不做"读一半"——半个技能看着能用、实际少了约束，比读不出来更危险。

### 与另一种做法的差别（有意为之）

另一种常见做法是把内置技能**编译进 bundle 的 AgentSkill**（带 `executeTool` 函数），
`SKILL.md` 只用于"让模型读它的指令、再靠 `run_cli` 执行里面的命令"。

我们的技能**本身就是一段提示词**——不需要可执行代码，所以 SKILL.md 能直接当技能用，
不用那一层 `run_cli` 的间接。这也是为什么我们不需要"技能相关性过滤"：
要过滤的那种做法是因为它会把用户技能目录里跟 Office 无关的技能（git、部署、数据库）也读进来。

### 判据

- `probe\core-smoke`：front matter / 旧格式 / 未闭合拒绝 / slug 挡路径穿越 / 导入覆盖 / 删除越权
- `verify_excel_ops.py`：`skill_frontmatter_loaded` / `skill_legacy_loaded` / `skill_dir_loaded` /
  `skill_builtin_kept`（走 `GET /skills`，真机读目录后比对）

## 十五、Word 加载项（安装 / 验收 / 卸载）

一次性安装（**要管理员**：ADR-027 实测 HKCU 注册走不通）：

```
powershell -ExecutionPolicy Bypass -File src\OfficeAI.WordAddIn\install.ps1
```

装完起 Word 就有面板；**收起后从「开始」选项卡最右的 `OfficeAI` 组点「打开面板」**再调出来
（ADR-062；Word 的面板没有 ✕，收起只能靠面板里那颗按钮）。

`verify_word_addin.py` 的后 5 条判据走 UI Automation 真点按钮，需要：

```
python -m pip install uiautomation      # 缺了会直接红 uia_available，不会静默跳过
```

验收读它自己写的 JSONL：

```
python tools\devtools\verify_word_addin.py            # 17 项，真机（面板/页面/文档名/停靠能力/Ribbon 打开面板）
python tools\devtools\verify_word_ops.py              # 358 项，真机（写层 + 表格结构 + 页眉/页面设置/分节 + 批注/修订 + 体检 + 查修闭环含目录刷新 + 撤销 + 宿主撤销单元 + 文末连续插表 + 按类别读六类 + 页码域标记 + 失败详情 + chip/队列/修订/回滚/同长度替换/WebMessage 注入/修订上限/队列 update·remove·goto/合并发送/换侧，全部独立读回对账）
python tools\devtools\verify_word_chat.py             # 10 项，真机（一句话驱动，花钱）
python tools\devtools\measure_steps_word.py -n 2      # 量 Word 侧步数（基线 3 步）
python tools\devtools\verify_word_addin.py --keep     # 留着 Word 自己看一眼
powershell -ExecutionPolicy Bypass -File src\OfficeAI.WordAddIn\uninstall.ps1
```

诊断端点在 **18767**（Excel 是 18766，可同时开），token 在 `users\word-bridge.json`（**文件名保留旧名**，CLI 与脚本读它）：

> **端口被占 ≠ 一定有崩溃残留**（ADR-057 收尾时真撞）：加载项注册在`Word\Addins`（LoadBehavior=3），
> 所以**用户自己打开的任何一个 Word** 都会起 18767。脚本启动探到占用会打印 PID 并 `EXIT=2`，
> 这时先 `Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'"` 看命令行：
> 带 `/n "D:\...\某文档.doc"` 的是**用户在看的文档**，不许 kill，也不许 `--force-restart`；
> 只有 `/automation -Embedding`、无窗口无文档的才是脚本残留，可以清。

```
GET  /ping     加载项在不在、当前文档名（带 token 才给文档名）
GET  /tools    Word 侧工具清单
POST /tool     {"name":"read_document","args":{}} → 工具信封原样
POST /chat     {"message":"把第 3 段改成…"} → 跑一次完整对话（steps/tool_calls/model_ms/tool_ms）
```

| 项 | 现状 |
|---|---|
| 宿主层 | 纯 COM（`IDTExtensibility2` + `ICustomTaskPaneConsumer`），`.docx` / `.doc` 都验过 |
| 注册 | HKLM 两个 CLSID（AddIn + Pane）+ HKCU 的 `Word\Addins`（LoadBehavior=3） |
| 面板 | CTP + WebView2，页面与 Excel **同一份**，只在 `host_hello` 里切文案 |
| 日志 | `logs\word-addin-probe.jsonl`（`PaneLog`，与 Excel 各一个文件） |
| 能力 | 读 4 个 + 写 `word_apply_ops`（29 个 op，模型可见 27，含批注回复/解决与全文修订）+ 体检 `check_document`（11 条规则，带 `suggest`）+ `POST /chat` 一句话驱动。真机 3~4 步 / 4.4s |

**改完 WordAddIn 后**：`dotnet build` → 关掉 Word → 重开（DLL 被 Word 锁着，和 Excel 一样）。

**别踩**：`AppContext.BaseDirectory` 在 Word 里是 `WINWORD.EXE` 的目录，不是 dll 目录。
根目录由 `WordAddIn` 静态构造函数写 `OFFICEAI_ROOT` 钉住——删了它，日志会静默消失。

## 十六、量步数（改提示词/工具后必跑）

```bat
python tools\devtools\measure_steps.py            :: 建夹具 + 跑 1 次
python tools\devtools\measure_steps.py -n 3       :: 同一意图 3 次（每次重置夹具）
python tools\devtools\measure_steps.py --keep     :: 跑完不关 Excel
```

它做四件事：起 Excel（显式 `RegisterXLL` 刚 build 的 xll，不靠 XLSTART）→ 造 7 张中文表夹具
（`logs\step-fixture.xlsx`，每张 41 行）→ 清「总览」表与对话历史 → `POST /chat` 跑固定意图。

**判据（ADR-045 归因后）**：**只比主路径 `direct` 的步数**。主路径固定为
`get_workbook_context → load_guide → apply_ops → check_workbook` = **4 步**；
模型第一轮列宽没设够时，`check_workbook` 报 `col_too_narrow_probable` 的 suggest，
模型补一轮 `set_col_width` + 再 check = **6 步（`suggest_fix`）**，这不代表改坏了。
脚本每轮打印轨迹分类与「额外 op」，汇总把两种轮次分开列；`-n 3` 以上才够判，
单轮可能全是补充轮（脚本会提示「别用这一批判回退」）。判回退看：主路径 > 4 步 /
主路径轨迹变了 / `officeai eval` 掉出 19/19。
`tool_ms` 通常不到 10%，`model_ms` 才是大头——想快只能减步数。

历史基线：2026-11-09（ADR-025 之后）**3~4 步 / 6.7~9.0s**（此前 12 步 / 17.8s），
**写于 ADR-035 之前，已废弃**。ADR-036 实测 4/6/6、ADR-037 实测 4/4/4、
ADR-045 实测 6/4/6——现在都由「4 步主路径 + 6 步补充轮」解释。
轨迹分类逻辑只在 `tools\devtools\step_trace.py` 一份，`measure_steps.py` 与
`probe\excel-com\out\probe_step_attribution.py` 共用。

不进 `check.bat`：要真机、要花钱、要十几秒。改完提示词或写工具后手动跑一次。

**为什么要 `POST /chat` 而不是人点窗格**：窗格里点一次得到的步数无法复现、无法对比；
脚本跑的是同一个 `RunChatCoreAsync`，数字和用户看到的是同一份。

## 十七、评测（`officeai eval`）——改提示词后的第一步

```bat
officeai eval            :: 跑全集，只打印每条的 PASS/FAIL 与工具序列
officeai eval -v         :: 连失败原因一起打印
python tools\devtools\run_eval.py -v     :: 同一件事的薄壳（给习惯用 python 的场景）
```

19 条用例在 `samples\cases\cases.json`：意图 → **它选了哪些工具、给出的 op 对不对**。
工具派发换成"读夹具"，所以**不需要 Excel、不需要端点**——这也是它没跟着 Bridge 一起退役的原因
（它原来是 `/api/dev/eval`，现在由 CLI 直接跑，ADR-032）。

**判据**：通过率。当前基线 **19/19**。低于这个数字就是提示词改坏了，
先看 `-v` 的失败原因，**别急着改用例**——先分清是"模型选错了"还是"夹具没准备好"。

三个坑，按踩到的顺序：

1. **夹具必须跟着工具清单长**。夹具里没有的工具一律回 `invalid_args`，
   于是"合法的工具选择"会被判成失败（首轮 11 条失败里 7 条是这么来的）。
   加了新工具、或提示词开始引导某个工具，就要照 `ChatEval.Fixture` 补一条桩。
2. **`canned` 的拒绝是"无条件"的**，代表"目标受保护"，不是"你确认一下就行"。
   早先它只在模型**没带** confirm 时才拒绝——ADR-025 之后模型必然带，拒绝分支永不触发，
   于是 `g03` 的**触发条件和它自己的断言互相抵消**，必红。别再把它改回"看 confirm 决定要不要拒绝"。
3. **评测不看模型措辞**。判据只有两样：工具轨迹（`uses` / `uses_any` / `ops` / `forbid_in_ops`）
   和最终信封的 `code`。模型嘴上说"已改好"而工具其实拒绝了，靠的是 `ChatRunner` 的
   "声称改了但零写入"纠正一轮，那不属于评测判据——别在评测里写"必须如实转述"这种断言，它验不了。
