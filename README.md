# OfficeAI

在 Excel 和 Word 里用自然语言改表格、改文档的加载项。侧边面板里对话，AI 直接动当前工作簿/文档，每批改动都能撤销。

## 不想编译？直接用发布包

[Releases](../../releases) 里有编译好的绿色包，解压即可用，不需要 .NET SDK：

```
OfficeAI\
  portable              绿色包标记：配置与个人数据都留在包内
  excel\                Excel 加载项与面板资源
  word\                 Word 加载项与面板资源
  install-excel.ps1     安装 / 卸载 Excel 加载项
  install-word.ps1      安装 Word 加载项（需管理员）
  uninstall-word.ps1    卸载 Word 加载项（需管理员）
```

解压后**不要移动文件夹**（注册表里记的是绝对路径），然后跑对应的 `install-*.ps1`。

## 架构

一个解决方案，两个宿主共用同一套 Core：

| 项目 | 目标框架 | 作用 |
|---|---|---|
| `OfficeAI.Contracts` | net472 + net10 | 契约：工具描述、op 词表、错误码、JSON 配置 |
| `OfficeAI.Core` | net472 + net10 | 与宿主无关的资产：提示词、agent 循环、工具注册表、journal、撤销、面板逻辑 |
| `OfficeAI.ExcelAddIn` | net472 | Excel-DNA `.xll`，纯 COM |
| `OfficeAI.WordAddIn` | net472 | COM 加载项（`IDTExtensibility2` + CTP + WebView2） |
| `OfficeAI.Cli` | net472 | `officeai.exe` 命令行 + MCP 服务，不碰 COM，只转发给加载项 |
| `OfficeAI.Tests` | net10 | xunit，538 条 |

面板只有一份（`src/OfficeAI.ExcelAddIn/web/`），Word 侧用 `Link` 引用同一份源码——改一处两边都变。

## 环境要求

- Windows
- .NET SDK 10
- Microsoft Office 2013 及以上（`OfficeAI.WordAddIn.csproj` 直接引用本机 GAC 里的 Office PIA，不走 NuGet）
- Python 3 + `pywin32` + `Pillow`（仅真机验收脚本需要）

## 构建

```bat
dotnet restore
dotnet build -c Debug
```

## 安装

**Excel**（不需要管理员）：

```powershell
powershell -ExecutionPolicy Bypass -File src\OfficeAI.ExcelAddIn\install.ps1
```

**Word**（需要一次管理员权限，写 HKLM）：

```powershell
powershell -ExecutionPolicy Bypass -File src\OfficeAI.WordAddIn\install.ps1
```

卸载：`install.ps1 -Uninstall`（Excel）/ `uninstall.ps1`（Word）。

## 配置

首次运行后在 `users\model.env` 填模型端点，或在面板里保存（立即生效）。内置供应商预设：DeepSeek、通义千问、智谱AI、腾讯混元、MiniMax、Kimi、自定义。

仓库根的 `portable` 空文件是**功能标记**：有它，配置与个人数据都写在项目内；删掉则退回 `%USERPROFILE%\.officeai\`。

## 门禁

`check.bat` 四道门，任何改动过了才算完成：

```bat
check.bat
```

1. `dotnet build -warnaserror`
2. `dotnet test`（538 条）
3. `node tools\devtools\test-render.mjs`（面板渲染与转义，不需要 Office 在跑）
4. `dotnet format --verify-no-changes`

## 真机验收

门禁之外，涉及宿主行为的改动要跑真机脚本。判据一律用独立读回对账（COM / 落盘文件 / UIA），不用工具自称：

```bat
python tools\devtools\verify_excel_ops.py     :: Excel 工具 / CLI / MCP 全链路
python tools\devtools\verify_word_ops.py       :: Word 写层与读层
python tools\devtools\verify_word_addin.py     :: 面板（UIA 真点）
python tools\devtools\verify_pane_chrome.py    :: 面板标题栏与 Ribbon 图标
```

## 目录

```
src\        代码（见上表）
tests\      xunit 测试 + fixtures
tools\      真机验收脚本与开发辅助
probe\      ADR 逐条引用的 COM 取证脚本（结论的出处，删了结论就变成无出处的断言）
samples\    评测用例（officeai eval 用）
docs\       决策记录（ADR）、工具契约、runbook
```

`users\`（模型配置、对话、journal、附件）和 `logs\`（日志与截图）是运行时产物，不入库。

## 文档

- `docs/officeai-adr.md` —— 决策真值，每条带「反转条件」
- `docs/officeai-tools.md` —— 工具契约规格
- `docs/officeai-runbook.md` —— 怎么跑、怎么测、怎么修

## 许可

MIT，见 [LICENSE](LICENSE)。
