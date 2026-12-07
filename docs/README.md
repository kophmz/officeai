# OfficeAI 方案文档

## 现在该读哪份

| 顺序 | 文档 | 作用 |
|---|---|---|
| 1 | **`officeai-adr.md`** | **决策真值**。每条 ADR 带「**反转条件**」——什么情况下该推翻它。改基线/机制前先读 |
| 2 | `officeai-tools.md` | 工具契约规格：传输层、返回信封、错误码、ops 封闭词表、参数命名约定 |
| 3 | `officeai-runbook.md` | **怎么跑、怎么排查**。两个宿主怎么装、门禁、真机验收脚本、故障速查 |

唯一要背的一条：**判据看内容，不看"构建跑过了"**。
改了 `web/` 就 `findstr` 一下 `bin\Debug\net472\web\app.js` 里有没有这次加的字符串——
在，才说明宿主里跑的是新的。

## 和其他目录的关系

```
<仓库根>/
├── docs\         ← 就是这个目录，决策与执行记录
├── src\          代码：Contracts（契约，双 TFM）/ Core（net472；Excel 与 Word 共用）/
│                 ExcelAddIn（xll）/ WordAddIn（COM 加载项）/ Cli（officeai.exe + MCP）
├── probe\        取证脚本（ADR 逐条引用的 probe_*.py）+ core-smoke 源码
├── samples\      评测用例（cases.json，`officeai eval` 用）
├── tools\        真机验收脚本（verify_*.py）与开发辅助
└── tests\        xunit 测试（net10），覆盖 Core 与两个宿主的契约
```

运行时才产生的目录（不入库）：`users\`（模型配置、对话、journal、附件）、`logs\`（日志与截图）。
