# probe —— ADR 引用的取证脚本（P0 探针已于 2026-11-11 归档）

这里**不再是探针工程**。P0 阶段（ADR-024）的三个独立小工程在拍板 + 主工程跑顺之后已删除，
只剩两类东西：ADR 与记忆章节**逐条引用**的取证脚本，以及 `core-smoke` 的源码。

```
probe/
├── core-smoke/          net472 运行时自检（源码在，bin/obj 已清）
│   ├── CoreSmoke.csproj
│   └── Program.cs
├── word-com/out/         Word 侧 22 个独立 COM 探针脚本（每个场景新文档、跑完 Quit）
└── excel-com/out/       Excel 侧取证脚本 + probe_chat_docs 夹具
    ├── probe_chat_docs.py   ← 活的验收脚本（会话按文档 9 条，ADR-048）
    └── chat-docs/           ← 它的夹具（docA.xlsx / docB.xlsx）
```

## 为什么留着这些 .py

不是为了"以后还能跑"（它们要真 Office 和真实注册表，跑一次代价不小），
而是因为 **ADR 的结论逐条指向它们**——ADR-039/040/041/042/044/046，`chapters/04-word-com/03-write-and-paragraphs.md`
里"五处凭印象都会写错"那几段，都写着"证据在 `probe/word-com/out/probe_xxx_com.py`"。
删掉这些脚本，那些结论就变成无出处的断言，下一个会话只能凭印象重做一遍。

| 脚本组 | 钉住的事实 | 引用处 |
|---|---|---|
| `word-com/out/probe_table_com.py` | 表格 12 个集合的 `Count` 语义、`Row.Index` 从 1 起 | `04-word-com/03` §表格 |
| `word-com/out/probe_page_com{,2,3,4}.py` | 分节 / 页码域 / 页眉页脚的类型码与边界 | ADR-040、`04-word-com/03` §页眉分节 |
| `word-com/out/probe_review_com{,2,3,4}.py` | 批注与修订的可见性、`Revision.Type` 映射 | ADR-041、ADR-053 |
| `word-com/out/probe_undo_com{,2}.py` | `doc.Undo(n)` 一步能退到什么粒度（结构类） | ADR-042、ADR-050 |
| `word-com/out/probe_insert_table_com{,2,3}.py` | 文末已有表时插入的合并行为 | ADR-044 |
| `word-com/out/probe_read_sections_com{,2,3,4}.py` | 按类别读六类的准确边界 | ADR-046 |
| `excel-com/out/probe_links_com{,2}.py` | 外链三工具的 COM 真值 | ADR-043 |
| `excel-com/out/probe_step_attribution.py` | 步数归因（只读探针） | ADR-045 |
| **`excel-com/out/probe_chat_docs.py`** | **会话按文档存（9 条）——活的验收脚本，不是历史** | ADR-048、`08-ops.md` |

## core-smoke 怎么跑

主工程 `OfficeAI.Core` 是 net472 的类库。这个控制台程序**在真正的 .NET Framework 运行时里**
跑一遍 Core 的关键路径，证明"编译过"不等于"跑得起来"。它不进 `check.bat`
（net472 的 exe 在 CI 上调起不划算），**改 Core 之后手动跑一次**。

```
cd probe\core-smoke
dotnet build -c Debug -warnaserror
bin\Debug\net472\OfficeAI.CoreSmoke.exe
```

## 已归档（2026-11-11）

`excel-dna/`（Excel-DNA `.xll` × net472/net10 × `.xlsx`/`.xls` 的 2×2 探针）与
`word-com/src|web|build.ps1|install.ps1|uninstall.ps1|verify_word_p0.py`（Word 纯 COM 探针本体）
已删除，备份在 `.workbuddy/cleanup-backup-20261111/probe-full.tar.gz`。
要看 ADR-024 的 P0 结论怎么来的，解开那个包即可；ADR-024 的决策文字未受影响。
