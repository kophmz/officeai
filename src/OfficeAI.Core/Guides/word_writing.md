# 改正文（word_writing）

这份管 `set_paragraph_text` / `replace_text` / `insert_paragraph` / `delete_paragraphs`。
**只改文字不动段落数**的前两个可以放心批量；后两个是结构性 op，规矩见最后一节。

## 落笔前先读全文

`read_document` 给的 preview 只截前 80 字。要改写、要引用原文、要判断这段长不长，
先用 `read_blocks` 把目标段读全——**凭截断的预览改写会丢掉后面的内容**，
这是 Word 侧最常见、也最难被发现的错误（工具会成功，用户打开文档才发现少了半段）。

段落索引一律是 **1-based**，来自 `read_document` / `read_blocks` 的列表，
不是 Word 状态栏的段号，也不是用户嘴里的"第 20 段"。用户给的序号只能拿来定位大意。

表格单元格里的段落也在这个列表里，看上去和正文一模一样。
看到一串像表头的短文字（"项目/数量/单位"），先想到它可能是表格内容，别断言表格被拆了。

## set_paragraph_text：一次一段

`{"op":"set_paragraph_text","paragraph":3,"text":"……"}`。

- 一次只处理一段；多段就写多条 op，别传 `paragraphs`。
- `text` **必填**，清空这段正文传空串 `""`——省略字段会被 `need_fix` 挡回来。
- 目标段原本有内容也**直接改**：旧正文会进 journal，用户点一次撤销（或按一次 Ctrl+Z）
  就整批退回。改完在答复里说清改了哪几段，别先问"要不要覆盖"。

## replace_text：逐段匹配

`{"op":"replace_text","find":"工程部","replace":"项目部","match_case":false}`。

- `find` 不能是空串（那会匹配每一段）；`replace` 省略是错的，要删掉匹配内容就给 `""`。
- **不跨段**：一个词被段落标记断开就找不到。
- 整篇生效，没有"只改这几段"的参数。只想改某几段就改用 `set_paragraph_text`。
- 零命中不算失败，返回里会说清楚；别为了"确认它跑了"再调一次。

## 结构性 op：一条、且必须最后

`insert_paragraph` / `delete_paragraphs` / `insert_table` / `insert_toc` 都会改动段落编号。
所有 op 的段落索引按**本批开始前**的状态解释，所以：

- 一批里**只能有一条**结构性 op，且**必须是最后一条**。`Preflight` 会在开流前就拦掉违规批次。
- 既改格式又插段 → **分两次提交**，先改文本格式，再单独插/删。
{{UNDO}}

`delete_paragraphs` 用 `from` + `to`（如 `from=5, to=7`），**没有 `paragraphs` 数组这个参数**；
单次最多 50 段，倒序删以保持索引稳定。删之前一定 `read_blocks` 确认区间内容。

`insert_paragraph` 的 `at` 是 1-based：`at=3` 配 `position=before` 插到第 3 段之前，
`position=after` 插到它之后；插到文末填「总段数 + 1」。
真机试出来的坑：`Paragraphs.Add()` 会**覆盖最后一段**，所以实现走 `InsertBefore(text + "\r")`，
末尾则用 `InsertParagraphAfter()`——不要自己另想写法。

{{OPS}}

{{FIELDS}}
