# 表格、目录与书签（word_structure）

这份管新建表格、**编辑已有表**（增删行列 / 合并拆分 / 单元格格式 / 表格样式）、目录与刷新、书签。
下面 {{OPS}} 表里 Note 写了「结构性」的 op，**一批只能有一条，且必须排在本批最后一条**：
表格单元格里的段落也在 `Document.Paragraphs` 里，插删行列会增删段落，合并拆分会重排坐标，
刷新目录会增删条目段落。它们改完之后，批里按旧索引写的 op 会落到错段落上。
`insert_bookmark` / `set_table_cell_format` / `set_table_style` 不动结构，可以和别的 op 同批。

## 表格坐标：只认「规整表」

- `table` 是 **1-based 表序号**（顺序与 `read_document` 的 `tables` 一致），
  `row` / `column` / `to_row` / `to_column` 全是 1-based。
- **表里有合并或拆分过的单元格，一律拒绝按行列坐标编辑**，不会"试着写写看"。真机实测两件事：
  合并 2×3 表的 (1,1)(1,2) 之后，`Cell(1,2)` 读回来的是原来第 3 格（坐标被重排）；
  `Columns.Add` / `Columns(n).Delete()` 会直接抛「无法访问此集合中单独的列，因为表格有混合的单元格宽度」。
  工具的判据是 `Table.Range.Cells.Count == Rows.Count × Columns.Count`，不等就在规划阶段拒掉并说明原因。
- **删有内容的行 / 列直接执行，不问人**（ADR-050）：删掉什么会在回执里写清楚，
  整批是一个撤销单元，用户点一次撤销或按一次 Ctrl+Z 就整批退回。
  提交前把「会删掉第几行 / 哪几列有内容」说清楚，别闷头删。
{{UNDO}}

## insert_table：插在文末

`{"op":"insert_table","rows":3,"columns":4,"values":[["项目","数量","单位","备注"],["钢材","12","t",""],["水泥","40","t",""]]}`。

- `rows` / `columns` 都 ≥ 1，`rows` 上限 100；列数先想清楚 A4 纵向装不装得下
  （`check_document` 的 `table_too_wide` 会报）。
- `values` 省略就是空表格；给了就必须是 **rows × columns** 的二维文本数组，
  每行元素个数都得对上，空格子用空串 `""`，**不许省略**。
- 表格插在**文档末尾**，没有"插到第 N 段之前"的参数。要挪位置得让用户自己在 Word 里拖。
- {{TABLE_ANCHOR}}
- 表格单元格里的段落之后会出现在 `read_document` 的段落列表里，索引按 COM 的
  `Document.Paragraphs` 算——插完表再改内容，一定重新 `read_document` 拿新索引。

## 编辑已有表（增删行列 / 合并拆分 / 格式 / 样式）

一组 op 都按 `table` + `row` / `column` 定位；`count` 省略就是 1，上限 100。
一次只提交一条**结构性**改动（见 {{OPS}} 表的 Note），提交完重新 `read_document` 拿新段落索引。

| 想做什么 | 一条 op |
|---|---|
| 在第 2 行前插 2 行 | `{"op":"insert_table_row","table":1,"row":2,"count":2}` |
| 删第 3 行起 2 行 | `{"op":"delete_table_row","table":1,"row":3,"count":2}` |
| 在第 3 列前插 1 列 | `{"op":"insert_table_column","table":1,"column":3}` |
| 把第 1 行前 3 格合成 1 格 | `{"op":"merge_table_cells","table":1,"row":1,"column":1,"to_row":1,"to_column":3}` |
| 把 (1,1) 拆成 2×2 | `{"op":"split_table_cell","table":1,"row":1,"column":1,"rows":2,"columns":2}` |
| 表头加底色、居中、加粗 | `{"op":"set_table_cell_format","table":1,"row":1,"column":1,"to_row":1,"to_column":3,"cell_format":{"shading":"#DDEBF7","bold":true,"alignment":"center","vertical_alignment":"center"}}` |
| 套「网格型」表格样式 | `{"op":"set_table_style","table":1,"table_style":"table_grid"}` |

- **插入位置**：`row = 行数+1` / `column = 列数+1` 表示插到表格末尾；其它值表示插到该行/列**之前**。
  删除时 `count` 从这里连续往后数，越界会在规划阶段被拒，不会删一半。
- **合并是拼接不是覆盖**：`Cell(1,1).Merge(Cell(2,2))` 会把矩形内各格的文字连起来（含段落标记）。
  单格矩形会被拒（等于没合并）。合并 / 拆分之后表就不再是规整表，
  **后续按坐标的编辑要先在 Word 里把结构改回来**，否则工具会拒。
- `split_table_cell` 的 `rows` / `columns` 各 1..10，至少有一个大于 1。
- `set_table_cell_format` 不给 `to_row` / `to_column` 就只改一个格子；给就必须成对。
  `cell_format` 是**封闭集合**：`shading` / `font_color`（#RRGGBB）、
  `vertical_alignment`（top/center/bottom）、`alignment`（left/center/right/justify）、
  `bold` / `italic`（布尔）、`font_size`（磅）。写错键名会在开流前被点名拒掉。
- `set_table_style` 收**本机本地化样式名**（中文 Word 如「网格型」「网格表 1 浅色」），
  也收别名 `table_grid`（= 内置「网格型」）。**英文 `Table Grid` 在中文 Word 里不认**：
  规划阶段会查 `Document.Styles`，认不出就报名字并列出可用的表格样式，不会把表改成半成品。

## delete_table_column：查出来就能修

`{"op":"delete_table_column","table":1,"column":9,"count":19}`
= 把第 1 张表第 9~27 列一次删掉（27 列删到 8 列）。

- `column` 是 1-based 列号；`count` 省略就是 1，上限 100。删多列时**倒序执行**，不会删错列。
- **只删整列空白的列是安全的**；列里只要有一个格子有内容，回执会写明「第几列有内容，会被删掉」。
  直接删就行（ADR-050）——整批一个撤销单元，退得回来；但删前把会丢掉什么说清楚。
- `check_document` 的 `table_too_wide` / `table_col_blank` / `table_sparse` 三条规则都会给
  `suggest`，它就是一条能**原样放进 `ops[]`** 的 `delete_table_column`。不用自己算字段名。
- 这几条 suggest 彼此会改同一张表的列号：**一次只提交一条，提交完重新 `check_document`**，
  再看下一条。一次把三条都塞进一批会被 `Preflight` 以「结构性 op 只能有一条」挡回来。
- `table_sparse` 在没有整列空白时不给 suggest——空格子里缺什么只有用户知道，不要编内容。
- **表里已经有合并 / 拆分过的单元格时会被拒**：`Columns(n).Delete()` 在混合宽度的表上抛 COM 异常，
  规划阶段按「规整表」判据挡住，不让表被删坏。

## insert_toc：插了就有条目，之后不会自己更新

`{"op":"insert_toc","at":1,"upper_heading_level":1,"lower_heading_level":3}`。

- 用 COM 的 `TablesOfContents.Add`。真机验过：**Add 当场就生成标题条目**
  （3 个内置标题 → 目录 3 条、文档段数 5 → 8），不是空框架。别再说"目录还是空的"。
- `at` 是"插到这一段之前"；**不传 `at` 就插到文档最开头**。级别 1..9，
  `upper` 是上级（数字小），`lower` 是下级（数字大），别写反。
- **标题改动、增删之后目录不会自动重算**。这时用 `update_fields`，不要再插第二个目录。
- 目录只对**内置标题样式**生效。文档里的小标题若用正文样式排版，不会进目录；
  先跑 `check_document` 看 `heading_number_level_mismatch` 之类的提醒。

## update_fields：刷新域与目录（查修闭环）

`{"op":"update_fields"}` —— 零参数，直接提交。

- `check_document` 的 `toc_stale` 规则会给一条 `suggest`，它就是这条 op，
  **原样放进 `ops[]`** 即可；提交完再 `check_document` 一次确认规则消失。
- 工具内部逐个 `TablesOfContents[i].Update()` → 再刷主文域 → 再刷页眉页脚域。
  **别指望 `doc.Fields.Update()`**：真机实测它返回 0，目录条目却一条不动。
- 刷新会**增删目录条目段落**（新增一个标题刷新后段数 8 → 9），所以它是结构性 op：
  一批只能一条且必须放最后一条；刷新完再改正文，要重新 `read_document` 拿新索引。

## insert_bookmark：给一段挂书签

`{"op":"insert_bookmark","bookmark_name":"chapter_1","paragraph":4}`。

- `bookmark_name` 自己起：字母或汉字开头，只含字母/数字/下划线/汉字，无空格，长度 ≤ 40
  （真机验过 `1bad` / `a b` 会被 COM 以"错误的书签名称"拒绝，中文名合法）。
- `paragraph` 是 **1-based 段落索引**，书签覆盖整段范围。插过目录/表格后段数会变，
  **一定重新 `read_document` 拿新索引**。
- **同名书签会被拒绝**：COM 的 `Bookmarks.Add` 同名会静默覆盖旧书签而不新增，
  工具在规划阶段就挡住它。换个名字，或请用户自己在 Word 里删掉旧的。
- 新增书签不进 journal，撤销边界见本指南开头那段自动生成的说明。

## 一批只做一件事

既要把一段改成 Heading2、又要插目录或刷新目录，就分两次提交：
先 `set_style`，再单独 `insert_toc` / `update_fields`。合在一批里会被 `Preflight` 整批挡回来，
白花一轮往返。表格结构改动也一样：先改单元格格式，下一批再插行 / 合并。

{{OPS}}

{{FIELDS}}
