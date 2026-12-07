# 批注、修订、体检与撤销（word_review）

这份管批注闭环、修订的按批落盘与接受/拒绝、`check_document` / `undo` 的收尾规矩。

## 批注

`{"op":"add_comment","paragraph":5,"text":"这个数字要和附表核对"}` 给整段挂批注。
`text` 不能是空串——空批注在文档里只留一个找不到话的标记。
写批的返回 `detail` 里能拿到新批注的撤销序号；要读现成批注用 **list_comments**。

用户问"有几条意见 / 谁提了什么 / 我上次批了啥 / 哪些解决了"，先 `list_comments` 读再答，不要猜。
返回里 `index` 是 1-based 的**顶层 Comments 集合序号**，`done` 是是否已解决，
`reply_to` 是主批注的 `index`（主批注自己没有），`is_reply` 表示这条是不是回复。

**回复与解决**：

- `{"op":"reply_comment","comment_index":2,"text":"已核对，没问题"}` 给第 2 条批注回复。
- `{"op":"resolve_comment","comment_index":2,"done":true}` 设为已解决；`done:false` 重新打开，省略就是 true。

COM 里**批注没有稳定 Id**，只有会重排的 `Index`：回复也会挤进顶层集合，让后面的序号 +1。
所以 `reply_comment` 是结构性 op，**必须放本批最后一条**，提交完重新 `list_comments` 拿新序号。
`Done` 是**线程级**：改主批注或任一条回复，整条线程（主批注 + 所有回复）一起翻，别以为只改了一条。
`comment_index` 越界会在规划阶段被拒，`valid_range.comment_index` 会给出文档当前有几条。

## 修订：按批次落盘，再决定去留

用户说"按修订模式改 / 先记成修订让我看看"时，给 `word_apply_ops` 传 **`track_changes: true`**：
整批写 op 以 Word 修订形式落下，不直接生效。开关只在执行期间临时打开，
**结束后一定恢复文档原值**（用户自己本来就开着修订也不会被工具关掉）。

- 落完看 `detail.revisions`（修订条数）。一次整段替换会产生 **2 条**（插入 + 删除），
  连续改动还可能被 Word 合并，别拿"改了几段"去猜条数。
- `{"op":"accept_changes"}` 接受全文修订，`{"op":"reject_changes"}` 拒绝全文修订。
  两者都影响全文、不可逆，**需要 `confirm: true`**，且是结构性 op、一批只能一条。
- **不要和 `track_changes: true` 放同一批**（刚落下就定去留，会被 Preflight 挡回）。
- **不要逐条 accept/reject，也不要按段处理**：真机逐条 `Revision.Reject()` 会删掉整段，
  按段 `Range.Revisions.AcceptAll()` 会留下半截修订。工具只走全文 `Revisions.AcceptAll/RejectAll`。
- track 批次**不写 journal**（`undo_records: 0`）：去留由 accept/reject 决定，
  不要再用 `undo`，两套机制并存会按旧索引写错段落。
- 修订模式下整段替换可能让段落数变化，改完先 `read_document` 重新拿索引。

{{REVIEW_SCOPE_BOUNDARY}}

## check_document：11 条规则

| rule | 查什么 |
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
| `toc_stale` | 目录条目与标题对不上（标题改过没刷新）；suggest 是零参数 `update_fields` |

## 查修闭环：suggest 直接提交（ADR-035）

`detail.issues[]` 里带 `suggest` 的条目，那条 `suggest` 就是一条**能原样放进
`word_apply_ops.ops[]`** 的 op——字段名由契约 record 序列化出来，和工具 schema 同源，别自己重写。
`detail.fixable` 是这类条目的条数。目前能自动修的：

| 规则 | suggest 里的 op |
|---|---|
| `empty_paragraph_streak` | `delete_paragraphs` |
| `heading_number_level_mismatch` | `set_style`（**只是候选**，改样式前先问用户） |
| `table_too_wide` / `table_col_blank` / `table_sparse` | `delete_table_column` |
| `toc_stale` | `update_fields` |

- 没有 `suggest` 的（占位文字、编号断号/重号、字号混乱）需要内容或判断，问用户，**不要编**。
- 这几条 suggest 都是结构性 op，**一批只能有一条**：一次提交一条，改完重新 `check_document`
  再挑下一条。一起塞进去会被 `Preflight` 整批挡回来。
- **查编号要给足 `max_paragraphs`**：`truncated=true` / `next_offset` 表示只扫了一部分，
  这时"没断号"是假答案。
- 保守决定：目录条目、表格里的段落一律不参与编号判定；单级数字只有标题样式才算编号；
  换章即重置序列。这些是防误报，不是漏查。
- 用户问"文档结构乱不乱 / 版式齐不齐"，也先跑它再下结论。

## undo：预览 → 确认

用户说「撤回 / 撤销刚才那个」时用 **undo**：不给 `task_id` 就是最近一次写批。
默认只预览（列出会恢复什么），**用户明确要撤就直接传 `confirm=true`**，别多问一遍。

**段落/表格结构变过就整批不撤**：插段 / 删段 / 插表 / 插目录 / 插回复 / 分节会让后面的索引错位，
按旧索引回放会把内容写到错段落上，不要换个说法糊过去，也不要硬撤。
清单由 `OpCatalog.StructuralOps` 生成，不在提示词里手写。

{{UNDO}}

正文 / 样式 / 字体 / 段落格式可撤，靠的是 journal 里记下的改动前值；
批注也能撤（`add_comment` 记下序号，撤销时**倒序**删，因为序号会重排、带回复的要用
`DeleteRecursively`）。`restore_block` / `delete_comment` 是撤销专用的内部 op，
**模型不要自己调**，它们不出现在可见 op 词表里。

{{OPS}}

{{FIELDS}}
