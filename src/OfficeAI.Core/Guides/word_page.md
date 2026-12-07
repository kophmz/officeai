# 页眉页脚、页面设置与分节（word_page）

这份管 `set_header_footer` / `set_page_setup` / `insert_section_break`。
三者都按 **1-based 节序号** 定位；`insert_section_break` 是结构性 op，
**一批只能有一条，且必须排在本批最后一条**。分节符插完段落数会 +1，
批里按旧索引写的 op 会落到错段落上。

## 一条硬规矩：节序号按批前状态算

`section` 省略就是第 1 节（`set_page_setup` 省略是**所有节**）。
文档里到底有几节，只有 Word 知道：越界会在规划阶段被拒，不会"试着写写看"。
插过分节符、目录、表格之后，段落与节的索引都可能变，
**下一批一定重新 `read_document` 拿新索引**。

## set_header_footer：文字里的占位是真的域

```json
{"op":"set_header_footer","section":1,"target":"header","kind":"primary","text":"第 {PAGE} 页 / 共 {NUMPAGES} 页"}
```

- `{PAGE}` / `{NUMPAGES}` 会被换成 Word 的 **PAGE / NUMPAGES 域**（不是字面文字）：
  工具先写入文字，再逐个用 `Find` 定位占位并插域，插完读回域数量核对。
  别的花括号写法一律当普通文字保留，别指望它变成域。
- `target`：`header`（默认，页眉）/ `footer`（页脚）。两者是独立 story，
  写页脚不会动页眉，写页眉也**不会改正文段数或段落索引**。
- `kind`：`primary`（默认，普通页）/ `first`（首页）/ `even`（偶数页）。
  选 first / even 时工具会自动打开对应的**文档级**开关
  （`DifferentFirstPageHeaderFooter` / `OddAndEvenPagesHeaderFooter`），不用自己记。
- `text` 是整段替换，**不能带换行**。页眉/页脚里已经有内容也**直接覆盖**——
  旧文字会进 journal，用户点一次撤销（或按一次 Ctrl+Z）就退回，不用先问。
  清空就传空串 `""`。

{{PAGE_FIELD_BOUNDARY}}

### 新节的页眉默认"链接到前一节"——最容易写坏文档的地方

真机探测：插完分节符，第 2 节的 `Headers(1).LinkToPrevious` 是 **True**。
这时不先断开就写第 2 节页眉，**第 1 节的页眉也会被一起改掉**（两节读回同一个新文字）。
所以工具默认会自动断开链接再写；模型不需要（也不该）自己处理。
例外是用户明确要"这节沿用上一节的页眉"：只传
`{"op":"set_header_footer","section":2,"target":"header","link_to_previous":true}`，
**不要带 `text`**，且 `section` 必须 > 1（第 1 节没有前一节）。

## set_page_setup：页边距单位是厘米

```json
{"op":"set_page_setup","section":2,"page_setup":{"left_margin":4,"right_margin":2,"orientation":"landscape","paper_size":"a4"}}
```

- `page_setup` 是**封闭集合**：`orientation`（portrait/landscape）、
  `paper_size`（a4/a3/letter）、`top_margin` / `bottom_margin` /
  `left_margin` / `right_margin`（**厘米**，0..30 的数字）、
  `different_first_page` / `odd_even_headers`（布尔，文档级开关）。
  写错键名或值会在开流前被点名拒掉。
- **给了 `section` 就只改那一节**；不给就改所有节。
  真机实测：两节文档里只改第 2 节的 `LeftMargin`，第 1 节纹丝不动；
  而 `doc.PageSetup` 在多节时读回的是 `9999999`（未定义），
  **拿它当判据必然错**，工具一律走 `Sections(i).PageSetup`。
- 单位换算在工具里做（1 厘米 = 72/2.54 磅）。本机 `Application.CentimetersToPoints`
  一律报 `0x80004005`，别去调它。

## insert_section_break：会让段落数 +1

```json
{"op":"insert_section_break","at":3,"break_type":"next_page"}
{"op":"insert_section_break","break_type":"continuous"}
```

- `at` 是"插到这一段之前"（1-based）；**不传 `at` 就插在文末**。
  `break_type`：`next_page`（默认）/ `continuous` / `even_page` / `odd_page`。
- 真机实测：插完 `Sections.Count` 1→2、`Paragraphs.Count` 3→4，
  分节符自己占一个段落（文本是 `\x0c`）；插在指定段前会让**后面所有段索引后移一位**。
  所以它是结构性 op，必须本批最后一条，且不能和别的结构性 op 同批。
- 想让两节页边距不同：先单独提交 `insert_section_break`，
  再分别提交两条 `set_page_setup`（`section:1` / `section:2`）。
  别想在一批里"先插节再给第 2 节设边距"——第 2 节那时还不存在。
- 新节的页眉/页脚默认链接到前一节，见上一节。

## 撤销边界

页眉页脚、页面设置、分节符都**不进 journal**，任务级 `undo` 撤不掉：
`restore_block` 只能还原正文段落的文字/样式/字体/段落格式。

{{UNDO}}

{{OPS}}

{{FIELDS}}
