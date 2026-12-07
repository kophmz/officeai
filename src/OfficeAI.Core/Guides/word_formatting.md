# 改样式与格式（word_formatting）

这份管 `set_style` / `set_font` / `set_paragraph_format`。三者都是**非结构性**的，
可以一批里改很多段，也可以和 `set_paragraph_text` 混排；只有插删段/插表/插目录才需要另起一批。

## 目标段落三种给法（三选一）

| 给法 | 例子 | 什么时候用 |
|---|---|---|
| `paragraph` | `3` | 只改一段（也用于 `set_paragraph_text`） |
| `paragraphs` | `[3,4,5]` | 改不连续的几段 |
| `from` + `to` | `from=3, to=9` | 改连续一片，最省 token |

- `paragraphs` 与 `from`/`to` **只能二选一**，同时给会被拒收。
- `from`/`to` 必须**成对**给，只给一个的报错会明确说缺哪一个。
- 索引 1-based，全部按**本批开始前**的段落列表解释。

## set_style：优先英文内置名

`{"op":"set_style","from":3,"to":9,"style_built_in":"Heading2"}`。

- 英文内置名走 `style_built_in`，白名单：`Heading1`..`Heading9` / `Title` / `Subtitle` /
  `Normal` / `ListParagraph` / `Quote` / `IntenseQuote` / `Caption` / `TOC1`..`TOC3` 等。
  不同语言的 Word 里中文样式名对不上，内置名才稳。
- 用户文档里自定义的、或本地化的样式名走 `style`（如「标题 1」）。两个字段二选一。
- `check_document` 报 `heading_number_level_mismatch` 时会带一条 `set_style` 的 `suggest`，
  但它**只是候选**：那多半是作者故意用正文样式排小标题。先说清"这几处不进目录、
  导航窗格里看不到"，要不要改由用户定；用户点头再把 suggest 原样提交。

## set_font / set_paragraph_format：对象里的键是封闭的

两个 op 都收一个**对象**，多了不认识的键会整批 `need_fix`（不会静默忽略——
静默忽略会让模型以为改成功了）。

- `font`：`bold` / `italic` / `underline`（`single` / `double` / `none` 或布尔）/
  `size`（磅）/ `name` / `color`（`#RRGGBB`）。
- `format`：`alignment`（`left` / `center` / `right` / `justify`）/
  `space_before` / `space_after` / `line_spacing` / `left_indent` / `first_line_indent`（单位磅）。

只改一个属性也照样要给整个对象，例如 `{"op":"set_font","paragraphs":[3,4],"font":{"bold":true}}`。

## 改完必跑 check_document

正文里看不出"字号被我弄花了"或"标题跳级了"。
`check_document` 的 `font_size_variety` / `heading_level_skip` 就是查这个的；
报了 error 就修，修完再跑一遍，别急着说"已完成"。规则清单见 `word_review`。

{{OPS}}

{{FIELDS}}
