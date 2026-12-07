# 格式（formatting）

## 两个 op 分工

- `set_number_format`：只改**数字显示格式**，`format` 给本地化格式串。
- `format_range`：改字体/填充/对齐/边框，`format` 给对象。

要同时改两者，用两个 op（同一批里可以连用），不要试图用 `format_range` 改数字格式。

## format_range 的字段

```
{"bold":true,"italic":false,"fontSize":11,"fontColor":"#C00000",
 "fill":"#FFF2CC","hAlign":"center","vAlign":"middle","wrapText":true,
 "border":{"edges":"all","style":"thin","color":"#808080"}}
```

- `border` 也可以直接给字符串：`"border":"outside"` 等价于 `{"edges":"outside","style":"thin"}`。
- `edges`：`all` / `outside` / `inside` / `top` / `bottom` / `left` / `right` / `none`。
- `style`：`thin` / `medium` / `thick` / `dashed` / `dotted` / `double` / `none`。
- `hAlign`：`left` / `center` / `right` / `justify`；`vAlign`：`top` / `center` / `bottom`。
- 颜色一律 `#RRGGBB`。

## 一个 op 覆盖一整块

**不要**一格一个 `format_range`。要"表头加粗 + 底色 + 居中"，写一条覆盖 `A1:F1` 的 op：

```
{"op":"format_range","address":"A1:F1",
 "format":{"bold":true,"fill":"#D9E1F2","hAlign":"center"}}
```

逐格设格式的后果不只是慢：改到第 30 格失败时，前 29 格已经变了。

## 数字格式用本地化串

这台宿主是中文环境，认的是 `#,##0.00`、`0.00%`、`¥#,##0.00`、`yyyy"年"m"月"` 这类串，
不要用 en-US 的习惯去拼。不确定就用用户表里已有的格式：先 `read_formats` 读一格，照抄。

常见选择：

| 数据 | 格式串 |
|---|---|
| 金额（元） | `#,##0.00` |
| 带币种 | `¥#,##0.00` |
| 百分比 | `0.00%` |
| 整数工程量 | `#,##0` |
| 日期 | `yyyy-mm-dd` |

## 判断"格式是不是乱了"

用户说"这表看着花了/格式不统一"，先 `check_workbook`，它会给 `inconsistent_format` 与
`inconsistent_visual_format` 两类问题（同列数字格式不一致 / 同列视觉格式混用）。
**先看它报的清单再动手**，不要凭感觉整表重刷一遍——那会把用户有意区分的颜色抹平。

要"照这一块的格式来"，先 `read_formats` 读源区域（只回设过格式的格），再按读到的字段拼 `format_range`。

---

{{OPS}}

{{FIELDS}}
