# 行列与版面（layout）

## 列宽 / 行高

- `set_col_width`：`columns` 是 1-based 列号数组，`width` 是**字符宽度**（按默认字体算）。
  这是用户能在界面上看到的那个数字。
- `set_row_height`：`at` 起始行、`count` 行数（默认 1）、`height` 单位是**磅**。

两者单位不同，别看名字像就填同一个数。

"列宽够不够"不要自己量：`check_workbook` 的 `col_too_narrow_probable` 会报被截断的列，
而且那条 warning 里的 `suggest` 就是一条现成的 `set_col_width`（含 sheet / columns / width）——
**原样放进 `ops[]` 提交即可，改完再 check 一次**。这条只是 warning（按文本长度估的，会有误报），
要不要改由用户定，别看到就自动动手。
`get_layout` 给的是原始尺寸，不下"够不够"的结论。

## 隐藏行列

`{"op":"set_rows_hidden","at":5,"count":3,"hidden":true}` —— `hidden:false` 是显示回来。
列用 `set_cols_hidden`。**省略 hidden 等于隐藏**。

用户说"把辅助列收起来"指的是隐藏，不是删除。删了数据就没了，恢复要靠撤销。

## 冻结

`{"op":"freeze_panes","sheet":"汇总","rows":1,"cols":0}` = 冻结首行。
`rows` 是"冻结前多少行"，`cols` 是"冻结前多少列"，`0` 表示那一维不冻结。
要看现在冻在哪：`read_sheet_features` 的 `freeze`。

## 合并

- `merge`：整块合并。`across:true` 表示按行各自合并（每行一段）。
- `unmerge`：拆开。

**合并只保留左上角的内容**，其余格的值会被丢掉（Excel 就是这样）。
所以合并前先确认右上那些格是空的；用户的数据如果散在多个格里，先说清楚再合并。

`check_workbook` 的 `merged_in_table` 会报"数据区里存在合并单元格"——那通常会让排序、筛选、
透视表出问题。要报给用户，不要自作主张拆开。

## 页面设置

`{"op":"set_page_setup","sheet":"汇总","page_setup":{"orientation":"landscape","fit_to_width":1,"print_area":"A1:H60"}}`

字段：`orientation`（portrait / landscape）、`paper_size`（Excel 的 PaperSize 数字，A4=9）、
`fit_to_width` / `fit_to_height`（缩到几页宽/高）、`print_area`、`print_titles`（`$1:$2` 这种重复标题行）。

用户说"打印出来一页放不下"时用它，比让他自己去页面布局里调快。

---

{{OPS}}

{{FIELDS}}
