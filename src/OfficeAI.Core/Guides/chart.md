# 图表与图形（chart）

## create_chart

```
{"op":"create_chart","address":"A1:C13","chart_type":"ColumnClustered","series_by":"columns"}
```

- `address` 是**数据区**，含表头；Excel 会自动把第一行/第一列当分类标签。
- `chart_type`：`ColumnClustered` / `ColumnStacked` / `BarClustered` / `BarStacked` / `Line` /
  `LineMarkers` / `Pie` / `Doughnut` / `Area` / `Scatter`。省略按柱状。
- `series_by`：`rows`（每行一条系列）/ `columns`（每列一条系列）/ `auto`（默认，让 Excel 判断）。
  数据是"每列一个指标"时用 `columns`，是"每行一个指标"时用 `rows`。选错的图会把系列画反。

图表会插在数据区右侧。要指定位置时，先把数据区留出空白，别让图盖住数据。

## 改与删

`edit_chart` 与 `delete_visual` 都要先定位到图表对象：

- `address` 先当**图表对象名**找；
- 找不到就按**锚点单元格**找（图表的左上角落在哪一格）；
- 表上只有一张图时可以不指定。

```
{"op":"edit_chart","address":"H2","chart":{"title":"2026 年工程量","chart_type":"Line"}}
```

`chart` 支持的项：`title`、`chart_type`、`show_legend`。
`delete_visual` 删掉整个图表对象（数据不动）。

改图之前先 `read_sheet_features` 看表上有几个图形、叫什么，别盲指。

## 迷你图

`{"op":"add_sparkline","source":"B2:G2","target":"H2"}` —— 在 H2 里画一条跟随 B2:G2 的小趋势线。

- `source` 是数据区（一行或一列），`target` 是放置格。
- 一列都要加时，逐行来会很多 op；可以先把第一条做好，再用 `fill_range` 往下铺。

迷你图适合"每行一个项目的月度趋势"，比 20 张折线图清楚得多。

## 形状

`{"op":"add_shape","target":"B2","text":"待确认"}` —— 在 B2 位置放一个矩形标注。

用户要"在图上标注一下/框出来"时用它。形状是浮在格子上的，不占单元格内容，删起来也干净。

---

{{OPS}}

{{FIELDS}}
