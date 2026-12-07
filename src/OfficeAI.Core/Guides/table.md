# 表格对象、排序、去重、筛选（table）

## create_table

`{"op":"create_table","address":"A1:F200","style":"TableStyleMedium2"}`

- `address` **必须包含表头行**（第一行会被当成列名）。
- 区域要覆盖所有列；漏掉一列，那一列就在表格外面，筛选和排序都不会带着它走。
- `style` 可省，省略用 Excel 默认样式。常用：`TableStyleMedium2` / `TableStyleLight1` / `TableStyleDark3`。

建了表格之后：结构化引用（`表1[数量]`）就能用了，排序筛选也会跟着表走。

## 表格的行与删除

- `add_table_row`：给表格加一行（继承公式和格式）。
- `delete_table_row`：删**最后一行**（会 need_confirm）。
- `delete_table`：把区域还原成普通单元格区（**数据保留**，只去掉表格对象、样式和筛选）。

`table` 字段填表格对象名；不知道名字时把 `address` 指到表格里任意一格，会自动找到所属表格。

## 排序

```
{"op":"sort","address":"A1:F200","has_header":true,
 "keys":[{"column":3,"ascending":false},{"column":1,"ascending":true}]}
```

- `keys` 按顺序生效，第一个是主键。
- `column` 是**区域内**的 1-based 列号，不是工作表列号。
- `has_header:true` 时首行不参与排序——**表格有表头就必须设**，否则表头会被排到数据中间。
- 区域必须包含**所有列**。只框住要排的那一列，其他列不会跟着动，数据就串行了。

## 去重

`{"op":"remove_duplicates","address":"A1:F200","columns":[1,2],"has_header":true}`

`columns` 是判定重复用的列（区域内 1-based）。只有这几列都相同才算重复，删的是整行。

用户说"把这个表去下重"时，先想清楚**按什么去重**：只按单号，还是按"单号+日期"。
拿不准就问，删错了没有好办法恢复。

## 筛选

- `filter`：在区域上**建立**筛选并给出条件。
- `set_filter_criteria`：改**已有**筛选的条件。
- `clear_filter`：清掉筛选（整表的 AutoFilter 关掉）。

条件对象：

```
{"column":3,"criterion1":">100"}                       // 单条件
{"column":2,"criterion1":"甲","criterion2":"乙","operator":"or"}   // 或
```

- `column` 是区域内 1-based 列号。
- 文本条件支持通配：`=甲*`、`<>*临时*`。
- 数字条件直接写：`>100`、`<=0`、`<>5`。

**筛选之后不要接着写数据**：隐藏行还在，但你看不见它们，写入很容易落到不该落的行。
要写就先 `clear_filter`，写完再筛。

用户问"现在筛的是什么"，用 `read_sheet_features` 的 `filter` 字段，别猜。

---

{{OPS}}

{{FIELDS}}
