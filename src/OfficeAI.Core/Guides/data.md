# 数据规则与元信息（data）

## 条件格式

```
{"op":"conditional_format","address":"C2:C200",
 "rule":{"type":"cell_value","operate":"greater_than","formula":"100","fill":"#FFC7CE","font_color":"#9C0006"}}
```

- `cell_value` 规则：`operate` 取 `greater_than` / `greater_than_or_equal` / `less_than` /
  `less_than_or_equal` / `equal_to` / `not_equal_to` / `between` / `not_between`；
  `between` 要同时给 `formula` 与 `formula2`。
- `contains_text` 规则：`{"type":"contains_text","operate":"contains","text":"临时"}`，
  也支持 `begins_with` / `ends_with` / `does_not_contain`。
- `fill` / `font_color` 是 `#RRGGBB`。

条件格式是"显示规则"，不改数据。用户说"标红超期的""把异常值高亮"时用它，**不要**改单元格的填充色——
那样数据一变颜色就错了，而且用户下次看不出哪些是人工涂的。

`clear_conditional_formats`：清掉区域上的规则（数据不动）。

改之前先 `read_sheet_features` 看现有的规则，别把用户设的规则一起清掉。

## 数据验证（下拉框）

```
{"op":"set_data_validation","address":"B2:B200",
 "validation":{"kind":"list","formula1":"甲,乙,丙","allow_blank":true}}
```

- `kind`：`list`（下拉）/ `whole`（整数）/ `decimal` / `date` / `text_length`。
- 下拉来源两种写法：直接列 `"甲,乙,丙"`，或者指向区域 `"=参数!$A$1:$A$9"`。
- `operator` + `formula1` + `formula2` 用于数值区间，如 `{"kind":"whole","operator":"between","formula1":"0","formula2":"100"}`。
- `prompt` 会变成输入提示。

同一格只能有一条验证规则，新加的会替换旧的（工具会先删再加）。

用户说"这一列让人从下拉里选"就是它。比在批注里写"只能填甲乙丙"管用。

## 批注

`{"op":"set_note","address":"D5","text":"按 2024 版定额调整"}` —— 加批注；`text` 给空串就是删批注。

批注是给**人**看的，不参与计算。要"解释这一列怎么来的"，批注比在表里插一行说明更合适。

## 超链接

`{"op":"set_hyperlink","address":"A2","url":"https://example.com","text":"规范原文"}`

也能链到本工作簿的某处：`url` 给 `"汇总!B2"`。同一个格只保留一条链接（新链接会替换旧的）。

## 定义的名称

```
{"op":"add_defined_name","name":"综合单价","refers_to":"=参数!$B$2"}
{"op":"delete_defined_name","name":"综合单价"}
```

`refers_to` 要以 `=` 开头，绝对引用（`$B$2`）更稳——相对引用会跟着当前单元格漂。

公式里用名称（`=数量*综合单价`）比写死 `参数!$B$2` 好读得多，改参数也只改一处。
用户表里已经有名称时先 `read_sheet_features` 看有哪些，别重名。

---

{{OPS}}

{{FIELDS}}
