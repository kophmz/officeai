# 结构（structure）

## 增删行列

`{"op":"insert_rows","sheet":"明细","at":5,"count":3}` —— 从第 5 行起插 3 行。
列用 `insert_cols` / `delete_cols`，`at` 是 1-based 起始列号。

**这是最容易让一批 op 集体错位的操作**：插删之后，下面所有地址都变了。
所以：

- 结构 op 尽量**单独一批、放最后**；
- 同一批里既有结构改动又有写入时，写入的地址按**批前**状态算（整批先规划后执行），
  你要往新插入的行里写，得自己算出插入后的地址。

删行之前先想清楚：**行里的数据一起没了**，撤销要靠任务级 journal，而 journal 对大区域会截断。

## 工作表

| op | 用途 | 注意 |
|---|---|---|
| `create_sheet` | 新建 | `name` 必填；`position` 给 start / end（默认 end） |
| `rename_sheet` | 改名 | `sheet` 原名、`name` 新名 |
| `copy_sheet` | 整表复制 | 复制到同一工作簿 |
| `move_sheet` | 换位置 | `position` 写 `before:表名` / `after:表名` / `start` / `end` |
| `delete_sheet` | 删表 | 会返回 need_confirm；**表里的数据一起没了** |
| `set_sheet_hidden` | 隐藏/显示 | `hidden`：true 隐藏、false 显示 |
| `protect_sheet` | 保护 | 可带 `password`；保护后很多写入会失败 |

### create_sheet 与写它可以同批，但必须排第一

新建的表是空的，"先读一下新表"没有意义——那会白花一轮。直接建了就往里写：

```
[{"op":"create_sheet","name":"汇总"},
 {"op":"set_values","address":"汇总!A1:C1","values":[["项目","金额","占比"]]}]
```

反过来的顺序（先写再建）一定是 `sheet_not_found`。

### 删表 / 隐藏表前先说清

用户说"把这几个空表清掉"时，先 `list_sheets` 看哪些是空的（有 `used_range` 大小），
把**要删的表名和数据量**列出来给他确认，别直接删。
只剩一张表时不能删（工作簿至少要有一张可见表）。

保护工作表之后你自己的后续写入也会被挡住——`protect_sheet` 之后要写，得先 `unprotect`（没有这个 op 时提醒用户手动解）。

---

{{OPS}}

{{FIELDS}}
