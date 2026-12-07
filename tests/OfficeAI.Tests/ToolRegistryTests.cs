using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Core.Tools;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// schema 从 record 生成，所以这些断言同时也是"契约没被改坏"的护栏。
/// 重点不是字段存在，而是**必填性和 additionalProperties 与实现一致**——
/// schema 说 false 而实现容忍未知字段，模型就会一直踩同一个坑。
/// </summary>
public sealed class ToolRegistryTests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private static JsonObject Parameters(string tool)
    {
        var schema = Registry.BuildFunctionSchemas().Single(n => n!["function"]!["name"]!.GetValue<string>() == tool);
        return (JsonObject)schema!["function"]!["parameters"]!;
    }

    [Fact]
    public void read_range的schema从record生成()
    {
        var parameters = Parameters("read_range");
        var props = (JsonObject)parameters["properties"]!;

        Assert.Equal("object", parameters["type"]!.GetValue<string>());
        Assert.Equal(["address", "max_rows", "offset", "sheet"], props.Select(p => p.Key).Order().ToArray());

        Assert.Equal("string", props["sheet"]!["type"]!.GetValue<string>());
        Assert.Equal("string", props["address"]!["type"]!.GetValue<string>());
        Assert.Equal("integer", props["max_rows"]!["type"]!.GetValue<string>());
        Assert.Equal("integer", props["offset"]!["type"]!.GetValue<string>());

        // 每个字段都必须带人话说明，否则模型只能靠字段名猜
        foreach (var (name, node) in props)
        {
            Assert.False(string.IsNullOrWhiteSpace(node!["description"]!.GetValue<string>()), $"{name} 缺 description");
        }
    }

    [Fact]
    public void 全可选的工具不出现required()
    {
        Assert.False(Parameters("read_range").ContainsKey("required"),
            "ReadRangeArgs 全是可空属性，required 数组不该出现");
    }

    [Fact]
    public void additionalProperties为false与实现一致()
    {
        Assert.False(Parameters("read_range")["additionalProperties"]!.GetValue<bool>());
    }

    [Fact]
    public void 未知工具返回invalid_args()
    {
        var error = Registry.TryBind("read_rnage", new JsonObject(), out var bound);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
        Assert.Contains("read_range", error.Suggestion);   // 报错要带上正确名字，模型才能自己修
        Assert.Null(bound);
    }

    [Fact]
    public void 字段名拼错必须被拒收而不是静默忽略()
    {
        var error = Registry.TryBind("read_range", new JsonObject { ["max_row"] = 10 }, out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
        Assert.Contains("max_row", error.Message);
        Assert.Contains("max_rows", error.Suggestion);
    }

    [Fact]
    public void 类型不对返回invalid_args()
    {
        var error = Registry.TryBind("read_range", new JsonObject { ["max_rows"] = "abc" }, out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(5001)]
    public void max_rows越界被拦(int value)
    {
        var error = Registry.TryBind("read_range", new JsonObject { ["max_rows"] = value }, out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
        Assert.Contains("max_rows", error.Message);
    }

    [Fact]
    public void 绑定成功后默认值被填进wire参数()
    {
        var error = Registry.TryBind("read_range", new JsonObject { ["sheet"] = "Sheet1" }, out var bound);

        Assert.Null(error);
        Assert.NotNull(bound);

        var wire = bound!.ToWire();
        // 默认值只在 C# 定义一次，窗格收到的就是填好的值，不再由 JS 猜 500
        Assert.Equal(500, wire["max_rows"]!.GetValue<int>());
        Assert.Equal(0, wire["offset"]!.GetValue<int>());
        Assert.Equal("Sheet1", wire["sheet"]!.GetValue<string>());
        // 没给的字段不许出现在 wire 里（null 省略），否则窗格要区分"没给"和"给了 null"
        Assert.False(wire.ContainsKey("address"));
    }

    [Fact]
    public void 显式给的max_rows覆盖默认值()
    {
        Registry.TryBind("read_range", new JsonObject { ["max_rows"] = 20, ["offset"] = 40 }, out var bound);

        var wire = bound!.ToWire();
        Assert.Equal(20, wire["max_rows"]!.GetValue<int>());
        Assert.Equal(40, wire["offset"]!.GetValue<int>());
    }

    [Fact]
    public void args为null当作空对象()
    {
        Assert.Null(Registry.TryBind("read_range", null, out var bound));
        Assert.NotNull(bound);
    }

    [Fact]
    public void args不是对象时报错()
    {
        var error = Registry.TryBind("read_range", JsonValue.Create(3), out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
    }

    [Fact]
    public void 注册的工具清单是稳定的()
    {
        // 加工具必须显式改这里：防止"顺手多注册一个"让模型的上下文预算悄悄变大。
        // 27 个 = ADR-024 之后 Excel 侧清单 + undo（Host=any）+ P2 外链三件套（ADR-043）。
        // 旧断言是 Bridge 那份 13 个的清单——那时测试测的根本不是加载项跑的那套。
        Assert.Equal(
            ["aggregate_range", "apply_ops", "break_links", "check_workbook", "clear_range", "export_pdf",
             "export_sheet", "find_cells", "get_cell_meta", "get_layout", "get_workbook_context", "list_sheets",
             "load_guide", "read_attachment", "read_formats", "read_links", "read_range", "read_selection",
             "read_sheet_features", "read_used_range", "select_range", "set_formula", "trace_dependents",
             "trace_precedents", "undo", "update_links", "write_range"],
            Registry.ForHost(ToolHosts.Excel).Select(t => t.Name).Order().ToArray());

        // Word 侧。它**绝不能出现在 Excel 会话里**：
        // 两套寻址（A1 vs 段落索引）混在一起，模型必然拿错的那套去改。
        // 写工具叫 word_apply_ops 而不是 apply_ops：工具名全局唯一，而两套 op 词表不一样
        // ADR-034 之后 load_guide 是 Host=any：Word 也有自己的 5 份按需指南。
        // ADR-051 起 read_attachment 也改成 Host=any：Word 能读附件了（Core 同一份实现）。
        Assert.Equal(
            ["check_document", "list_comments", "load_guide", "read_attachment", "read_blocks",
             "read_document", "undo", "word_apply_ops", "word_probe"],
            Registry.ForHost(ToolHosts.Word).Select(t => t.Name).Order().ToArray());

        // undo 是**两个宿主唯一共有的写工具**：撤销这件事不该分宿主。
        // 但它绝不能把宿主专属的东西带过去——它只有 task_id / confirm 两个字段。
        Assert.Contains("undo", Registry.ForHost(ToolHosts.Excel).Select(t => t.Name));
        Assert.Contains("undo", Registry.ForHost(ToolHosts.Word).Select(t => t.Name));

        // 反向也要成立：Excel 会话里看不见任何 Word 工具
        Assert.DoesNotContain(Registry.ForHost(ToolHosts.Excel), t => t.Name is "word_apply_ops" or "read_document");

        Assert.Empty(Registry.ForHost("powerpoint"));
    }

    [Fact]
    public void apply_ops的commit_mode是枚举而不是bool()
    {
        var props = (JsonObject)Parameters("apply_ops")["properties"]!;
        var commitMode = props["commit_mode"]!;

        Assert.Equal("string", commitMode["type"]!.GetValue<string>());
        Assert.Equal(["atomic", "best_effort"],
            ((JsonArray)commitMode["enum"]!).Select(n => n!.GetValue<string>()).ToArray());

        // 两个 bool（如 atomic + each_own_undo）会产生非法组合，所以必须是枚举
        Assert.False(props.ContainsKey("atomic"));
        Assert.False(props.ContainsKey("merge_undo_group"));
    }

    [Fact]
    public void apply_ops的dry_run默认false()
    {
        var error = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_values",
                ["address"] = "A1",
                ["values"] = new JsonArray(new JsonArray(1)),
            }),
        }, out var bound);

        Assert.Null(error);
        var wire = bound!.ToWire();

        // ADR-025：默认就是执行。安全网在工具内部——规划失败整批不执行，覆盖先要 need_confirm，
        // 不靠"模型每次都很乖地先预演一遍"。
        Assert.False(wire["dry_run"]!.GetValue<bool>());
        Assert.Equal("atomic", wire["commit_mode"]!.GetValue<string>());
        Assert.False(wire["confirm"]!.GetValue<bool>());
    }

    [Theory]
    [InlineData("pivot_style")]
    [InlineData("query_refresh")]
    [InlineData("slicer_style")]
    [InlineData("doc_properties")]
    public void 黑名单op被拒且错误码是op_rejected(string op)
    {
        var error = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject { ["op"] = op, ["address"] = "A1" }),
        }, out var bound);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.OpRejected, error!.Code);
        Assert.Contains(op, error.Message);
        Assert.Null(bound);
    }

    [Fact]
    public void 未知op是invalid_args而不是op_rejected()
    {
        var error = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject { ["op"] = "read_range", ["address"] = "A1" }),
        }, out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
        Assert.Contains("读操作", error.Suggestion);
    }

    [Fact]
    public void op缺必填字段被拒()
    {
        var noAddress = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_values",
                ["values"] = new JsonArray(new JsonArray(1)),
            }),
        }, out _);
        Assert.Equal(ErrorCodes.InvalidArgs, noAddress!.Code);
        Assert.Contains("address", noAddress.Message);

        var noValues = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject { ["op"] = "set_values", ["address"] = "A1" }),
        }, out _);
        Assert.Contains("values", noValues!.Message);
    }

    [Fact]
    public void 非法commit_mode被拒()
    {
        var error = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_values",
                ["address"] = "A1",
                ["values"] = new JsonArray(new JsonArray(1)),
            }),
            ["commit_mode"] = "each_own_undo",
        }, out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
    }

    [Theory]
    [InlineData("insert_rows")]
    [InlineData("delete_rows")]
    [InlineData("insert_cols")]
    [InlineData("delete_cols")]
    [InlineData("create_sheet")]
    [InlineData("rename_sheet")]
    [InlineData("set_number_format")]
    [InlineData("merge")]
    [InlineData("unmerge")]
    public void 结构格式op通过预检(string op)
    {
        var args = op switch
        {
            "insert_rows" or "delete_rows" or "insert_cols" or "delete_cols" =>
                new JsonObject { ["op"] = op, ["sheet"] = "Sheet1", ["at"] = 1, ["count"] = 2 },
            "create_sheet" => new JsonObject { ["op"] = op, ["name"] = "草稿" },
            "rename_sheet" => new JsonObject { ["op"] = op, ["sheet"] = "Sheet1", ["name"] = "数据" },
            "set_number_format" => new JsonObject { ["op"] = op, ["address"] = "A1", ["format"] = "#,##0.00" },
            _ => new JsonObject { ["op"] = op, ["address"] = "A1:B2" },
        };

        var error = Registry.TryBind("apply_ops", new JsonObject { ["ops"] = new JsonArray(args) }, out var bound);

        Assert.Null(error);
        Assert.NotNull(bound);
    }

    [Fact]
    public void 插删行列的at和count必须至少是1()
    {
        var atZero = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "insert_rows",
                ["sheet"] = "Sheet1",
                ["at"] = 0,
                ["count"] = 1,
            }),
        }, out _);
        Assert.Equal(ErrorCodes.InvalidArgs, atZero!.Code);
        Assert.Contains("1-based", atZero.Message);

        var noCount = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "delete_cols",
                ["sheet"] = "Sheet1",
                ["at"] = 3,
            }),
        }, out _);
        Assert.Contains("count", noCount!.Message);
    }

    [Fact]
    public void op内部拼错字段会被拒收()
    {
        // STJ 默认会静默丢掉未知字段，然后报"缺 address"——模型会以为字段名对、只是值有问题
        var error = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_values",
                ["addres"] = "A1",
                ["values"] = new JsonArray(new JsonArray(1)),
            }),
        }, out _);

        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
        Assert.Contains("ops[0].addres", error.Message);
    }

    [Fact]
    public void ops的schema里每个字段都有说明()
    {
        var ops = (JsonObject)Parameters("apply_ops")["properties"]!;
        var items = (JsonObject)ops["ops"]!["items"]!;
        var props = (JsonObject)items["properties"]!;

        Assert.Equal("object", items["type"]!.GetValue<string>());
        Assert.False(items["additionalProperties"]!.GetValue<bool>());
        Assert.Contains("at", props.Select(p => p.Key));
        Assert.Contains("count", props.Select(p => p.Key));
        Assert.Contains("name", props.Select(p => p.Key));
        Assert.Contains("format", props.Select(p => p.Key));

        foreach (var (name, node) in props)
        {
            Assert.False(string.IsNullOrWhiteSpace(node!["description"]!.GetValue<string>()),
                $"ops[].{name} 缺 description");
        }
    }

    [Fact]
    public void set_number_format要字符串而format_range要对象()
    {
        // 同一个 format 字段两种形态，必须分开验
        var asString = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_number_format",
                ["address"] = "A1",
                ["format"] = "#,##0.00",
            }),
        }, out _);
        Assert.Null(asString);

        var wrongShape = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_number_format",
                ["address"] = "A1",
                ["format"] = new JsonObject { ["bold"] = true },
            }),
        }, out _);
        Assert.Equal(ErrorCodes.InvalidArgs, wrongShape!.Code);
        Assert.Contains("本地化格式串", wrongShape.Message);
    }

    [Fact]
    public void format_range的格式字段是封闭集合()
    {
        var ok = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "format_range",
                ["address"] = "A1",
                ["format"] = new JsonObject { ["bold"] = true, ["fill"] = "#FFFF00" },
            }),
        }, out _);
        Assert.Null(ok);

        var bad = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "format_range",
                ["address"] = "A1",
                ["format"] = new JsonObject { ["underline"] = true },
            }),
        }, out _);
        Assert.Equal(ErrorCodes.InvalidArgs, bad!.Code);
        Assert.Contains("underline", bad.Message);
    }

    [Fact]
    public void set_col_width要正宽度和1based列号()
    {
        var bad = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_col_width",
                ["sheet"] = "S",
                ["columns"] = new JsonArray(0),
                ["width"] = 10,
            }),
        }, out _);
        Assert.Contains("≥ 1", bad!.Message);

        var noWidth = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "set_col_width",
                ["sheet"] = "S",
                ["columns"] = new JsonArray(1),
            }),
        }, out _);
        Assert.Contains("width", noWidth!.Message);
    }

    [Fact]
    public void sort的keys与order有校验()
    {
        var noKeys = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject { ["op"] = "sort", ["address"] = "A1:B3" }),
        }, out _);
        Assert.Contains("keys", noKeys!.Message);

        var badOrder = Registry.TryBind("apply_ops", new JsonObject
        {
            ["ops"] = new JsonArray(new JsonObject
            {
                ["op"] = "sort",
                ["address"] = "A1:B3",
                ["keys"] = new JsonArray(new JsonObject { ["col"] = 1, ["order"] = "up" }),
            }),
        }, out _);
        Assert.Contains("asc", badOrder!.Suggestion);
    }

    [Fact]
    public void sort的keys在schema里是展开的对象数组()
    {
        var ops = (JsonObject)Parameters("apply_ops")["properties"]!;
        var items = (JsonObject)ops["ops"]!["items"]!;
        var keys = (JsonObject)items["properties"]!["keys"]!;

        Assert.Equal("array", keys["type"]!.GetValue<string>());
        var keyItems = (JsonObject)keys["items"]!;
        Assert.Equal("object", keyItems["type"]!.GetValue<string>());
        Assert.Equal(["col"], ((JsonArray)keyItems["required"]!).Select(n => n!.GetValue<string>()).ToArray());
    }

    [Fact]
    public void 复制去重替换的必填校验()
    {
        JsonObject Batch(JsonObject op) => new() { ["ops"] = new JsonArray(op) };

        var noSheet = Registry.TryBind("apply_ops",
            Batch(new JsonObject { ["op"] = "copy_sheet" }), out _);
        Assert.Contains("sheet", noSheet!.Message);

        var noColumns = Registry.TryBind("apply_ops",
            Batch(new JsonObject { ["op"] = "remove_duplicates", ["address"] = "A1:B3" }), out _);
        Assert.Contains("columns", noColumns!.Message);

        var zeroColumn = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "remove_duplicates",
            ["address"] = "A1:B3",
            ["columns"] = new JsonArray(0),
        }), out _);
        Assert.Contains("≥ 1", zeroColumn!.Message);

        var emptyFind = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "find_replace",
            ["address"] = "A1",
            ["find"] = "",
            ["replace"] = "x",
        }), out _);
        Assert.Contains("find", emptyFind!.Message);

        // replace 缺失与 replace 为空串是两件事：后者表示"删除匹配内容"
        var missingReplace = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "find_replace",
            ["address"] = "A1",
            ["find"] = "旧",
        }), out _);
        Assert.Contains("replace", missingReplace!.Message);

        var emptyReplaceOk = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "find_replace",
            ["address"] = "A1",
            ["find"] = "旧",
            ["replace"] = "",
        }), out _);
        Assert.Null(emptyReplaceOk);
    }

    [Fact]
    public void filter的校验()
    {
        JsonObject Batch(JsonObject op) => new() { ["ops"] = new JsonArray(op) };

        var noColumn = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "filter",
            ["address"] = "A1:B3",
            ["filter"] = new JsonObject { ["criterion1"] = ">50" },
        }), out _);
        Assert.Contains("column", noColumn!.Message);

        var badCol = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "filter",
            ["address"] = "A1:B3",
            ["filter"] = new JsonObject { ["column"] = 0, ["criterion1"] = ">50" },
        }), out _);
        Assert.Contains("column", badCol!.Message);

        // 给了第二个条件就必须给连接方式，否则宿主行为不确定
        var noOperator = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "filter",
            ["address"] = "A1:B3",
            ["filter"] = new JsonObject { ["column"] = 1, ["criterion1"] = ">1", ["criterion2"] = "<9" },
        }), out _);
        Assert.Contains("operator", noOperator!.Message);

        var unknown = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "filter",
            ["address"] = "A1:B3",
            ["filter"] = new JsonObject { ["column"] = 1, ["criterion1"] = ">1", ["col"] = 2 },
        }), out _);
        Assert.Contains("col", unknown!.Message);
    }

    [Fact]
    public void create_table的样式必须是内置名()
    {
        JsonObject Batch(JsonObject op) => new() { ["ops"] = new JsonArray(op) };

        var ok = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "create_table",
            ["address"] = "A1:B3",
            ["style"] = "TableStyleMedium2",
        }), out _);
        Assert.Null(ok);

        var bad = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "create_table",
            ["address"] = "A1:B3",
            ["style"] = "蓝色表格",
        }), out _);
        Assert.Contains("TableStyle", bad!.Suggestion);
    }

    [Fact]
    public void create_chart的类型在封闭集合里()
    {
        JsonObject Batch(JsonObject op) => new() { ["ops"] = new JsonArray(op) };

        Assert.Null(Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "create_chart",
            ["address"] = "A1:B3",
            ["chart_type"] = "ColumnClustered",
        }), out _));

        var bad = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "create_chart",
            ["address"] = "A1:B3",
            ["chart_type"] = "柱状图",
        }), out _);
        Assert.Contains("chart_type", bad!.Message);
        Assert.Contains("ColumnClustered", bad.Suggestion);

        var badSeries = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "create_chart",
            ["address"] = "A1:B3",
            ["chart_type"] = "Pie",
            ["series_by"] = "diagonal",
        }), out _);
        Assert.Contains("series_by", badSeries!.Message);
    }

    [Fact]
    public void conditional_format只支持两种规则类型()
    {
        JsonObject Batch(JsonObject op) => new() { ["ops"] = new JsonArray(op) };

        Assert.Null(Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "conditional_format",
            ["address"] = "A1:A9",
            ["rule"] = new JsonObject
            {
                ["type"] = "cell_value",
                ["operate"] = "greater_than",
                ["formula"] = "100",
                ["fill"] = "#FFC7CE",
            },
        }), out _));

        // 边界必须说清楚：数据条没实现，不能假装支持
        var dataBar = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "conditional_format",
            ["address"] = "A1:A9",
            ["rule"] = new JsonObject { ["type"] = "data_bar" },
        }), out _);
        Assert.Contains("cell_value", dataBar!.Suggestion);

        // operator 用下划线写法，映射到宿主的 PascalCase
        var badOperate = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "conditional_format",
            ["address"] = "A1:A9",
            ["rule"] = new JsonObject { ["type"] = "cell_value", ["operate"] = "bigger", ["formula"] = "1" },
        }), out _);
        Assert.Contains("greater_than", badOperate!.Suggestion);

        // 规则对象也是封闭集合
        var extraField = Registry.TryBind("apply_ops", Batch(new JsonObject
        {
            ["op"] = "conditional_format",
            ["address"] = "A1:A9",
            ["rule"] = new JsonObject
            {
                ["type"] = "contains_text",
                ["operate"] = "contains",
                ["text"] = "待定",
                ["colour"] = "#FF0000",
            },
        }), out _);
        Assert.Contains("colour", extraField!.Message);
    }

    [Fact]
    public void 空ops被拒()
    {
        var error = Registry.TryBind("apply_ops", new JsonObject { ["ops"] = new JsonArray() }, out _);

        Assert.NotNull(error);
        Assert.Contains("不能为空", error!.Message);
    }

    [Fact]
    public void get_cell_meta的address是必填()
    {
        var required = (JsonArray)Parameters("get_cell_meta")["required"]!;
        Assert.Equal(["address"], required.Select(n => n!.GetValue<string>()).ToArray());
    }

    [Fact]
    public void 每个工具都满足契约最低要求()
    {
        // 这条不针对某个工具：新加工具时它会自动把漏写 description 的字段抓出来
        foreach (var tool in Registry.All)
        {
            var parameters = Parameters(tool.Name);
            Assert.False(parameters["additionalProperties"]!.GetValue<bool>(), tool.Name);
            Assert.False(string.IsNullOrWhiteSpace(parameters["type"]!.GetValue<string>()), tool.Name);

            var props = (JsonObject)parameters["properties"]!;

            // 无参工具是合法的（word_probe 就是纯查询：要探的能力由宿主决定，不该让模型填）。
            // 之前这里断言"至少要有一个参数"，加了探针之后才发现那是把"大多数工具"当成了"全部工具"。
            if (props.Count == 0) continue;

            foreach (var (name, node) in props)
            {
                Assert.False(
                    string.IsNullOrWhiteSpace(node!["description"]!.GetValue<string>()),
                    $"{tool.Name}.{name} 缺 description");
                Assert.True(node["type"] is not null, $"{tool.Name}.{name} 缺 type");
            }
        }
    }

    [Theory]
    [InlineData("read_range", 500)]
    [InlineData("read_used_range", 500)]
    [InlineData("get_cell_meta", 50)]   // 元数据每格一条，默认只回 50 行
    public void 分页默认值按工具区分(string tool, int expected)
    {
        // read_used_range 不接受 address，给它反而会被拒收——这本身也是一条契约
        var args = tool == "read_used_range" ? new JsonObject() : new JsonObject { ["address"] = "A1:B2" };

        Assert.Null(Registry.TryBind(tool, args, out var bound));
        Assert.Equal(expected, bound!.ToWire()["max_rows"]!.GetValue<int>());
        Assert.Equal(0, bound.ToWire()["offset"]!.GetValue<int>());
    }

    [Fact]
    public void list_sheets默认包含隐藏表()
    {
        Assert.Null(Registry.TryBind("list_sheets", new JsonObject(), out var bound));
        Assert.True(bound!.ToWire()["include_hidden"]!.GetValue<bool>());
    }

    [Fact]
    public void 生成的schema是合法json()
    {
        var json = Registry.BuildFunctionSchemas().ToJsonString();

        using var doc = JsonDocument.Parse(json);

        // tools 按名字排序，[0] 是 get_cell_meta——别再硬编码某个工具的位置
        Assert.Equal(Registry.All.Count, doc.RootElement.GetArrayLength());
        foreach (var item in doc.RootElement.EnumerateArray())
        {
            var fn = item.GetProperty("function");
            Assert.False(string.IsNullOrWhiteSpace(fn.GetProperty("name").GetString()));
            Assert.False(string.IsNullOrWhiteSpace(fn.GetProperty("description").GetString()));
            Assert.Equal("object", fn.GetProperty("parameters").GetProperty("type").GetString());
        }
    }

    [Fact]
    public void 可以只导出指定工具()
    {
        var only = Registry.BuildFunctionSchemas(["read_range"]);

        Assert.Single(only);
        Assert.Equal("read_range", only[0]!["function"]!["name"]!.GetValue<string>());
    }

    [Fact]
    public void 按宿主生成的schema互不串味()
    {
        var excelNames = Names(Registry.BuildFunctionSchemas(host: ToolHosts.Excel));
        var wordNames = Names(Registry.BuildFunctionSchemas(host: ToolHosts.Word));

        Assert.Contains("read_range", excelNames);
        Assert.DoesNotContain("read_document", excelNames);
        Assert.DoesNotContain("word_probe", excelNames);

        Assert.Contains("read_document", wordNames);
        Assert.Contains("read_blocks", wordNames);
        Assert.DoesNotContain("read_range", wordNames);

        // 不传 host = 全部（调试与 /api/tools 的默认行为）
        Assert.Equal(Registry.All.Count, Names(Registry.BuildFunctionSchemas()).Count);
    }

    [Fact]
    public void Word读工具的入参在schema里说清了寻址方式()
    {
        var doc = Registry.BuildFunctionSchemas(host: ToolHosts.Word)
            .Single(n => n!["function"]!["name"]!.GetValue<string>() == "read_blocks");

        var props = doc!["function"]!["parameters"]!["properties"]!.AsObject();
        Assert.Contains("paragraphs", props.Select(p => p.Key));
        Assert.Contains("from", props.Select(p => p.Key));
        Assert.Contains("to", props.Select(p => p.Key));
    }

    [Fact]
    public void 发给模型的清单必须等于ForHost_含any宿主()
    {
        /* 这条钉的是**线上那条路**：模型手里那份 tools 就是 BuildFunctionSchemas 发出去的。
         * 它曾经自己比 `Host == host`，把 Host=any 的 `undo` 筛掉了——
         * 而上面的清单断言走 ForHost（认识 any），于是"测试全绿、模型看不到撤销"。
         * 同一件事有两处判据，就一定会这样漂。 */
        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            var sent = Names(Registry.BuildFunctionSchemas(host: host)).Order().ToArray();
            var expected = Registry.ForHost(host).Select(t => t.Name).Order().ToArray();

            Assert.Equal(expected, sent);
            Assert.Contains("undo", sent);
        }
    }

    [Fact]
    public void 未知工具的报错清单必须等于ForHost_不手写第二份()
    {
        /* ExcelTools / WordTools 的 default 分支都调 Registry.UnknownTool(host, name)。
         * 以前各自手写一份：Excel 那份漏了后加的 undo（诊断端点一直报 23），
         * Word 那份只列 4 个读工具，模型写错名字时看不到写批、体检和撤销。 */
        foreach (var host in new[] { ToolHosts.Excel, ToolHosts.Word })
        {
            var envelope = Registry.UnknownTool(host, "no_such_tool");
            Assert.False(envelope.Ok);
            Assert.Equal(ErrorCodes.InvalidArgs, envelope.Code);

            var expected = Registry.ForHost(host).Select(t => t.Name).Order().ToArray();
            var listed = envelope.Suggestion!.Substring("当前只有 ".Length).Split(" / ").Order().ToArray();
            Assert.Equal(expected, listed);
            Assert.Contains("undo", listed);
        }
    }

    private static List<string> Names(JsonArray schema) =>
        [.. schema.Select(n => n!["function"]!["name"]!.GetValue<string>())];
}
