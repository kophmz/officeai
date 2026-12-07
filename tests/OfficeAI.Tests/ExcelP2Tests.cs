using System;
using System.Linq;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Contracts.Tools;
using OfficeAI.Core.Model;
using OfficeAI.Core.Tools;

namespace OfficeAI.Tests;

/// <summary>
/// P2 / ADR-043 的静态防线：三条新 check 规则、外链三工具、find_cells 的 where/stats。
/// 真机那半在 <c>verify_excel_ops.py</c> 里用 COM 独立读回对账。
///
/// 这里防的还是老毛病——**一处判据、两个调用方**：
/// 规则清单写进提示词、工具 description、detail.rules 三处；where 值域写进契约、
/// 工具 description、提示词三处。任何一处手写第二份，测试就得红。
/// </summary>
public sealed class ExcelP2Tests
{
    private static readonly ToolRegistry Registry = ToolRegistry.CreateDefault();

    private static readonly string[] NewRules =
    [
        "missing_sheet_ref", "broken_defined_name", "chart_range_off_data",
    ];

    private static readonly string[] NewTools =
    [
        "read_links", "update_links", "break_links",
    ];

    [Fact]
    public void 三条新规则都在唯一清单里且Excel共九条()
    {
        var rules = CheckRules.For(ToolHosts.Excel);
        Assert.Equal(9, rules.Length);
        foreach (var rule in NewRules) Assert.Contains(rule, rules);

        // Describe 是给提示词/工具描述用的，不能自己再写一份规则名
        var described = CheckRules.Describe(ToolHosts.Excel);
        Assert.Contains("9 条规则", described);
        foreach (var rule in NewRules) Assert.Contains(rule, described);
    }

    [Fact]
    public void 提示词里的规则清单从CheckRules生成()
    {
        var prompt = Prompts.SystemPrompt;

        Assert.DoesNotContain("{{EXCEL_RULES}}", prompt);
        Assert.Contains(CheckRules.Describe(ToolHosts.Excel), prompt);
        foreach (var rule in NewRules) Assert.Contains(rule, prompt);

        // Word 侧不许被带进来：A1 / 外链 / check 规则名都是 Excel 的世界
        Assert.DoesNotContain("read_links", Prompts.SystemPromptWord);
    }

    [Fact]
    public void check_workbook的description与detail真源同源()
    {
        var descriptor = Registry.Find("check_workbook");
        Assert.NotNull(descriptor);
        Assert.Contains(CheckRules.Describe(ToolHosts.Excel), descriptor!.Description);

        var schema = SentSchemas().Single(n => n!["function"]!["name"]!.GetValue<string>() == "check_workbook");
        Assert.Contains(CheckRules.Describe(ToolHosts.Excel),
            schema!["function"]!["description"]!.GetValue<string>());
    }

    [Fact]
    public void 三条新规则都不给假suggest()
    {
        // 缺表引用/断名称要人给内容，图表源要重设图表；都没有能自动修的 op。
        // ADR-035：与其发一条修不掉的建议，不如不发。
        foreach (var rule in NewRules)
        {
            Assert.Null(OpCatalog.FixFor(ToolHosts.Excel, rule));
        }
    }

    [Fact]
    public void 三个外链工具只在Excel宿主里()
    {
        var excel = Registry.ForHost(ToolHosts.Excel).Select(d => d.Name).ToArray();
        var word = Registry.ForHost(ToolHosts.Word).Select(d => d.Name).ToArray();

        foreach (var tool in NewTools)
        {
            Assert.Contains(tool, excel);
            Assert.DoesNotContain(tool, word);
        }

        // 断开外链不可逆，必须显式确认；刷新与列举反过来是读/常规操作
        Assert.False(Registry.Find("read_links")!.Mutating);
        Assert.True(Registry.Find("update_links")!.Mutating);
        Assert.True(Registry.Find("break_links")!.Mutating);
    }

    [Fact]
    public void 发给模型的清单等于ForHost()
    {
        // 红线 6.3：BuildFunctionSchemas 必须走 ForHost，漏掉 any 宿主或新工具
        // 都会让"模型看得到"与"实际能调"对不上。
        var sent = SentSchemas()
            .Select(n => n!["function"]!["name"]!.GetValue<string>())
            .OrderBy(n => n, StringComparer.Ordinal)
            .ToArray();
        var expected = Registry.ForHost(ToolHosts.Excel)
            .Select(d => d.Name).OrderBy(n => n, StringComparer.Ordinal).ToArray();

        Assert.Equal(expected, sent);
        foreach (var tool in NewTools) Assert.Contains(tool, sent);
    }

    [Fact]
    public void find_cells的where值域只定义一次()
    {
        Assert.Equal(5, FindCellsWhere.All.Length);
        Assert.True(FindCellsWhere.IsValid("formula"));
        Assert.False(FindCellsWhere.IsValid("bogus"));

        var descriptor = Registry.Find("find_cells");
        Assert.Contains(FindCellsWhere.Description, descriptor!.Description);
        Assert.Contains(FindCellsWhere.Description, Prompts.SystemPrompt);
    }

    [Fact]
    public void find_cells省略query时schema没有required()
    {
        var schema = SentSchemas().Single(n => n!["function"]!["name"]!.GetValue<string>() == "find_cells");
        var parameters = schema!["function"]!["parameters"]!;

        // 用 where / stats 时 query 可省；schema 里它就不能还是必填
        Assert.Null(parameters["required"]);
        Assert.Equal("string", parameters["properties"]!["where"]!["type"]!.GetValue<string>());
        Assert.Equal("boolean", parameters["properties"]!["stats"]!["type"]!.GetValue<string>());
    }

    [Fact]
    public void where与stats模式都不需要query()
    {
        Assert.Null(new FindCellsArgs { Where = "formula" }.Validate());
        Assert.Null(new FindCellsArgs { Where = "EMPTY" }.Validate());
        Assert.Null(new FindCellsArgs { Stats = true }.Validate());
        Assert.Null(new FindCellsArgs { Query = "A", QueryType = "regex" }.Validate());

        var wire = new FindCellsArgs { Where = "empty" }.ToWire();
        Assert.Null(wire["query"]);
        Assert.Equal("empty", wire["where"]!.GetValue<string>());
        Assert.False(wire["stats"]!.GetValue<bool>());
    }

    [Fact]
    public void 空参数与非法where都被挡在开流前()
    {
        Assert.NotNull(new FindCellsArgs().Validate());
        Assert.NotNull(new FindCellsArgs { Where = "bogus" }.Validate());
        Assert.NotNull(new FindCellsArgs { QueryType = "bogus", Query = "A" }.Validate());

        var error = Registry.TryBind("find_cells", JsonNode.Parse("""{"where":"bogus"}"""), out _);
        Assert.NotNull(error);
        Assert.Equal(ErrorCodes.InvalidArgs, error!.Code);
    }

    [Fact]
    public void break_links默认不确认且逆转义不到confirm()
    {
        Assert.False(new BreakLinksArgs().ToWire()["confirm"]!.GetValue<bool>());
        Assert.True(new BreakLinksArgs { Confirm = true }.ToWire()["confirm"]!.GetValue<bool>());

        // 夹具也必须按真实语义回 need_confirm，别教会模型"自己替用户确认"
        var descriptor = Registry.Find("break_links");
        Assert.Contains("confirm=true", descriptor!.Description);
    }

    private static System.Text.Json.Nodes.JsonArray SentSchemas() =>
        Registry.BuildFunctionSchemas(host: ToolHosts.Excel);
}
