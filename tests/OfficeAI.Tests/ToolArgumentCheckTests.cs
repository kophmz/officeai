using System.Text.Json.Nodes;
using OfficeAI.Contracts.Model;
using OfficeAI.Core.Model;

namespace OfficeAI.Tests;

/// <summary>
/// 工具参数体检。这三种坏参数在线上占绝大多数：被截断、缺必填、数字加了引号。
/// 拦截的意义不是"少报一个错"，而是**让模型下一轮能自己改对**——
/// 所以每条回执都必须说清"缺哪个字段/哪里坏了"，不能只说"参数错误"。
/// </summary>
public sealed class ToolArgumentCheckTests
{
    private static JsonArray Tools() =>
    [
        new JsonObject
        {
            ["type"] = "function",
            ["function"] = new JsonObject
            {
                ["name"] = "write_range",
                ["parameters"] = new JsonObject
                {
                    ["type"] = "object",
                    ["properties"] = new JsonObject
                    {
                        ["range"] = new JsonObject { ["type"] = "string" },
                        ["rows"] = new JsonObject { ["type"] = "integer" },
                        ["frozen"] = new JsonObject { ["type"] = "boolean" },
                    },
                    ["required"] = new JsonArray { "range" },
                },
            },
        },
    ];

    private static ToolCall Call(string args) => new("c1", "write_range", args);

    [Fact]
    public void 缺少必填字段时点名缺哪个()
    {
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call("{\"rows\":5}"));

        Assert.NotNull(verdict.Problem);
        Assert.Contains("缺必填", verdict.Problem!.Message);
        Assert.Contains("range", verdict.Problem.Message);
        Assert.Contains("range", verdict.Problem.Detail["missing"]!.ToJsonString());
    }

    [Fact]
    public void 显式null等同于没给()
    {
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call("{\"range\":null}"));

        Assert.NotNull(verdict.Problem);
        Assert.Contains("range", verdict.Problem!.Message);
    }

    [Fact]
    public void 截断的JSON被判定为截断而不是语法错误()
    {
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call("{\"range\":\"A1:B2\",\"ro"));

        Assert.NotNull(verdict.Problem);
        Assert.Contains("不是合法 JSON", verdict.Problem!.Message);
        Assert.Contains("拆成多次调用", verdict.Problem.Suggestion);
    }

    [Fact]
    public void 参数不是对象时明确要求对象()
    {
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call("[1,2]"));

        Assert.NotNull(verdict.Problem);
        Assert.Contains("JSON 对象", verdict.Problem!.Message);
    }

    [Fact]
    public void 空参数按空对象处理并报缺必填()
    {
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call(""));

        Assert.NotNull(verdict.Problem);
        Assert.Contains("range", verdict.Problem!.Message);
    }

    [Fact]
    public void 数字被加了引号时自动纠正为裸数字()
    {
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call("{\"range\":\"A1\",\"rows\":\"5\",\"frozen\":\"true\"}"));

        Assert.Null(verdict.Problem);
        var args = JsonNode.Parse(verdict.Call.ArgumentsJson)!;
        Assert.Equal(5, args["rows"]!.GetValue<long>());
        Assert.True(args["frozen"]!.GetValue<bool>());
        Assert.Equal("A1", args["range"]!.GetValue<string>());
    }

    [Fact]
    public void 字符串字段不参与转换()
    {
        // "007" 被当数字转会吃掉前导零——那是数据损坏，不是纠正
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call("{\"range\":\"007\"}"));

        Assert.Null(verdict.Problem);
        var args = JsonNode.Parse(verdict.Call.ArgumentsJson)!;
        Assert.Equal("007", args["range"]!.GetValue<string>());
    }

    [Fact]
    public void 合法参数原样返回()
    {
        const string raw = "{\"range\":\"A1\",\"rows\":5}";
        var verdict = ToolArgumentCheck.Inspect(Tools(), Call(raw));

        Assert.Null(verdict.Problem);
        Assert.Equal(raw, verdict.Call.ArgumentsJson);
    }

    [Fact]
    public void 未知工具不在这里拦()
    {
        // registry 找不到工具时会自己报错；两处判据必然漂，所以这里只放行
        var verdict = ToolArgumentCheck.Inspect(Tools(), new ToolCall("c1", "no_such_tool", "坏参数"));

        Assert.Null(verdict.Problem);
    }

    [Fact]
    public void schema为空时不拦()
    {
        var verdict = ToolArgumentCheck.Inspect(null, Call("随便写"));

        Assert.Null(verdict.Problem);
    }
}
