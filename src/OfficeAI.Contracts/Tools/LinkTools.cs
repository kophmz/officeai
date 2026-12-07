using System.ComponentModel;
using System.Text.Json.Nodes;

namespace OfficeAI.Contracts.Tools;

/// <summary>
/// 外部链接三件套（P2 / ADR-043）。对应 COM 的
/// <c>Workbook.LinkSources(1)</c> / <c>UpdateLink(name, 1)</c> / <c>BreakLink(name, 1)</c>。
///
/// 三条都是**独立工具而不是 apply_ops 里的 op**：它们作用在整个工作簿上，
/// 没有 A1 地址，也不该跟"一批只做一件事"的写批混在一起。
/// 名字 / 描述 / schema 只在这里定义一次，注册表从 attribute 反射。
/// </summary>

[Tool("read_links", "列出当前工作簿的外部链接（跨工作簿引用）的完整路径。用户问「这表引了哪些外部文件 / 有没有外链 / 链接指向哪」时用它；没有外链时返回空数组，不是错误。")]
public sealed record ReadLinksArgs : IToolArgs
{
    public string? Validate() => null;

    public JsonObject ToWire() => Wire.Obj();
}

[Tool("update_links", "从磁盘上的源文件刷新外部链接的缓存值。source 省略则刷新全部；找不到指定源会如实报错。源工作簿若在同一个 Excel 实例里开着，Excel 会拒绝刷新，需先关掉它再试。", Mutating = true)]
public sealed record UpdateLinksArgs : IToolArgs
{
    [Description("只刷新这一个源，填 read_links 返回的 path；省略则刷新全部。")]
    public string? Source { get; init; }

    public string? Validate() => null;

    public JsonObject ToWire() => Wire.Obj().Put("source", Source);
}

[Tool("break_links", "断开外部链接：所有引用公式会被换成当前缓存的固定值（HasFormula 变 false），Excel 里的链接部件同时移除，不可逆。**这是唯一需要先问人的写操作**——其他写操作（覆盖内容、清空区域、改公式）都直接执行、靠撤销兜底，只有断链是销毁性的、Excel 撤销对它不可靠，所以必须传 confirm=true，不传只回 need_confirm 预览；source 省略则断全部。", Mutating = true)]
public sealed record BreakLinksArgs : IToolArgs
{
    [Description("只断这一个源，填 read_links 返回的 path；省略则断全部。")]
    public string? Source { get; init; }

    [Description("必须传 true 才真的断开（断链不可逆，所以要用户点头）。不传时工具只返回 need_confirm 预览，一个公式都不会改。")]
    public bool? Confirm { get; init; }

    public string? Validate() => null;

    public JsonObject ToWire()
    {
        var wire = Wire.Obj().Put("source", Source);
        wire["confirm"] = Confirm ?? false;
        return wire;
    }
}
