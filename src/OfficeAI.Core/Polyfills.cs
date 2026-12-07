// net472 自带 .NET Framework 4.8，没有这些编译器需要的支撑类型。
// ADR-024 D1 明确写了：record / init / required 需要 polyfill。
namespace System.Runtime.CompilerServices
{
    /// <summary>让 init 访问器与 record 的 with 表达式能在 net472 编译。</summary>
    internal static class IsExternalInit
    {
    }

    /// <summary>C# 11 required 成员需要的标记。</summary>
    [AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct | AttributeTargets.Field | AttributeTargets.Property,
        AllowMultiple = false, Inherited = false)]
    internal sealed class RequiredMemberAttribute : Attribute
    {
    }

    /// <summary>编译器检查 required 成员时需要的特性标记。</summary>
    [AttributeUsage(AttributeTargets.All, AllowMultiple = true, Inherited = false)]
    internal sealed class CompilerFeatureRequiredAttribute : Attribute
    {
        public CompilerFeatureRequiredAttribute(string featureName) => FeatureName = featureName;

        public string FeatureName { get; }

        public bool IsOptional { get; init; }

        public const string RefStructs = "ref structs";
        public const string RequiredMembers = "required members";
    }
}

namespace System.Diagnostics.CodeAnalysis
{
    /// <summary>C# 11 required 成员：编译器要求这个类型存在（哪怕代码里没显式用）。</summary>
    [AttributeUsage(AttributeTargets.Constructor, AllowMultiple = false, Inherited = false)]
    internal sealed class SetsRequiredMembersAttribute : Attribute
    {
    }
}
