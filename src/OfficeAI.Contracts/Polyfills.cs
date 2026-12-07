#if NET472
// net472 自带 .NET Framework 4.8，没有 C# 11/12 需要的这些支撑类型。
// net10.0 目标下框架自带，整块条件编译掉，避免重复定义（ADR-024 D1 已预告）。
namespace System.Runtime.CompilerServices
{
    /// <summary>让 init 访问器与 record 的 with 表达式能在 net472 编译。</summary>
    internal static class IsExternalInit
    {
    }

    [AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct | AttributeTargets.Field | AttributeTargets.Property,
        AllowMultiple = false, Inherited = false)]
    internal sealed class RequiredMemberAttribute : Attribute
    {
    }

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
    [AttributeUsage(AttributeTargets.Constructor, AllowMultiple = false, Inherited = false)]
    internal sealed class SetsRequiredMembersAttribute : Attribute
    {
    }
}
#endif
