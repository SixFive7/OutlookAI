// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// Types that newer C# features find by name and that .NET Framework 4.8 does not have. The compiler uses them where it finds
// them; nothing calls them.
//
//   * IsExternalInit: init accessors and records.
//   * RequiredMemberAttribute, CompilerFeatureRequiredAttribute, SetsRequiredMembersAttribute: required members.
//   * CallerArgumentExpressionAttribute: an argument's own text in a guard's message.
//
// What needs the runtime itself, such as default interface members, the compiler refuses on .NET Framework 4.8 whatever is
// declared here. Spans need System.Memory, which the add-in does not reference.
//
// Only the add-in compiles this file, so a file it shares with another project uses none of these features unless that
// project links this file too.

namespace System.Runtime.CompilerServices
{
    internal static class IsExternalInit
    {
    }

    [AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct | AttributeTargets.Field | AttributeTargets.Property, AllowMultiple = false, Inherited = false)]
    internal sealed class RequiredMemberAttribute : Attribute
    {
    }

    [AttributeUsage(AttributeTargets.All, AllowMultiple = true, Inherited = false)]
    internal sealed class CompilerFeatureRequiredAttribute : Attribute
    {
        public const string RefStructs = "RefStructs";
        public const string RequiredMembers = "RequiredMembers";

        public CompilerFeatureRequiredAttribute(string featureName)
        {
            FeatureName = featureName;
        }

        public string FeatureName { get; }

        public bool IsOptional { get; set; }
    }

    [AttributeUsage(AttributeTargets.Parameter, AllowMultiple = false, Inherited = false)]
    internal sealed class CallerArgumentExpressionAttribute : Attribute
    {
        public CallerArgumentExpressionAttribute(string parameterName)
        {
            ParameterName = parameterName;
        }

        public string ParameterName { get; }
    }
}

namespace System.Diagnostics.CodeAnalysis
{
    [AttributeUsage(AttributeTargets.Constructor, AllowMultiple = false, Inherited = false)]
    internal sealed class SetsRequiredMembersAttribute : Attribute
    {
    }
}
