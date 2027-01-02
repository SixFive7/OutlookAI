// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// xunit's traits and attribute arguments, for the tests that make a list of the other tests. Read as
/// <see cref="CustomAttributeData"/>, because <see cref="TraitAttribute"/> has no property for its name or its value.
/// </summary>
internal static class Traits
{
    /// <summary>
    /// Every value of the trait <paramref name="name"/> on a test, from every place where xunit reads it: the assembly, the
    /// method and the one it overrides, the class and its bases.
    /// </summary>
    public static IReadOnlyList<string> ValuesOf(Type testClass, MethodInfo test, string name)
    {
        IEnumerable<CustomAttributeData> attributes = testClass.Assembly.GetCustomAttributesData().Concat(test.GetCustomAttributesData());
        MethodInfo overridden = test.GetBaseDefinition();
        if (overridden != test)
        {
            attributes = attributes.Concat(overridden.GetCustomAttributesData());
        }

        for (Type? type = testClass; type != null; type = type.BaseType)
        {
            attributes = attributes.Concat(type.GetCustomAttributesData());
        }

        return Values(attributes, name);
    }

    /// <summary>The same for a test in the class that declares it.</summary>
    public static IReadOnlyList<string> ValuesOf(MethodInfo test, string name)
    {
        return ValuesOf(test.DeclaringType!, test, name);
    }

    /// <summary>The values of the trait <paramref name="name"/> that stand on this class or this method itself.</summary>
    public static IReadOnlyList<string> ValuesOn(MemberInfo member, string name)
    {
        return Values(member.GetCustomAttributesData(), name);
    }

    /// <summary>Whether a run with the filter <c>Category=Live</c> takes this test.</summary>
    public static bool IsLive(Type testClass, MethodInfo test)
    {
        return ValuesOf(testClass, test, "Category").Contains("Live", StringComparer.Ordinal);
    }

    /// <summary>Whether <paramref name="type"/> is a class marked <c>Category=Live</c> itself.</summary>
    public static bool IsLiveClass(Type type)
    {
        return type.IsClass && ValuesOn(type, "Category").Contains("Live", StringComparer.Ordinal);
    }

    /// <summary>Every class of this assembly with a live test, whether the trait stands on the class or on a method.</summary>
    public static IReadOnlyList<Type> LiveClasses()
    {
        return typeof(Traits).Assembly.GetTypes()
            .Where(t => t.IsClass && !t.IsAbstract)
            .Where(t => IsLiveClass(t) || TestsIn(t).Any(m => IsLive(t, m)))
            .OrderBy(t => t.FullName, StringComparer.Ordinal)
            .ToList();
    }

    /// <summary>The tests that <paramref name="type"/> itself declares.</summary>
    public static IEnumerable<MethodInfo> TestsIn(Type type)
    {
        return type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)
            .Where(m => m.GetCustomAttributes(typeof(FactAttribute), inherit: true).Length > 0);
    }

    /// <summary>
    /// The string argument of the first attribute with this type name (such as <c>CollectionAttribute</c>) on
    /// <paramref name="type"/> that takes exactly one; null when there is none.
    /// </summary>
    public static string? SingleAttributeArgument(Type type, string attributeName)
    {
        return type.GetCustomAttributesData()
            .Where(a => string.Equals(a.AttributeType.Name, attributeName, StringComparison.Ordinal))
            .Where(a => a.ConstructorArguments.Count == 1)
            .Select(a => a.ConstructorArguments[0].Value as string)
            .FirstOrDefault(value => value != null);
    }

    private static List<string> Values(IEnumerable<CustomAttributeData> attributes, string name)
    {
        return attributes
            .Where(a => a.AttributeType == typeof(TraitAttribute) && a.ConstructorArguments.Count == 2)
            .Where(a => string.Equals(a.ConstructorArguments[0].Value as string, name, StringComparison.Ordinal))
            .Select(a => a.ConstructorArguments[1].Value as string)
            .Where(value => value != null)
            .Select(value => value!)
            .ToList();
    }
}
