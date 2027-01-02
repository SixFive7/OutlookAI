// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Reflection.Emit;
using OutlookAI.Build;

namespace OutlookAI.McpServer.Tests;

/// <summary>One instruction of a method body that the static checks care about.</summary>
/// <param name="Op">The opcode.</param>
/// <param name="Method">The method a call, callvirt, newobj, ldftn or ldvirtftn names; null otherwise or when it cannot be resolved.</param>
/// <param name="Text">The string an ldstr pushes; null otherwise.</param>
/// <param name="Field">The field an ldfld, ldsfld, ldflda, ldsflda, stfld or stsfld names - only in a
/// <see cref="IlReader.Read(MethodBase, bool)"/> that asked for fields; null otherwise.</param>
/// <param name="Offset">Where the instruction starts in the method's bytes.</param>
internal readonly record struct IlInstruction(OpCode Op, MethodBase? Method, string? Text, FieldInfo? Field = null, int Offset = 0);

/// <summary>
/// Reads compiled method bodies, for the T1 tests that hold what the code does: which methods it calls, which delegates it
/// makes, which texts it uses. It goes from instruction to instruction (<see cref="IlWalk"/>, which the build's check of risky
/// calls uses too: Tools/Build/RiskyCalls.cs), because a search over the bytes takes an operand for an instruction, and a test
/// built on that can pass by accident.
/// </summary>
internal static class IlReader
{
    private const BindingFlags Everything = BindingFlags.Public | BindingFlags.NonPublic
        | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;

    /// <summary>
    /// The instructions of <paramref name="method"/> that name a method or push a string, in order. None for a method without
    /// a body (abstract, extern, a member of an interface).
    /// </summary>
    public static IReadOnlyList<IlInstruction> Read(MethodBase method)
    {
        return Read(method, withFields: false);
    }

    /// <summary>
    /// The same, and with <paramref name="withFields"/> the instructions that name a field. Only on request, because
    /// <c>WritePathAnalyzer</c> takes an instruction with neither a method nor a text for a call it could not resolve. A field
    /// that cannot be resolved is left out.
    /// </summary>
    public static IReadOnlyList<IlInstruction> Read(MethodBase method, bool withFields)
    {
        byte[]? il;
        try
        {
            il = method.GetMethodBody()?.GetILAsByteArray();
        }
        catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException or BadImageFormatException)
        {
            il = null;
        }

        if (il == null)
        {
            return Array.Empty<IlInstruction>();
        }

        Type[]? typeArguments = method.DeclaringType is { IsGenericType: true } declaring ? declaring.GetGenericArguments() : null;
        Type[]? methodArguments = method is MethodInfo { IsGenericMethod: true } generic ? generic.GetGenericArguments() : null;

        List<IlInstruction> found = new();
        foreach (IlStep step in IlWalk.Steps(il))
        {
            OpCode op = step.Op;
            int operand = step.Operand;

            if (op == OpCodes.Ldstr)
            {
                string? text;
                try
                {
                    text = method.Module.ResolveString(BitConverter.ToInt32(il, operand));
                }
                catch (ArgumentException)
                {
                    text = null;
                }

                found.Add(new IlInstruction(op, null, text, Offset: step.Offset));
            }
            else if (op.OperandType == OperandType.InlineMethod)
            {
                MethodBase? target;
                try
                {
                    target = method.Module.ResolveMethod(BitConverter.ToInt32(il, operand), typeArguments, methodArguments);
                }
                catch (Exception ex) when (ex is ArgumentException or BadImageFormatException or TypeLoadException)
                {
                    target = null;
                }

                found.Add(new IlInstruction(op, target, null, Offset: step.Offset));
            }
            else if (withFields && op.OperandType == OperandType.InlineField)
            {
                FieldInfo? field;
                try
                {
                    field = method.Module.ResolveField(BitConverter.ToInt32(il, operand), typeArguments, methodArguments);
                }
                catch (Exception ex) when (ex is ArgumentException or BadImageFormatException or TypeLoadException)
                {
                    field = null;
                }

                if (field != null)
                {
                    found.Add(new IlInstruction(op, null, null, field, step.Offset));
                }
            }
        }

        return found;
    }

    /// <summary>
    /// The methods that <paramref name="method"/> calls or constructs, in order, without those that cannot be resolved.
    /// </summary>
    public static List<MethodBase> CalleesOf(MethodBase method)
    {
        return Read(method)
            .Where(i => i.Method != null && (i.Op == OpCodes.Call || i.Op == OpCodes.Callvirt || i.Op == OpCodes.Newobj))
            .Select(i => i.Method!)
            .ToList();
    }

    /// <summary>
    /// Whether <paramref name="method"/> calls the member <paramref name="name"/> of <paramref name="declaring"/> anywhere in
    /// what is written in it, its lambdas included.
    /// </summary>
    public static bool Calls(MethodBase method, Type declaring, string name)
    {
        return BodiesOf(method).SelectMany(CalleesOf).Any(called => called.DeclaringType == declaring && called.Name == name);
    }

    /// <summary>
    /// Every compiled body that holds statements of <paramref name="method"/>: its own, and those the compiler made for the
    /// lambdas and local functions in it and for an async method or an iterator. Their names carry its name between angle
    /// brackets.
    /// </summary>
    public static IEnumerable<MethodBase> BodiesOf(MethodBase method)
    {
        string marker = "<" + method.Name + ">";
        IEnumerable<MethodBase> made = WithNestedTypes(method.DeclaringType!)
            .SelectMany(type => type.Name.Contains(marker, StringComparison.Ordinal)
                ? BodiesOf(type)
                : BodiesOf(type).Where(body => body.Name.Contains(marker, StringComparison.Ordinal)));
        return made.Prepend(method);
    }

    /// <summary>A method body's raw IL, for a caller that reads it itself; null when the runtime gives none.</summary>
    public static byte[]? SafeIl(MethodBase method)
    {
        try
        {
            return method.GetMethodBody()?.GetILAsByteArray();
        }
        catch (Exception ex) when (ex is InvalidOperationException || ex is NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>Every method, constructor and type initializer <paramref name="type"/> declares itself.</summary>
    public static IEnumerable<MethodBase> BodiesOf(Type type)
    {
        IEnumerable<MethodBase> methods = type.GetMethods(Everything).Cast<MethodBase>().Concat(type.GetConstructors(Everything));
        return type.TypeInitializer == null ? methods : methods.Append(type.TypeInitializer);
    }

    /// <summary>
    /// Every string that <paramref name="type"/>'s compiled code uses, with the nested types that the compiler makes: the body
    /// of an async method, an iterator or a lambda is in one of those.
    /// </summary>
    public static HashSet<string> StringsOf(Type type)
    {
        HashSet<string> strings = new(StringComparer.Ordinal);
        foreach (Type each in WithNestedTypes(type))
        {
            foreach (MethodBase body in BodiesOf(each))
            {
                foreach (IlInstruction instruction in Read(body))
                {
                    if (instruction.Text != null)
                    {
                        strings.Add(instruction.Text);
                    }
                }
            }
        }

        return strings;
    }

    /// <summary>Every method <paramref name="type"/>'s compiled code names, nested types included.</summary>
    public static IEnumerable<MethodBase> MethodsNamedBy(Type type)
    {
        return WithNestedTypes(type)
            .SelectMany(BodiesOf)
            .SelectMany(Read)
            .Where(i => i.Method != null)
            .Select(i => i.Method!);
    }

    /// <summary><paramref name="type"/> and every type nested in it, at any depth.</summary>
    public static IEnumerable<Type> WithNestedTypes(Type type)
    {
        yield return type;
        foreach (Type nested in type.GetNestedTypes(BindingFlags.Public | BindingFlags.NonPublic))
        {
            foreach (Type inner in WithNestedTypes(nested))
            {
                yield return inner;
            }
        }
    }
}
