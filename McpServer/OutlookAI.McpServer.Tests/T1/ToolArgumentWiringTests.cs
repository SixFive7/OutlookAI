// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Reflection.Emit;
using System.Text.Json;
using ModelContextProtocol.Server;
using OutlookAI.Build;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every argument of a tool reaches the service, and under its own name. Most are texts side by side, so that cc and bcc could
/// change places, or unread_only be left out, and the program would still build and answer.
/// <para>
/// It follows the compiled call of each tool from its arguments to what takes them: a parameter of the service, or a property
/// of a request. The name there begins with the argument's own, so that after may go into AfterUtc. Of an argument that is an
/// object each property goes its own way, default_for's Scope into DefaultForScope. What is in a list is given to a method of its
/// own, which is called here.
/// </para>
/// </summary>
public sealed class ToolArgumentWiringTests
{
    [Fact]
    public void EveryArgumentOfEveryTool_ReachesTheServiceUnderItsOwnName()
    {
        List<MethodInfo> tools = [.. typeof(OutlookTools).GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Where(m => m.GetCustomAttribute<McpServerToolAttribute>() is { } tool && tool.Name != RunningCalls.WaitTool)];
        Assert.True(tools.Count >= 29, "found only " + tools.Count + " tools that ask the service");

        List<string> faults = [.. tools.SelectMany(tool => FaultsOf(tool))];
        Assert.True(faults.Count == 0, string.Join(Environment.NewLine, faults));
    }

    [Fact]
    public void TwoThatChangePlaces_AndOneLeftOut_AreFound()
    {
        MethodInfo swapped = typeof(ToolArgumentWiringTests).GetMethod(nameof(WithCcAndBccSwapped), BindingFlags.NonPublic | BindingFlags.Static)!;
        Assert.Equal(
            ["WithCcAndBccSwapped gives bcc to cc", "WithCcAndBccSwapped gives cc to bcc", "WithCcAndBccSwapped passes request_read_receipt to nothing"],
            FaultsOf(swapped).Order(StringComparer.Ordinal));

        MethodInfo account = typeof(ToolArgumentWiringTests).GetMethod(nameof(WithTheAccountAsTheProfile), BindingFlags.NonPublic | BindingFlags.Static)!;
        Assert.Equal(
            ["WithTheAccountAsTheProfile gives default_for.Account to DefaultForProfile", "WithTheAccountAsTheProfile passes default_for.Profile to nothing"],
            FaultsOf(account).Order(StringComparer.Ordinal));
    }

    [Fact]
    public void AnEntryOfAList_IsHandedOnWhole_AsAnAssistantWritesIt()
    {
        static T Read<T>(string json) => JsonSerializer.Deserialize<T>(json, OutlookTools.Json)!;

        SignatureTextEdit edit = OutlookTools.ToTextEdit(Read<OutlookTools.TextEditArg>("{\"find\":\"old text\",\"replace\":\"new text\"}"));
        Assert.Equal(("old text", "new text"), (edit.Find, edit.Replace));

        SignaturePictureChange added = OutlookTools.ToPictureChange(Read<OutlookTools.PictureArg>("{\"file\":\"logo.png\",\"path\":\"C:/logo.png\"}"));
        Assert.Equal(("logo.png", "C:/logo.png", false), (added.File, added.Path, added.Remove));
        SignaturePictureChange removed = OutlookTools.ToPictureChange(Read<OutlookTools.PictureArg>("{\"file\":\"image002.png\",\"remove\":true}"));
        Assert.Equal(("image002.png", null, true), (removed.File, removed.Path, removed.Remove));
    }

    private static Func<object> WithCcAndBccSwapped(MailService service, string id, string? cc, string? bcc, bool? request_read_receipt)
    {
        return () => service.UpdateDraft(id, cc: bcc, bcc: cc);
    }

    private static Func<object> WithTheAccountAsTheProfile(MailService service, OutlookTools.DefaultForArg? default_for)
    {
        return () => service.ManageSignature(new ManageSignatureRequest
        {
            DefaultForProfile = default_for?.Account, DefaultForAccount = default_for?.Account, DefaultForScope = default_for?.Scope,
        });
    }

    /// <summary>What is wrong with the way of <paramref name="tool"/>'s arguments, one line for each fault.</summary>
    private static List<string> FaultsOf(MethodInfo tool)
    {
        string[] arguments = [.. tool.GetParameters()
            .Where(p => p.ParameterType != typeof(CancellationToken) && p.ParameterType != typeof(MailService))
            .SelectMany(p => IsObject(p.ParameterType) ? p.ParameterType.GetProperties().Select(property => p.Name + "." + property.Name) : [p.Name!])];
        HashSet<string> arrived = [];
        List<string> faults = [];

        // The lambda that the tool hands on is a method of a class the compiler makes, whose fields are the arguments.
        foreach (MethodInfo lambda in tool.DeclaringType!.GetNestedTypes(BindingFlags.NonPublic)
            .Where(t => t.Name.StartsWith("<>c__DisplayClass", StringComparison.Ordinal))
            .SelectMany(t => t.GetMethods(BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.DeclaredOnly))
            .Where(m => m.Name.StartsWith("<" + tool.Name + ">", StringComparison.Ordinal)))
        {
            foreach ((string to, string[] from) in TakenBy(lambda))
            {
                foreach (string argument in from.Where(arguments.Contains))
                {
                    arrived.Add(argument);
                    if (!to.StartsWith(argument.Replace("_", string.Empty, StringComparison.Ordinal).Replace(".", string.Empty, StringComparison.Ordinal), StringComparison.OrdinalIgnoreCase))
                    {
                        faults.Add(tool.Name + " gives " + argument + " to " + to);
                    }
                }
            }
        }

        faults.AddRange(arguments.Except(arrived).Select(argument => tool.Name + " passes " + argument + " to nothing"));
        return faults;
    }

    /// <summary>Whether an argument is an object of its own, whose properties are written by name.</summary>
    private static bool IsObject(Type type) => type.Name.EndsWith("Arg", StringComparison.Ordinal);

    /// <summary>
    /// The parameters of the service and the properties of its requests that <paramref name="lambda"/> fills, each with the
    /// arguments its value is made of. It goes through the code once, on the way that is taken when no argument is null, and
    /// keeps of every value on the stack the arguments in it.
    /// </summary>
    private static List<(string To, string[] From)> TakenBy(MethodInfo lambda)
    {
        List<(string, string[])> taken = [];
        byte[] il = IlReader.SafeIl(lambda)!;
        Dictionary<int, IlStep> steps = IlWalk.Steps(il).ToDictionary(step => step.Offset);
        List<int> offsets = [.. steps.Keys.Order()];
        Stack<string[]> stack = new();
        Dictionary<int, string[]> locals = [];
        int at = 0;
        while (true)
        {
            IlStep step = steps[at];
            int next = offsets.FirstOrDefault(offset => offset > at);
            string op = step.Op.Name!;
            switch (op)
            {
                case "ret":
                    return taken;
                case "nop":
                    break;
                case "dup":
                    stack.Push(stack.Peek());
                    break;
                case "pop" or "stsfld" or "initobj":
                    stack.Pop();
                    break;
                case "stloc.0" or "stloc.1" or "stloc.2" or "stloc.3" or "stloc.s":
                    locals[Local(il, step)] = stack.Pop();
                    break;
                case "ldloc.0" or "ldloc.1" or "ldloc.2" or "ldloc.3" or "ldloc.s":
                    stack.Push(locals.GetValueOrDefault(Local(il, step), []));
                    break;
                case "ldfld":
                    stack.Push([.. stack.Pop(), lambda.Module.ResolveField(IlWalk.Token(il, step))!.Name]);
                    break;
                case "br" or "br.s":
                    next = Target(il, step);
                    break;
                case "brtrue" or "brtrue.s":
                    stack.Pop();
                    next = Target(il, step);
                    break;
                case "brfalse" or "brfalse.s":
                    stack.Pop();
                    break;
                case "call" or "callvirt" or "newobj":
                    Call(lambda.Module.ResolveMethod(IlWalk.Token(il, step))!, step.Op == OpCodes.Newobj);
                    break;
                default:
                    // What is left only puts one value on the stack: a constant, a static field, a method, the closure itself.
                    Assert.True(
                        step.Op.StackBehaviourPop == StackBehaviour.Pop0 && step.Op.StackBehaviourPush != StackBehaviour.Push0,
                        lambda.Name + " has an instruction this test does not follow: " + op);
                    stack.Push([]);
                    break;
            }

            at = next;
        }

        void Call(MethodBase method, bool makes)
        {
            ParameterInfo[] parameters = method.GetParameters();
            HashSet<string> inIt = [];
            bool takes = method.DeclaringType == typeof(MailService) || method.DeclaringType == typeof(AuditLogAnswers)
                || (method.Name.StartsWith("set_", StringComparison.Ordinal) && method.DeclaringType!.Name.EndsWith("Request", StringComparison.Ordinal));
            foreach (ParameterInfo parameter in parameters.Reverse())
            {
                string[] value = stack.Pop();
                inIt.UnionWith(value);
                if (takes)
                {
                    taken.Add((method.Name.StartsWith("set_", StringComparison.Ordinal) ? method.Name[4..] : parameter.Name!, value));
                }
            }

            if (!method.IsStatic && !makes)
            {
                inIt.UnionWith(stack.Pop());
            }

            if (IsObject(method.DeclaringType!) && method.Name.StartsWith("get_", StringComparison.Ordinal))
            {
                inIt = [.. inIt.Select(argument => argument + "." + method.Name[4..])];
            }

            if (makes || (method is MethodInfo { ReturnType: Type returned } && returned != typeof(void)))
            {
                stack.Push([.. inIt]);
            }
        }
    }

    /// <summary>The number of a local variable: the last character of the instruction's name, or the byte behind it.</summary>
    private static int Local(byte[] il, IlStep step)
    {
        return step.Op.OperandType == OperandType.InlineNone ? step.Op.Name![^1] - '0' : il[step.Operand];
    }

    private static int Target(byte[] il, IlStep step)
    {
        return step.Op.OperandType == OperandType.ShortInlineBrTarget
            ? step.Operand + 1 + (sbyte)il[step.Operand]
            : step.Operand + 4 + BitConverter.ToInt32(il, step.Operand);
    }
}
