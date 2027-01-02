// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.CompilerServices;
using OutlookAI.Build;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>One reason a live test cannot be shown to write nothing, with the call chain that reaches it.</summary>
/// <param name="Chain">From the test (or its fixture) to the offending call, outermost first.</param>
/// <param name="Reason">What the last link does.</param>
internal sealed record WritePathFinding(IReadOnlyList<string> Chain, string Reason)
{
    public override string ToString() => string.Join(" -> ", Chain) + " :: " + Reason;
}

/// <summary>What one walk covered, so that a test can fail when it covered nothing.</summary>
/// <param name="MethodsWalked">The methods of this assembly it read.</param>
/// <param name="ProductCalls">The members of the product it saw called, each once.</param>
internal sealed record WritePathWalk(IReadOnlyList<WritePathFinding> Findings, int MethodsWalked, IReadOnlyCollection<string> ProductCalls);

/// <summary>
/// Whether a live test can reach a write: in its own body, or in what xunit runs for it, which is its class's
/// constructor and teardown and those of its fixtures.
/// <para>
/// It reads the compiled code of this assembly, from the test on, and follows every call, so also lambdas, local
/// functions, <c>Lazy</c> factories and async and iterator methods. A call of an interface or virtual method that is
/// declared here is followed into every implementation here. What it finds:
/// </para>
/// <list type="bullet">
/// <item>The write guard (<see cref="LiveStoreWriteGuard"/>, <see cref="StoreWriteAllowlist.Assert"/>): every allowed
/// write to a mailbox asks it first, so reaching it is reaching a write.</item>
/// <item>A member of the product that is not on <see cref="ReadOnlyProductApi"/>, the list of those that change
/// nothing. The walk stops there, because inside the product a read and a write share helpers, and only a value at run
/// time tells them apart.</item>
/// <item>The name of an MCP tool that <see cref="McpToolWriteClassification"/> has as
/// <see cref="McpToolEffect.Writes"/>.</item>
/// <item>A change to a COM object through <c>dynamic</c>: a property that is set, or a call of one of
/// <see cref="MutatingComMembers"/>.</item>
/// <item>A write to the registry through <c>Microsoft.Win32</c>.</item>
/// </list>
/// <para>
/// What it does not see: the body of a static constructor (<c>LiveRunOptInTests</c> holds that none runs before the
/// opt-in), a delegate the product made that is called here, a call of an interface of .NET's into a type of ours that
/// the walk never saw made, reflection, and what a process does that a test starts. Behind all of these stand the gates
/// at run time.
/// </para>
/// </summary>
internal static class WritePathAnalyzer
{
    /// <summary>
    /// The names of members that change an item, a folder or the session when they are called through <c>dynamic</c>.
    /// None of them is called where the live tests only read.
    /// </summary>
    internal static readonly HashSet<string> MutatingComMembers = new(StringComparer.OrdinalIgnoreCase)
    {
        "Delete", "PermanentlyDelete", "Save", "SaveAs", "Send", "Move", "Copy", "Display", "Close", "Quit",
        "SendAndReceive", "Reply", "ReplyAll", "Forward", "CreateItem", "MarkAsTask", "ClearTaskFlag",
        "ShowCategoriesDialog", "AddStore", "AddStoreEx", "RemoveStore",

        // A folder, moved or copied.
        "MoveTo", "CopyTo",

        // Contacts and contact groups: the picture, the members, a property written through MAPI, and whatever else
        // changes the item, writes a file, makes another item or opens a window.
        "AddPicture", "RemovePicture", "AddMember", "AddMembers", "RemoveMember", "RemoveMembers",
        "SetProperty", "SetProperties", "DeleteProperty", "DeleteProperties",
        "AddBusinessCard", "AddBusinessCardLogoPicture", "ResetBusinessCard", "SaveBusinessCardImage",
        "ShowBusinessCardEditor", "ShowCheckPhoneDialog", "ShowCheckAddressDialog", "ShowCheckFullNameDialog",
        "ForwardAsBusinessCard", "ForwardAsVcard", "PrintOut",
    };

    private static readonly Assembly Tests = typeof(LiveCollections).Assembly;

    private static readonly Lazy<Type[]> TestTypes = new(Tests.GetTypes);

    private static readonly HashSet<string> ProductAssemblies = new(StringComparer.Ordinal)
    {
        "OutlookAI.Core", "OutlookAI.Core.AddIn", "OutlookAI.McpServer", "OutlookAI.ComHost", "OutlookAI.RemediationTools",
    };

    /// <summary>Walks one test and everything xunit runs around it.</summary>
    public static WritePathWalk Analyze(MethodInfo test)
    {
        ArgumentNullException.ThrowIfNull(test);
        List<(MethodBase Root, string Label)> roots = RootsOf(test);
        return Walk(roots);
    }

    /// <summary>Walks from any methods, as the controls do.</summary>
    public static WritePathWalk Walk(IEnumerable<(MethodBase Root, string Label)> roots)
    {
        HashSet<string> productCalls = new(StringComparer.Ordinal);
        Walker walker = new(roots, assembly => assembly == Tests);
        walker.Run((method, body) =>
        {
            for (int i = 0; i < body.Count; i++)
            {
                IlInstruction instruction = body[i];
                if (instruction.Text != null)
                {
                    if (McpToolWriteClassification.Classify(instruction.Text) == McpToolEffect.Writes
                        && !ReadOnlyProductApi.RefusalOnlyToolNames.ContainsKey(Describe(method)))
                    {
                        walker.Find(method, "names the write-capable MCP tool '" + instruction.Text + "'");
                    }

                    continue;
                }

                MethodBase? target = instruction.Method;
                if (target == null)
                {
                    walker.Find(method, "calls a method the walk could not resolve, so it cannot be shown to write nothing");
                    continue;
                }

                Judge(method, target, body, i);
            }
        });

        return new WritePathWalk(walker.Findings, walker.MethodsWalked, productCalls);

        void Judge(MethodBase caller, MethodBase target, IReadOnlyList<IlInstruction> body, int at)
        {
            Type? declaring = target.DeclaringType;
            Assembly? assembly = declaring?.Assembly;
            if (assembly == Tests)
            {
                string? guard = WriteGuardCall(target);
                if (guard != null)
                {
                    walker.Find(caller, guard);
                    return;
                }

                // Not followed from this caller: a reviewed call whose callee returns first on a machine that refuses
                // every write (ReadOnlyProductApi.GatedTestCalls).
                if (ReadOnlyProductApi.GatedTestCalls.ContainsKey(Describe(caller) + "|" + Describe(target)))
                {
                    return;
                }

                walker.FollowCall(target, caller, TestTypes.Value);
                if (target is ConstructorInfo && declaring != null)
                {
                    foreach (MethodBase teardown in TeardownOf(declaring))
                    {
                        walker.Follow(teardown, caller);
                    }
                }

                return;
            }

            if (IsProduct(assembly))
            {
                string member = ReadOnlyProductApi.KeyOf(target);
                productCalls.Add(member);
                if (!ReadOnlyProductApi.IsReadOnly(target))
                {
                    walker.Find(caller, "calls the product member " + member
                        + ", which is not on ReadOnlyProductApi - a write, or a member nobody has shown to be read-only");
                }

                return;
            }

            string? framework = FrameworkWrite(target, body, at);
            if (framework != null)
            {
                walker.Find(caller, framework);
            }
        }
    }

    /// <summary>
    /// Checks the list: walks inside the product from <paramref name="starts"/> and reports every write it sees there,
    /// which is a line in the audit log (the product writes one for every change it makes), a change to a COM object
    /// through <c>dynamic</c>, a write to the registry, or a file or folder made, written, moved or deleted
    /// (<see cref="FileWrites"/>). A member on <see cref="ReadOnlyProductApi"/> may reach none of them.
    /// </summary>
    public static WritePathWalk WalkProduct(IEnumerable<(MethodBase Root, string Label)> starts)
    {
        Walker walker = new(starts, IsProduct);
        HashSet<string> judgedForFiles = new(StringComparer.Ordinal);
        walker.Run((method, body) =>
        {
            string source = ReadOnlyProductApi.SourceKeyOf(method);
            if (judgedForFiles.Add(source))
            {
                foreach (string call in FileWrites.Value[source].Where(call => !Exempt(source, call)))
                {
                    walker.Find(method, "writes the file system (" + call + ")");
                }
            }

            for (int i = 0; i < body.Count; i++)
            {
                MethodBase? target = body[i].Method;
                if (target == null)
                {
                    continue;
                }

                if (target.DeclaringType?.FullName == "OutlookAI.Core.Audit.AuditLog" && target.Name == "Append")
                {
                    walker.Find(method, "appends an audit line - the product audits every write it makes");
                    continue;
                }

                if (IsProduct(target.DeclaringType?.Assembly))
                {
                    // A reviewed call of a product member that writes, by caller and callee
                    // ("...TrySave|SignatureFiles.WriteFileSafely"). From every other caller it is followed, and its
                    // writes are found.
                    if (!Exempt(source, target.DeclaringType!.Name + "." + target.Name))
                    {
                        walker.FollowCall(target, method, ProductTypes.Value);
                    }

                    continue;
                }

                string? framework = FrameworkWrite(target, body, i);
                if (framework != null && !Exempt(source, Called(target, body, i)))
                {
                    walker.Find(method, framework);
                }
            }
        });

        return new WritePathWalk(walker.Findings, walker.MethodsWalked, Array.Empty<string>());

        // By the source member and what it calls: the name of a member called through dynamic, or the member of .NET that
        // writes a file or the registry ("...TrySave|File.Replace"). So an exemption covers no other member and no other call.
        static bool Exempt(string source, string called) => ReadOnlyProductApi.InProductExemptions.ContainsKey(source + "|" + called);

        // A property that is set has "set " before its name ("...CreateConnection|set CommandTimeout"), and is exempt only
        // where the object is not Outlook's (ReadOnlyLiveTestTests.AnExemptedPropertySet_IsNeverOnOutlook).
        static string Called(MethodBase target, IReadOnlyList<IlInstruction> body, int at) =>
            target.DeclaringType?.FullName == "Microsoft.CSharp.RuntimeBinder.Binder"
                ? (target.Name == "InvokeMember" ? string.Empty : ReadOnlyProductApi.PropertySet) + (BinderMemberName(body, at) ?? "?")
                : target.DeclaringType?.Name + "." + target.Name;
    }

    /// <summary>A walk from method to method: what it read, from where it came there, and what it found on the way.</summary>
    private sealed class Walker
    {
        private readonly Dictionary<MethodBase, (MethodBase? Parent, string Label)> _seen = new();
        private readonly Queue<MethodBase> _queue = new();
        private readonly Func<Assembly?, bool> _inside;

        internal Walker(IEnumerable<(MethodBase Root, string Label)> roots, Func<Assembly?, bool> inside)
        {
            _inside = inside;
            foreach ((MethodBase root, string label) in roots)
            {
                Add(root, null, label);
            }
        }

        internal List<WritePathFinding> Findings { get; } = new();

        internal int MethodsWalked => _seen.Count;

        /// <summary>Gives <paramref name="read"/> each method's body, until nothing is left that was followed.</summary>
        internal void Run(Action<MethodBase, IReadOnlyList<IlInstruction>> read)
        {
            while (_queue.TryDequeue(out MethodBase? method))
            {
                foreach (MethodBase follow in StateMachineOf(method))
                {
                    Follow(follow, method);
                }

                read(method, IlReader.Read(method));
            }
        }

        internal void Follow(MethodBase next, MethodBase from)
        {
            if (_inside(next.DeclaringType?.Assembly))
            {
                Add(next, from, Describe(next));
            }
        }

        /// <summary>Follows a call, and what it can land in among <paramref name="types"/>.</summary>
        internal void FollowCall(MethodBase target, MethodBase from, Type[] types)
        {
            Follow(target, from);
            foreach (MethodBase implementation in ImplementationsOf(target, types))
            {
                Follow(implementation, from);
            }
        }

        internal void Find(MethodBase at, string reason)
        {
            List<string> chain = new();
            for (MethodBase? cursor = at; cursor != null; cursor = _seen[cursor].Parent)
            {
                chain.Add(_seen[cursor].Label);
            }

            chain.Reverse();
            Findings.Add(new WritePathFinding(chain, reason));
        }

        private void Add(MethodBase method, MethodBase? from, string label)
        {
            if (_seen.TryAdd(method, (from, label)))
            {
                _queue.Enqueue(method);
            }
        }
    }

    private static bool IsProduct(Assembly? assembly) => ProductAssemblies.Contains(assembly?.GetName().Name ?? string.Empty);

    /// <summary>
    /// The calls in the product that make, write, move or delete a file or folder, by the member in the source that makes them.
    /// The scanner of <c>Tools/Build/RiskyCalls.cs</c> finds them, as it does for every build, and it knows a stream or a handle
    /// that only reads.
    /// </summary>
    internal static readonly Lazy<ILookup<string, string>> FileWrites = new(() => ProductAssemblies.Select(Assembly.Load)
        .SelectMany(assembly => RiskyCallScanner.Scan(assembly.Location).Sites)
        .Where(site => site.Kind == RiskyKind.File)
        .ToLookup(site => site.Method, site => Short(site.Call), StringComparer.Ordinal));

    /// <summary><c>File.Replace</c> for <c>System.IO.File.Replace</c>; for a constructor the type's name alone.</summary>
    private static string Short(string call)
    {
        string[] parts = call.Replace("'s constructor", string.Empty, StringComparison.Ordinal).Split('.');
        return parts.Length < 2 || call.EndsWith("'s constructor", StringComparison.Ordinal) ? parts[^1] : parts[^2] + "." + parts[^1];
    }

    /// <summary>Every type of the product.</summary>
    internal static readonly Lazy<Type[]> ProductTypes = new(() => ProductAssemblies.Select(Assembly.Load)
        .SelectMany(a =>
        {
            try
            {
                return a.GetTypes();
            }
            catch (ReflectionTypeLoadException e)
            {
                return e.Types.Where(t => t != null).Select(t => t!);
            }
        })
        .ToArray());

    /// <summary>
    /// What xunit runs for one test: the method, its class's constructors and teardown, and those of each fixture.
    /// </summary>
    public static List<(MethodBase Root, string Label)> RootsOf(MethodInfo test)
    {
        Type testClass = test.DeclaringType ?? throw new ArgumentException("a test method needs a class", nameof(test));
        List<(MethodBase, string)> roots = new() { (test, Describe(test)) };

        foreach (MethodBase member in ConstructorsOf(testClass).Concat(TeardownOf(testClass)))
        {
            roots.Add((member, Describe(member)));
        }

        foreach (Type fixture in FixturesOf(testClass))
        {
            foreach (MethodBase member in ConstructorsOf(fixture).Concat(TeardownOf(fixture)))
            {
                roots.Add((member, "fixture " + Describe(member)));
            }
        }

        return roots;
    }

    /// <summary>The fixtures of the class's collection, and those of the class itself.</summary>
    public static IEnumerable<Type> FixturesOf(Type testClass)
    {
        string? collection = testClass.GetCustomAttributesData()
            .Where(a => a.AttributeType == typeof(CollectionAttribute) && a.ConstructorArguments.Count == 1)
            .Select(a => a.ConstructorArguments[0].Value as string)
            .FirstOrDefault(v => v != null);

        IEnumerable<Type> collectionFixtures = Array.Empty<Type>();
        if (collection != null)
        {
            Type? definition = Tests.GetTypes().FirstOrDefault(t => t.GetCustomAttributesData().Any(a =>
                a.AttributeType == typeof(CollectionDefinitionAttribute)
                && a.ConstructorArguments.Count >= 1
                && string.Equals(a.ConstructorArguments[0].Value as string, collection, StringComparison.Ordinal)));
            if (definition != null)
            {
                collectionFixtures = GenericArgumentsOf(definition, typeof(ICollectionFixture<>));
            }
        }

        return collectionFixtures.Concat(GenericArgumentsOf(testClass, typeof(IClassFixture<>))).Distinct();
    }

    private static IEnumerable<Type> GenericArgumentsOf(Type type, Type openInterface)
    {
        return type.GetInterfaces()
            .Where(i => i.IsGenericType && i.GetGenericTypeDefinition() == openInterface)
            .Select(i => i.GetGenericArguments()[0]);
    }

    private static IEnumerable<MethodBase> ConstructorsOf(Type type)
    {
        return type.GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
    }

    /// <summary>
    /// Dispose, DisposeAsync and the two methods of IAsyncLifetime, where a type of ours declares them.
    /// </summary>
    private static IEnumerable<MethodBase> TeardownOf(Type type)
    {
        return type.GetMethods(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
            .Where(m => m.DeclaringType?.Assembly == Tests)
            .Where(m => m.GetParameters().Length == 0)
            .Where(m => m.Name is "Dispose" or "DisposeAsync" or "InitializeAsync"
                || m.Name.EndsWith(".Dispose", StringComparison.Ordinal)
                || m.Name.EndsWith(".DisposeAsync", StringComparison.Ordinal));
    }

    /// <summary>
    /// The <c>MoveNext</c> that the compiler makes of an async or iterator method, which holds its body.
    /// </summary>
    internal static IEnumerable<MethodBase> StateMachineOf(MethodBase method)
    {
        foreach (StateMachineAttribute attribute in method.GetCustomAttributes<StateMachineAttribute>())
        {
            MethodInfo? moveNext = attribute.StateMachineType.GetMethod(
                "MoveNext", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
            if (moveNext != null)
            {
                yield return moveNext;
            }
        }
    }

    /// <summary>
    /// What a call of an interface or virtual member of this assembly can land in, in this assembly.
    /// </summary>
    internal static IEnumerable<MethodBase> ImplementationsOf(MethodBase target) => ImplementationsOf(target, TestTypes.Value);

    /// <summary>What a call of an interface or virtual member can land in among <paramref name="types"/>.</summary>
    private static IEnumerable<MethodBase> ImplementationsOf(MethodBase target, Type[] types)
    {
        if (target is not MethodInfo method || !(method.IsVirtual || method.IsAbstract) || method.DeclaringType!.ContainsGenericParameters)
        {
            yield break;
        }

        Type declaring = method.DeclaringType;
        foreach (Type type in types.Where(t => t.IsClass && !t.IsAbstract && declaring.IsAssignableFrom(t)))
        {
            if (declaring.IsInterface)
            {
                InterfaceMapping map;
                try
                {
                    map = type.GetInterfaceMap(declaring);
                }
                catch (ArgumentException)
                {
                    continue;
                }

                int index = Array.IndexOf(map.InterfaceMethods, method);
                if (index >= 0)
                {
                    yield return map.TargetMethods[index];
                }
            }
            else if (type != declaring)
            {
                foreach (MethodInfo candidate in type.GetMethods(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly))
                {
                    if (candidate.GetBaseDefinition() == method.GetBaseDefinition())
                    {
                        yield return candidate;
                    }
                }
            }
        }
    }

    /// <summary>The members of the write guard.</summary>
    private static string? WriteGuardCall(MethodBase target)
    {
        if (target.DeclaringType == typeof(LiveStoreWriteGuard)
            && target.Name is nameof(LiveStoreWriteGuard.Assert) or nameof(LiveStoreWriteGuard.Writable))
        {
            return "asks the write guard (" + target.Name + ") - every mailbox write does, and only a write does";
        }

        if (target.DeclaringType == typeof(StoreWriteAllowlist) && target.Name == nameof(StoreWriteAllowlist.Assert))
        {
            return "asks the write allowlist to permit a write (StoreWriteAllowlist.Assert)";
        }

        return null;
    }

    /// <summary>
    /// A write through the framework: a change to a COM object through <c>dynamic</c>, or to the registry.
    /// </summary>
    private static string? FrameworkWrite(MethodBase target, IReadOnlyList<IlInstruction> body, int at)
    {
        string type = target.DeclaringType?.FullName ?? string.Empty;
        if (type == "Microsoft.CSharp.RuntimeBinder.Binder")
        {
            if (target.Name is "SetMember" or "SetIndex")
            {
                string member = target.Name == "SetMember" ? " '" + (BinderMemberName(body, at) ?? "?") + "'" : string.Empty;
                return "SETS a property" + member + " on a late-bound (COM) object";
            }

            if (target.Name == "InvokeMember")
            {
                string? member = BinderMemberName(body, at);
                if (member == null || MutatingComMembers.Contains(member))
                {
                    return "calls the late-bound (COM) member '" + (member ?? "?") + "', which changes an item, a folder or the session";
                }
            }

            return null;
        }

        if (type.StartsWith("Microsoft.Win32.Registry", StringComparison.Ordinal)
            && (target.Name is "SetValue" or "DeleteValue" or "CreateSubKey" or "DeleteSubKey" or "DeleteSubKeyTree"))
        {
            return "writes the registry (" + target.DeclaringType!.Name + "." + target.Name + ")";
        }

        return null;
    }

    /// <summary>
    /// The name that a <c>Binder.InvokeMember</c> or <c>SetMember</c> is given: the last text before it that is not the
    /// name of an argument, which goes to <c>CSharpArgumentInfo.Create</c>.
    /// </summary>
    private static string? BinderMemberName(IReadOnlyList<IlInstruction> body, int at)
    {
        for (int i = at - 1; i >= 0; i--)
        {
            IlInstruction candidate = body[i];
            if (candidate.Text == null)
            {
                if (candidate.Method?.DeclaringType?.FullName == "Microsoft.CSharp.RuntimeBinder.Binder")
                {
                    return null;
                }

                continue;
            }

            bool argumentName = i + 1 < body.Count
                && body[i + 1].Method?.DeclaringType?.FullName == "Microsoft.CSharp.RuntimeBinder.CSharpArgumentInfo";
            if (!argumentName)
            {
                return candidate.Text;
            }
        }

        return null;
    }

    internal static string Describe(MethodBase method)
    {
        string type = method.DeclaringType?.Name ?? "?";

        // The compiler's own class for a lambda or an async method goes by the source's name.
        int open = type.IndexOf('<');
        int close = type.IndexOf('>');
        if (open >= 0 && close > open)
        {
            type = (method.DeclaringType?.DeclaringType?.Name ?? string.Empty) + "." + type.Substring(open + 1, close - open - 1);
        }

        return type + "." + method.Name;
    }
}
