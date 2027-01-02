// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.CompilerServices;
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

    private static readonly HashSet<string> ProductAssemblies = new(StringComparer.Ordinal)
    {
        "OutlookAI.Core", "OutlookAI.McpServer", "OutlookAI.ComHost", "OutlookAI.RemediationTools",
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
        Dictionary<MethodBase, (MethodBase? Parent, string Label)> seen = new();
        Queue<MethodBase> queue = new();
        List<WritePathFinding> findings = new();
        HashSet<string> productCalls = new(StringComparer.Ordinal);

        foreach ((MethodBase root, string label) in roots)
        {
            if (seen.TryAdd(root, (null, label)))
            {
                queue.Enqueue(root);
            }
        }

        while (queue.Count > 0)
        {
            MethodBase method = queue.Dequeue();
            foreach (MethodBase follow in StateMachineOf(method))
            {
                Enqueue(follow, method);
            }

            IReadOnlyList<IlInstruction> body = IlReader.Read(method);
            for (int i = 0; i < body.Count; i++)
            {
                IlInstruction instruction = body[i];
                if (instruction.Text != null)
                {
                    if (McpToolWriteClassification.Classify(instruction.Text) == McpToolEffect.Writes
                        && !ReadOnlyProductApi.RefusalOnlyToolNames.ContainsKey(Describe(method)))
                    {
                        findings.Add(Finding(method, "names the write-capable MCP tool '" + instruction.Text + "'"));
                    }

                    continue;
                }

                MethodBase? target = instruction.Method;
                if (target == null)
                {
                    findings.Add(Finding(method, "calls a method the walk could not resolve, so it cannot be shown to write nothing"));
                    continue;
                }

                Judge(method, target, body, i);
            }
        }

        return new WritePathWalk(findings, seen.Count, productCalls);

        void Judge(MethodBase caller, MethodBase target, IReadOnlyList<IlInstruction> body, int at)
        {
            Type? declaring = target.DeclaringType;
            Assembly? assembly = declaring?.Assembly;
            if (assembly == Tests)
            {
                string? guard = WriteGuardCall(target);
                if (guard != null)
                {
                    findings.Add(Finding(caller, guard));
                    return;
                }

                // Not followed from this caller: a reviewed call whose callee returns first on a machine that refuses
                // every write (ReadOnlyProductApi.GatedTestCalls).
                if (ReadOnlyProductApi.GatedTestCalls.ContainsKey(Describe(caller) + "|" + Describe(target)))
                {
                    return;
                }

                Enqueue(target, caller);
                foreach (MethodBase implementation in ImplementationsOf(target))
                {
                    Enqueue(implementation, caller);
                }

                if (target is ConstructorInfo && declaring != null)
                {
                    foreach (MethodBase teardown in TeardownOf(declaring))
                    {
                        Enqueue(teardown, caller);
                    }
                }

                return;
            }

            string name = assembly?.GetName().Name ?? string.Empty;
            if (ProductAssemblies.Contains(name))
            {
                string member = ReadOnlyProductApi.KeyOf(target);
                productCalls.Add(member);
                if (!ReadOnlyProductApi.IsReadOnly(target))
                {
                    findings.Add(Finding(caller, "calls the product member " + member
                        + ", which is not on ReadOnlyProductApi - a write, or a member nobody has shown to be read-only"));
                }

                return;
            }

            string? framework = FrameworkWrite(target, body, at);
            if (framework != null)
            {
                findings.Add(Finding(caller, framework));
            }
        }

        void Enqueue(MethodBase next, MethodBase from)
        {
            if (next.DeclaringType?.Assembly != Tests)
            {
                return;
            }

            if (seen.TryAdd(next, (from, Describe(next))))
            {
                queue.Enqueue(next);
            }
        }

        WritePathFinding Finding(MethodBase at, string reason)
        {
            List<string> chain = new();
            MethodBase? cursor = at;
            int guardRail = 0;
            while (cursor != null && guardRail++ < 200)
            {
                (MethodBase? parent, string label) = seen[cursor];
                chain.Add(label);
                cursor = parent;
            }

            chain.Reverse();
            return new WritePathFinding(chain, reason);
        }
    }

    /// <summary>
    /// Checks the list: walks inside the product from <paramref name="starts"/> and reports every write it sees there,
    /// which is a line in the audit log (the product writes one for every change it makes), a change to a COM object
    /// through <c>dynamic</c>, a write to the registry, or a file written, moved or deleted (<see cref="FileWrite"/>
    /// says which of those it sees). A member on <see cref="ReadOnlyProductApi"/> may reach none of them.
    /// </summary>
    public static WritePathWalk WalkProduct(IEnumerable<(MethodBase Root, string Label)> starts)
    {
        Dictionary<MethodBase, (MethodBase? Parent, string Label)> seen = new();
        Queue<MethodBase> queue = new();
        List<WritePathFinding> findings = new();
        foreach ((MethodBase root, string label) in starts)
        {
            if (seen.TryAdd(root, (null, label)))
            {
                queue.Enqueue(root);
            }
        }

        while (queue.Count > 0)
        {
            MethodBase method = queue.Dequeue();
            foreach (MethodBase follow in StateMachineOf(method))
            {
                Enqueue(follow, method);
            }

            IReadOnlyList<IlInstruction> body = IlReader.Read(method);
            for (int i = 0; i < body.Count; i++)
            {
                MethodBase? target = body[i].Method;
                if (target == null)
                {
                    continue;
                }

                if (target.DeclaringType?.FullName == "OutlookAI.Core.Audit.AuditLog" && target.Name == "Append")
                {
                    findings.Add(Finding(method, "appends an audit line - the product audits every write it makes"));
                    continue;
                }

                string name = target.DeclaringType?.Assembly.GetName().Name ?? string.Empty;
                if (ProductAssemblies.Contains(name))
                {
                    // A reviewed call of a product member that writes, by caller and callee
                    // ("...TrySave|SignatureManager.WriteFileSafely"). From every other caller it is followed, and its
                    // writes are found.
                    if (ReadOnlyProductApi.InProductExemptions.ContainsKey(
                        ReadOnlyProductApi.SourceKeyOf(method) + "|" + target.DeclaringType!.Name + "." + target.Name))
                    {
                        continue;
                    }

                    Enqueue(target, method);
                    foreach (MethodBase implementation in ProductImplementationsOf(target))
                    {
                        Enqueue(implementation, method);
                    }

                    continue;
                }

                string? framework = FrameworkWrite(target, body, i) ?? FileWrite(target);
                if (framework != null && !Exempt(method, target, body, i))
                {
                    findings.Add(Finding(method, framework));
                }
            }
        }

        return new WritePathWalk(findings, seen.Count, Array.Empty<string>());

        static bool Exempt(MethodBase method, MethodBase target, IReadOnlyList<IlInstruction> body, int at)
        {
            // By the source member and what it calls: the name of a member called through dynamic, or the member of
            // .NET that writes a file or the registry ("...TrySave|File.Replace"). So an exemption covers no other
            // member and no other call. A property that is set has "set " before its name ("...CreateConnection|set
            // CommandTimeout"), and is exempt only where the object is not Outlook's
            // (ReadOnlyLiveTestTests.AnExemptedPropertySet_IsNeverOnOutlook).
            string called;
            if (target.DeclaringType?.FullName == "Microsoft.CSharp.RuntimeBinder.Binder")
            {
                if (target.Name is not ("InvokeMember" or "SetMember"))
                {
                    return false;
                }

                called = (target.Name == "SetMember" ? ReadOnlyProductApi.PropertySet : string.Empty)
                    + (BinderMemberName(body, at) ?? "?");
            }
            else
            {
                called = target.DeclaringType?.Name + "." + target.Name;
            }

            string key = ReadOnlyProductApi.SourceKeyOf(method) + "|" + called;
            return ReadOnlyProductApi.InProductExemptions.ContainsKey(key);
        }

        void Enqueue(MethodBase next, MethodBase from)
        {
            string name = next.DeclaringType?.Assembly.GetName().Name ?? string.Empty;
            if (ProductAssemblies.Contains(name) && seen.TryAdd(next, (from, Describe(next))))
            {
                queue.Enqueue(next);
            }
        }

        WritePathFinding Finding(MethodBase at, string reason)
        {
            List<string> chain = new();
            MethodBase? cursor = at;
            int guardRail = 0;
            while (cursor != null && guardRail++ < 200)
            {
                (MethodBase? parent, string label) = seen[cursor];
                chain.Add(label);
                cursor = parent;
            }

            chain.Reverse();
            return new WritePathFinding(chain, reason);
        }
    }

    /// <summary>
    /// A file written, moved, copied or deleted through <c>File</c>, <c>Directory</c> or <c>FileInfo</c>. Not seen: a
    /// <c>FileStream</c> or <c>StreamWriter</c> that writes, a folder that is made, and a file opened through Windows
    /// itself.
    /// </summary>
    private static string? FileWrite(MethodBase target)
    {
        string type = target.DeclaringType?.FullName ?? string.Empty;
        if ((type == "System.IO.File" && (target.Name.StartsWith("Write", StringComparison.Ordinal)
                || target.Name.StartsWith("Append", StringComparison.Ordinal)
                || target.Name is "Delete" or "Move" or "Copy" or "Replace" or "Create" or "CreateText"))
            || (type == "System.IO.Directory" && target.Name is "Delete" or "Move")
            || (type == "System.IO.FileInfo" && target.Name is "Delete" or "MoveTo" or "CopyTo" or "Create" or "CreateText"))
        {
            return "writes the file system (" + target.DeclaringType!.Name + "." + target.Name + ")";
        }

        return null;
    }

    /// <summary>What a call of an interface or virtual member of the product can land in, in the product.</summary>
    private static IEnumerable<MethodBase> ProductImplementationsOf(MethodBase target)
    {
        if (target is not MethodInfo method || !(method.IsVirtual || method.IsAbstract))
        {
            yield break;
        }

        Type declaring = method.DeclaringType!;
        if (declaring.ContainsGenericParameters)
        {
            yield break;
        }

        foreach (Type type in ProductTypes.Value.Where(t => t.IsClass && !t.IsAbstract && !t.ContainsGenericParameters))
        {
            if (declaring.IsInterface)
            {
                if (!declaring.IsAssignableFrom(type))
                {
                    continue;
                }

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
            else if (type != declaring && declaring.IsAssignableFrom(type))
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

    private static readonly Lazy<Type[]> ProductTypes = new(() => AppDomain.CurrentDomain.GetAssemblies()
        .Where(a => ProductAssemblies.Contains(a.GetName().Name ?? string.Empty))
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
    internal static IEnumerable<MethodBase> ImplementationsOf(MethodBase target)
    {
        if (target is not MethodInfo method || !(method.IsVirtual || method.IsAbstract))
        {
            yield break;
        }

        Type declaring = method.DeclaringType!;
        foreach (Type type in Tests.GetTypes().Where(t => t.IsClass && !t.IsAbstract))
        {
            if (declaring.IsInterface)
            {
                if (!declaring.IsAssignableFrom(type) || declaring.ContainsGenericParameters)
                {
                    continue;
                }

                InterfaceMapping map = type.GetInterfaceMap(declaring);
                int index = Array.IndexOf(map.InterfaceMethods, method);
                if (index >= 0)
                {
                    yield return map.TargetMethods[index];
                }
            }
            else if (type != declaring && declaring.IsAssignableFrom(type))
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
