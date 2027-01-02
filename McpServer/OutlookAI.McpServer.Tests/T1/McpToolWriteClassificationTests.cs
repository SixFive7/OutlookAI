// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using OutlookAI.McpServer.Tools;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds the gate that the tests' MCP client puts before every call. Where a live run may write nothing, the client
/// refuses a tool that is not classified as read-only before it sends it. That covers a write in the server's own
/// process, which <see cref="StoreWriteAllowlist"/>, working in this one, cannot see.
/// <para>
/// Held are three things: every tool that the server declares is classified, so a new one cannot be forgotten; the gate's
/// decision for every posture; and that the client asks the gate before it sends. No server is started and no Outlook is
/// touched: the client here has no process behind it, so a call that the gate lets through fails at the transport.
/// </para>
/// </summary>
public sealed class McpToolWriteClassificationTests
{
    /// <summary>
    /// The read-only tools, written out. One more in this set is one more that may be sent where nothing may be
    /// written, so that takes a change here too.
    /// </summary>
    private static readonly string[] ReadOnlyTools =
    {
        "search", "thread", "read", "list_accounts", "list_folders", "find_folder", "list_signatures", "outlook_health", "audit_log",
        "wait_for_result", "list_contacts", "read_contacts",
    };

    private readonly ITestOutputHelper _output;

    public McpToolWriteClassificationTests(ITestOutputHelper output)
    {
        _output = output;
    }

    // ------------------------------------------------------------------ the classification

    [Fact]
    public void EveryToolTheServerDeclares_IsClassified_AndNothingElseIs()
    {
        List<string> declared = DeclaredToolNames();
        List<string> classified = McpToolWriteClassification.Tools.Keys.OrderBy(n => n, StringComparer.Ordinal).ToList();

        _output.WriteLine("server tools: " + declared.Count + ", classified: " + classified.Count);
        List<string> unclassified = declared.Except(classified, StringComparer.Ordinal).ToList();
        List<string> stale = classified.Except(declared, StringComparer.Ordinal).ToList();

        Assert.True(
            unclassified.Count == 0,
            "The server declares " + string.Join(", ", unclassified.Select(n => "'" + n + "'")) + " and "
            + nameof(McpToolWriteClassification) + ".Tools does not classify it. Add it there with a reason: "
            + nameof(McpToolEffect.ReadOnly) + " ONLY if it changes nothing outside the server process - no mail item or "
            + "folder, no signature, no registry value, no file, nothing on the user's screen - and "
            + nameof(McpToolEffect.Writes) + " otherwise. Until then the read-only machine refuses it (Q74 layer 3).");
        Assert.True(stale.Count == 0, "classified but no longer declared by the server: " + string.Join(", ", stale));

        // A scan that finds nothing would pass both checks above.
        Assert.True(declared.Count >= 21, "found only " + declared.Count + " [McpServerTool] methods - the scan stopped working");
    }

    [Fact]
    public void TheReadOnlySet_IsExactlyTheOneWrittenDownHere()
    {
        Assert.Equal(
            ReadOnlyTools.OrderBy(n => n, StringComparer.Ordinal),
            McpToolWriteClassification.Tools
                .Where(t => t.Value.Effect == McpToolEffect.ReadOnly)
                .Select(t => t.Key)
                .OrderBy(n => n, StringComparer.Ordinal));
    }

    [Fact]
    public void EveryEntry_IsClassifiedOneWayOrTheOther_AndSaysWhy()
    {
        Assert.All(McpToolWriteClassification.Tools, entry =>
        {
            Assert.NotEqual(McpToolEffect.Unclassified, entry.Value.Effect);
            Assert.False(string.IsNullOrWhiteSpace(entry.Value.Why), entry.Key + " carries no reason");
        });
    }

    // ------------------------------------------------------------------ the decision

    public static IEnumerable<object[]> WriteCapableTools()
    {
        return McpToolWriteClassification.Tools
            .Where(t => t.Value.Effect == McpToolEffect.Writes)
            .Select(t => new object[] { t.Key });
    }

    [Theory]
    [MemberData(nameof(WriteCapableTools))]
    public void UnderTheReadOnlyPosture_AWriteCapableToolIsRefused(string tool)
    {
        string? refusal = McpToolWriteClassification.RefusalFor(StdioWritePosture.ReadOnly, tool);

        Assert.NotNull(refusal);
        Assert.StartsWith(McpToolWriteClassification.Refused, refusal, StringComparison.Ordinal);
        Assert.Contains("'" + tool + "'", refusal, StringComparison.Ordinal);
        Assert.Contains("test guest", refusal, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("read_audit_log")]
    [InlineData("SEND")]
    [InlineData("")]
    [InlineData(null)]
    public void UnderTheReadOnlyPosture_AnUnclassifiedToolIsRefused_LikeAWrite(string? tool)
    {
        // A new tool, a misspelled name, a name in the wrong case: none has been shown to change nothing, so none goes
        // out.
        string? refusal = McpToolWriteClassification.RefusalFor(StdioWritePosture.ReadOnly, tool);

        Assert.NotNull(refusal);
        Assert.Contains("not classified at all", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void UnderTheReadOnlyPosture_EveryReadOnlyToolGoesOut()
    {
        Assert.All(ReadOnlyTools, tool => Assert.Null(McpToolWriteClassification.RefusalFor(StdioWritePosture.ReadOnly, tool)));
    }

    [Theory]
    [InlineData(StdioWritePosture.Writable)]
    [InlineData(StdioWritePosture.NotALiveRun)]
    public void UnderAnyOtherPosture_TheGateRefusesNothing(StdioWritePosture posture)
    {
        foreach (string tool in McpToolWriteClassification.Tools.Keys.Append("read_audit_log"))
        {
            Assert.Null(McpToolWriteClassification.RefusalFor(posture, tool));
        }
    }

    // ------------------------------------------------------------------ the client

    [Theory]
    [InlineData("send")]
    [InlineData("new_draft")]
    [InlineData("move_mail")]
    [InlineData("manage_signature")]
    [InlineData("read_audit_log")]
    public async Task OnTheReadOnlyMachine_TheClientRefusesBeforeSending(string tool)
    {
        await using McpStdioClient client = McpStdioClient.Unstarted(StdioWritePosture.ReadOnly, outlookReachingToolsAllowed: true);

        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.CallToolAsync(tool, new { id = "unit" }));

        Assert.StartsWith(McpToolWriteClassification.Refused, refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task OnTheReadOnlyMachine_ARawToolsCallEnvelope_IsRefusedToo()
    {
        // Some live tests build their own envelope and hand it to RoundTripAsync. So the gate sits there, and not in the
        // helpers above it.
        await using McpStdioClient client = McpStdioClient.Unstarted(StdioWritePosture.ReadOnly, outlookReachingToolsAllowed: true);

        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.RoundTripAsync("tools/call", new { name = "discard_draft", arguments = new { id = "unit" } }));
        Assert.StartsWith(McpToolWriteClassification.Refused, refused.Message, StringComparison.Ordinal);

        InvalidOperationException notified = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.NotifyAsync("tools/call"));
        Assert.StartsWith(McpToolWriteClassification.Refused, notified.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(StdioWritePosture.ReadOnly, "read")]
    [InlineData(StdioWritePosture.ReadOnly, "outlook_health")]
    [InlineData(StdioWritePosture.Writable, "send")]
    [InlineData(StdioWritePosture.NotALiveRun, "new_draft")]
    public async Task WhatTheGateLetsThrough_ReachesTheTransport(StdioWritePosture posture, string tool)
    {
        // These pass the gate and fail only because no server process stands behind this client, which also shows that
        // nothing was sent.
        await using McpStdioClient client = McpStdioClient.Unstarted(posture, outlookReachingToolsAllowed: true);

        InvalidOperationException failed = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.CallToolAsync(tool, new { id = "unit" }));

        Assert.DoesNotContain(McpToolWriteClassification.Refused, failed.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TheWriteGate_ComesBeforeTheContactGate()
    {
        // A client that did not declare contact with a mailbox is refused for the write first, the graver of the two
        // reasons.
        await using McpStdioClient client = McpStdioClient.Unstarted(StdioWritePosture.ReadOnly, outlookReachingToolsAllowed: false);

        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.CallToolAsync("send", new { id = "unit" }));
        Assert.StartsWith(McpToolWriteClassification.Refused, refused.Message, StringComparison.Ordinal);

        // And a read-only tool that always reaches Outlook still meets the contact gate.
        InvalidOperationException undeclared = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.CallToolAsync("list_accounts", new { }));
        Assert.Contains(nameof(McpStdioClient.OutlookReachingToolsAllowed), undeclared.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheShippedClient_TakesItsPostureFromTheMachine_NeverFromTheTest()
    {
        // StartAndInitializeAsync is the only way to a client that talks to a server. It has to read
        // LiveWriteAccess.CurrentStdioPosture itself, because a test could hand in a wrong posture. Read from the
        // compiled code.
        MethodInfo start = typeof(McpStdioClient).GetMethod(nameof(McpStdioClient.StartAndInitializeAsync))!;
        Assert.DoesNotContain(start.GetParameters(), p => p.ParameterType == typeof(StdioWritePosture));

        bool readsThePosture = IlReader.WithNestedTypes(typeof(McpStdioClient))
            .SelectMany(IlReader.BodiesOf)
            .SelectMany(IlReader.Read)
            .Any(i => i.Method?.DeclaringType == typeof(LiveWriteAccess)
                && i.Method.Name == "get_" + nameof(LiveWriteAccess.CurrentStdioPosture));
        Assert.True(readsThePosture, "McpStdioClient no longer reads LiveWriteAccess.CurrentStdioPosture");
    }

    [Fact]
    public void NoLiveTestSpawnsTheServer_OutsideTheGatedClient()
    {
        // The gate covers McpStdioClient and what goes through it. A live class that started the server itself would
        // get around it, so none may name the path of the server's program: neither the key in the assembly's metadata
        // nor the client's property for it.
        List<string> problems = new();
        foreach (Type type in typeof(LiveCollections).Assembly.GetTypes().Where(Traits.IsLiveClass))
        {
            if (IlReader.StringsOf(type).Contains("McpServerExePath"))
            {
                problems.Add(type.Name + " names the McpServerExePath metadata key");
            }

            if (IlReader.MethodsNamedBy(type).Any(m => m.DeclaringType == typeof(McpStdioClient)
                && m.Name == "get_" + nameof(McpStdioClient.ServerExePath)))
            {
                problems.Add(type.Name + " reads McpStdioClient.ServerExePath");
            }
        }

        Assert.Empty(problems);
    }

    // ------------------------------------------------------------------ plumbing

    /// <summary>The wire name of every [McpServerTool] method in the server assembly.</summary>
    private static List<string> DeclaredToolNames()
    {
        return typeof(OutlookTools).Assembly.GetTypes()
            .SelectMany(t => t.GetMethods(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance | BindingFlags.DeclaredOnly))
            .SelectMany(m => m.GetCustomAttributesData())
            .Where(a => a.AttributeType.Name == "McpServerToolAttribute")
            .Select(a => a.NamedArguments.FirstOrDefault(n => n.MemberName == "Name").TypedValue.Value as string)
            .Where(name => !string.IsNullOrEmpty(name))
            .Select(name => name!)
            .OrderBy(name => name, StringComparer.Ordinal)
            .ToList();
    }
}
