// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using Microsoft.Win32;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A live test marked <c>Writes=Nothing</c> reaches no write, as far as the code can show without running it
/// (<see cref="WritePathAnalyzer"/> says where that ends): not in its own body, not in the constructors and teardown of its
/// class and its fixtures, and not through a tool it asks the server for. Such tests are the ones chosen for a run beside a
/// real mailbox in which nothing may be written. When they run, the machine's profile and the write guard stand behind this.
/// <para>
/// Every such test is walked. Every product member the walk may stop at (<see cref="ReadOnlyProductApi"/>) is walked inside
/// the product. And controls, which nothing ever runs, prove that each kind of write is seen, so that this cannot pass by
/// seeing nothing.
/// </para>
/// </summary>
public sealed class ReadOnlyLiveTestTests
{
    private readonly ITestOutputHelper _output;

    public ReadOnlyLiveTestTests(ITestOutputHelper output)
    {
        _output = output;
    }

    [Fact]
    public void EveryWritesNothingTest_ReachesNoWrite_InItsBodyOrItsFixtures()
    {
        List<MethodInfo> carriers = WritesNothingTests().ToList();
        List<WritePathFinding> found = new();
        int walked = 0;
        foreach (MethodInfo test in carriers)
        {
            WritePathWalk walk = WritePathAnalyzer.Analyze(test);
            walked += walk.MethodsWalked;
            found.AddRange(walk.Findings);
        }

        // Each thing once, with one way to it: many tests reach it through the same helper.
        List<string> problems = found.GroupBy(f => f.Reason, StringComparer.Ordinal).Select(g => g.Count() + " time(s): " + g.First()).ToList();
        _output.WriteLine("Writes=Nothing tests: " + carriers.Count + ", method bodies walked: " + walked);
        foreach (string problem in problems)
        {
            _output.WriteLine("PROBLEM " + problem);
        }

        Assert.True(
            problems.Count == 0,
            found.Count + " way(s) a Writes=Nothing test can reach a write, to " + problems.Count + " thing(s). Either the test writes - take the trait "
            + "off, it cannot run on a read-only machine - or it calls a product member nobody has listed as a "
            + "read: list it in ReadOnlyProductApi with its reason, and the in-product walk will check the claim.\n"
            + string.Join("\n", problems));

        // A scan that misses part of the tests, or walks hardly any code, looks in the wrong place. About 70 carry it.
        Assert.True(carriers.Count >= 60, "only " + carriers.Count + " Writes=Nothing tests found");
        Assert.True(walked > carriers.Count * 50, "the walk read only " + walked + " method bodies - it has stopped following calls");
    }

    [Fact]
    public void EveryListedProductMember_ReachesNoWriteInsideTheProduct()
    {
        List<string> problems = new();
        int walked = 0;
        foreach ((string key, List<MethodBase> members) in ListedProductMembers())
        {
            if (members.Count == 0)
            {
                problems.Add(key + ": listed in ReadOnlyProductApi but no such product member exists - a stale entry");
                continue;
            }

            WritePathWalk walk = WritePathAnalyzer.WalkProduct(members.Select(m => (m, key)));
            walked += walk.MethodsWalked;
            problems.AddRange(walk.Findings.Select(f => key + ": " + f));
        }

        _output.WriteLine("product methods walked from the list: " + walked);
        Assert.True(
            problems.Count == 0,
            "A member listed as read-only reaches a write inside the product. Take it off ReadOnlyProductApi - and "
            + "the trait off any test that needs it - or, if the write is not one (a window the session itself owns, "
            + "say), record that as an InProductExemptions entry with its reason.\n" + string.Join("\n", problems.Take(20)));
        Assert.True(walked > 200, "the in-product walk read only " + walked + " method bodies - it has stopped following calls");
    }

    [Fact]
    public void EveryInProductExemption_StillPointsAtRealCode()
    {
        HashSet<string> sources = WritePathAnalyzer.ProductTypes.Value
            .SelectMany(t => t.GetMethods(Everything).Cast<MethodBase>().Concat(t.GetConstructors(Everything)))
            .Select(ReadOnlyProductApi.SourceKeyOf)
            .ToHashSet(StringComparer.Ordinal);

        // The writes to files are found by these names as well. Under a name the walk does not use, one would never be found.
        Assert.All(WritePathAnalyzer.FileWrites.Value, member => Assert.Contains(member.Key, sources));
        foreach (string exemption in ReadOnlyProductApi.InProductExemptions.Keys)
        {
            string source = exemption.Split('|')[0];
            Assert.True(sources.Contains(source), "the exemption '" + exemption + "' names a product member that no longer exists");
        }
    }

    /// <summary>
    /// A property set on a late-bound object is how a mail is changed, so the reviewed ones are named here as well: the only one
    /// sets a time limit on the connection to Windows Search. Before another is added in both places, somebody has to look at
    /// whose object it is.
    /// </summary>
    [Fact]
    public void AnExemptedPropertySet_IsNeverOnOutlook()
    {
        string[] sets = ReadOnlyProductApi.InProductExemptions.Keys
            .Where(key => key.Contains("|" + ReadOnlyProductApi.PropertySet, StringComparison.Ordinal))
            .ToArray();
        Assert.Equal(new[] { "OutlookAI.Core.IndexSearch.AdodbIndexClient.CreateConnection|set CommandTimeout" }, sets);

        // The reviewed one is let through, and the same walk still sees a property set on a mail.
        MethodBase limit = typeof(OutlookAI.Core.IndexSearch.AdodbIndexClient).GetMethod("CreateConnection", Everything)!;
        Assert.Empty(WritePathAnalyzer.WalkProduct(new[] { (limit, "control") }).Findings);

        MethodBase draft = typeof(OutlookAI.Core.Com.OutlookComSession).GetMethod("TryCreateNewDraft", Everything)!;
        Assert.Contains(
            WritePathAnalyzer.WalkProduct(new[] { (draft, "control") }).Findings,
            f => f.Reason.Contains("SETS a property 'Subject'", StringComparison.Ordinal));
    }

    [Fact]
    public void EveryRefusalOnlyToolName_StillPointsAtRealCode()
    {
        foreach (string key in ReadOnlyProductApi.RefusalOnlyToolNames.Keys)
        {
            string[] parts = key.Split('.');
            Assert.Equal(2, parts.Length);
            bool found = typeof(ReadOnlyLiveTestTests).Assembly.GetTypes()
                .Where(t => t.Name == parts[0])
                .SelectMany(t => t.GetMethods(Everything))
                .Any(m => m.Name == parts[1]);
            Assert.True(found, "the refusal-only exemption '" + key + "' names a test-side method that no longer exists");
        }
    }

    [Fact]
    public void EveryGatedTestCall_PointsAtRealCode_AndItsGateComesFirst()
    {
        foreach (string key in ReadOnlyProductApi.GatedTestCalls.Keys)
        {
            string[] members = key.Split('|');
            Assert.Equal(2, members.Length);
            foreach (string member in members)
            {
                string[] parts = member.Split('.');
                Assert.Equal(2, parts.Length);
                bool found = typeof(ReadOnlyLiveTestTests).Assembly.GetTypes()
                    .Where(t => t.Name == parts[0])
                    .SelectMany(t => t.GetMethods(Everything))
                    .Any(m => m.Name == parts[1]);
                Assert.True(found, "the gated call '" + key + "' names a test-side method that no longer exists: " + member);
            }
        }

        // The collection's end returns on a machine that refuses every write before it takes the ends of Outlook, sweeps or
        // restarts anything; only the checks of its arguments come before that.
        string[] lines = SourceText.Lines(SourceText.LiveSource("LiveArtifactSweep"));
        string end = SourceText.CodeOnly(SourceText.MemberBody(lines, "public static void AtCollectionEnd(", "    ", "LiveArtifactSweep"));
        int gate = end.IndexOf("if (LiveWriteAccess.RefusesEveryWrite(settings.MachineProfile))", StringComparison.Ordinal);
        int gateReturn = end.IndexOf("return;", gate < 0 ? 0 : gate, StringComparison.Ordinal);
        Assert.True(gate >= 0, "the collection's end no longer returns on a machine that refuses every write, which its exemption from the walk rests on");
        foreach (string later in new[] { "TakeUnexpectedEnds()", "ProveNoTaggedArtifactRemains(", "Restart(", "LiveStoreWriteGuard" })
        {
            int at = end.IndexOf(later, StringComparison.Ordinal);
            Assert.True(at < 0 || (gateReturn > gate && gateReturn < at), "the collection's end reaches " + later + " before its read-only return");
        }

        string beforeGate = end.Substring(0, gate)
            .Replace("ArgumentNullException.ThrowIfNull(settings);", string.Empty, StringComparison.Ordinal)
            .Replace("ArgumentException.ThrowIfNullOrWhiteSpace(collectionName);", string.Empty, StringComparison.Ordinal)
            .Replace("ArgumentNullException.ThrowIfNull(output);", string.Empty, StringComparison.Ordinal);
        Assert.True(!beforeGate.Contains(';', StringComparison.Ordinal), "the collection's end does something before its read-only return besides checking its arguments: " + beforeGate.Trim());
    }

    [Fact]
    public void Control_AGatedCall_IsFollowedFromAnyOtherCaller()
    {
        // Only the tripwire's call is exempted: a walk that starts at the collection's end itself sees the writes of the sweep
        // behind that return.
        MethodBase atEnd = typeof(LiveArtifactSweep).GetMethod(nameof(LiveArtifactSweep.AtCollectionEnd), Everything)!;
        WritePathWalk walk = WritePathAnalyzer.Walk(new[] { (atEnd, "control") });

        Assert.Contains(walk.Findings, f => f.Reason.Contains("asks the write guard", StringComparison.Ordinal));
    }

    // ------------------------------------------------------------------ controls: each kind of write is seen

    [Fact]
    public void Control_AFileWriteInsideTheProduct_IsSeen_UnlessItIsAReviewedOne()
    {
        // The file with a draft's text is a write nothing exempts; the save of the session registry is a reviewed one.
        MethodBase temporary = typeof(OutlookAI.Core.AddIn.ComposeDocument).GetMethod("WriteTemporaryHtmlFile", Everything)!;
        Assert.Contains(
            WritePathAnalyzer.WalkProduct(new[] { (temporary, "control") }).Findings,
            f => f.Reason.Contains("writes the file system (File.WriteAllText)", StringComparison.Ordinal));

        MethodBase save = typeof(OutlookAI.Core.Com.OutlookSessionRegistry).GetMethod("TrySave", Everything)!;
        Assert.Empty(WritePathAnalyzer.WalkProduct(new[] { (save, "control") }).Findings);

        // The exemption is the registry's alone: the file replace it shares with the signatures is a write on every other path.
        MethodBase replace = typeof(OutlookAI.Core.Services.SignatureFiles).GetMethod("WriteFileSafely", Everything)!;
        Assert.Contains(
            WritePathAnalyzer.WalkProduct(new[] { (replace, "control") }).Findings,
            f => f.Reason.Contains("writes the file system (File.Replace)", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(typeof(OutlookAI.Core.AddIn.ClaudeWorkFolder), "Directory.CreateDirectory")]
    [InlineData(typeof(OutlookAI.Core.Contacts.ContactCopies), "FileStream")]
    [InlineData(typeof(OutlookAI.Core.Audit.AuditLogFile), "Win32File.CreateFileW")]
    public void Control_AFolderThatIsMade_AStreamThatWrites_AndAFileOpenedThroughWindows_AreSeen(Type writer, string call)
    {
        WritePathWalk walk = WritePathAnalyzer.WalkProduct(writer.GetMethods(Everything).Select(m => ((MethodBase)m, m.Name)));

        Assert.Contains(walk.Findings, f => f.Reason == "writes the file system (" + call + ")");
    }

    [Fact]
    public void Control_AStreamThatOnlyReads_IsNoWrite()
    {
        MethodBase opens = typeof(OutlookAI.Core.Audit.AuditLogReader).GetMethod("OpenShared", Everything)!;

        Assert.Empty(WritePathAnalyzer.WalkProduct(new[] { (opens, "control") }).Findings);
    }

    [Theory]
    [InlineData(nameof(Controls.AsksTheWriteGuard), "asks the write guard")]
    [InlineData(nameof(Controls.DraftsThroughTheProduct), "MailService.NewDraft")]
    [InlineData(nameof(Controls.SendsThroughTheServer), "write-capable MCP tool 'send'")]
    [InlineData(nameof(Controls.WritesInsideALambda), "asks the write guard")]
    [InlineData(nameof(Controls.DeletesThroughDynamicCom), "late-bound (COM) member 'Delete'")]
    [InlineData(nameof(Controls.SetsAComProperty), "SETS a property 'Subject'")]
    [InlineData(nameof(Controls.ChangesAContactGroup), "late-bound (COM) member 'AddMember'")]
    [InlineData(nameof(Controls.ChangesAContactsPicture), "late-bound (COM) member 'AddPicture'")]
    [InlineData(nameof(Controls.SetsAMapiProperty), "late-bound (COM) member 'SetProperty'")]
    [InlineData(nameof(Controls.WritesTheRegistry), "writes the registry")]
    [InlineData(nameof(Controls.WritesThroughAnInterface), "asks the write guard")]
    public void Control_EachKindOfWrite_IsSeen(string control, string expected)
    {
        WritePathWalk walk = WritePathAnalyzer.Walk(new[] { ((MethodBase)typeof(Controls).GetMethod(control, Everything)!, control) });

        Assert.Contains(walk.Findings, f => f.Reason.Contains(expected, StringComparison.Ordinal));
    }

    [Fact]
    public void Control_AFixtureThatWrites_IsSeen_ThroughATestThatDoesNothing()
    {
        // A test that only reads, in a collection whose fixture deletes test folders in the hub. The walk has to find the write
        // in the fixture, or such a test would pass here and throw at its fixture where nothing may be written.
        WritePathWalk walk = WritePathAnalyzer.Analyze(typeof(InAWritingCollection).GetMethod(nameof(InAWritingCollection.OnlyReads))!);

        Assert.Contains(walk.Findings, f => f.Chain.Any(link => link.Contains(nameof(LiveMoveArchiveFixture), StringComparison.Ordinal))
            && f.Reason.Contains("asks the write guard", StringComparison.Ordinal));
    }

    [Fact]
    public void Control_ATestThatOnlyReads_InACollectionThatOnlyReads_IsClean()
    {
        WritePathWalk walk = WritePathAnalyzer.Analyze(typeof(InAReadingCollection).GetMethod(nameof(InAReadingCollection.OnlyReads))!);

        Assert.Empty(walk.Findings);
        Assert.True(walk.MethodsWalked > 50, "the walk did not follow the fixture chain");
    }

    [Fact]
    public void Control_TheInProductWalk_SeesTheProductsOwnWrites()
    {
        // Every draft the product makes has its line in the audit log, so the walk from there has to find that write, or the
        // check above passes because it sees nothing.
        MethodBase newDraft = typeof(MailService).GetMethods(Everything).First(m => m.Name == nameof(MailService.NewDraft));
        WritePathWalk walk = WritePathAnalyzer.WalkProduct(new[] { (newDraft, "MailService.NewDraft") });

        Assert.Contains(walk.Findings, f => f.Reason.Contains("audit line", StringComparison.Ordinal));
    }

    // ------------------------------------------------------------------ plumbing

    private const BindingFlags Everything = BindingFlags.Public | BindingFlags.NonPublic
        | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;

    private static IEnumerable<MethodInfo> WritesNothingTests()
    {
        return typeof(LiveCollections).Assembly.GetTypes()
            .Where(t => t.IsClass && !t.IsAbstract)
            .SelectMany(t => t.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly))
            .Where(m => m.GetCustomAttributes(typeof(FactAttribute), inherit: true).Length > 0)
            .Where(m => Traits.ValuesOn(m, LiveRunFilters.WritesTrait).Contains(LiveRunFilters.WritesNothing))
            .OrderBy(m => m.DeclaringType!.FullName + "." + m.Name, StringComparer.Ordinal);
    }

    /// <summary>Every member each list entry stands for: a type's every member, or a name's every overload.</summary>
    private static IEnumerable<(string Key, List<MethodBase> Members)> ListedProductMembers()
    {
        Type[] types = WritePathAnalyzer.ProductTypes.Value;
        foreach (string typeKey in ReadOnlyProductApi.Types.Keys)
        {
            Type? type = types.FirstOrDefault(t => ReadOnlyProductApi.TypeKeyOf(t) == typeKey);
            List<MethodBase> members = type == null
                ? new List<MethodBase>()
                : type.GetMethods(Everything).Cast<MethodBase>().Concat(type.GetConstructors(Everything)).ToList();
            yield return (typeKey, members);
        }

        foreach (string memberKey in ReadOnlyProductApi.Members.Keys)
        {
            // Constructors too, under the key the walk gives them (Type..ctor): to make a service or a gateway is a product call
            // like any other.
            List<MethodBase> members = types
                .SelectMany(t => t.GetMethods(Everything).Cast<MethodBase>().Concat(t.GetConstructors(Everything)))
                .Where(m => ReadOnlyProductApi.KeyOf(m) == memberKey)
                .ToList();
            yield return (memberKey, members);
        }
    }

    // ------------------------------------------------------------------ controls: never constructed, never run

    // Read by the walk and never run: no [Fact], and no runner makes them. Each does one kind of write.

    private static class Controls
    {
        internal static void AsksTheWriteGuard()
        {
            LiveStoreWriteGuard.Writable("hub@example.test", StoreWriteKind.Draft, "control");
        }

        internal static void DraftsThroughTheProduct(MailService service)
        {
            service.NewDraft("hub@example.test", "hub@example.test", cc: null, "control", "control", display: false);
        }

        internal static async Task SendsThroughTheServer()
        {
            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();
            await client.CallToolAsync("send", new { id = "control" });
        }

        internal static void WritesInsideALambda()
        {
            Action later = () => LiveStoreWriteGuard.Assert("hub@example.test", StoreWriteKind.Delete, "control");
            later();
        }

        internal static void DeletesThroughDynamicCom(dynamic item)
        {
            item.Delete();
        }

        internal static void SetsAComProperty(dynamic item)
        {
            item.Subject = "control";
        }

        internal static void ChangesAContactGroup(dynamic group, dynamic recipient)
        {
            group.AddMember(recipient);
        }

        internal static void ChangesAContactsPicture(dynamic contact)
        {
            contact.AddPicture("control.jpg");
        }

        internal static void SetsAMapiProperty(dynamic item)
        {
            item.PropertyAccessor.SetProperty("control", "control");
        }

        internal static void WritesTheRegistry()
        {
            Registry.SetValue(@"HKEY_CURRENT_USER\Software\OutlookAI-Control", "Control", 1);
        }

        internal static void WritesThroughAnInterface(IControlWriter writer)
        {
            writer.Write();
        }
    }

    internal interface IControlWriter
    {
        void Write();
    }

    private sealed class ControlWriter : IControlWriter
    {
        public void Write()
        {
            LiveStoreWriteGuard.Writable("hub@example.test", StoreWriteKind.Move, "control");
        }
    }

    [Collection(LiveCollections.MoveArchive)]
    private sealed class InAWritingCollection
    {
        public void OnlyReads()
        {
            _ = LiveRunFilters.Guest.Length;
        }
    }

    [Collection(LiveCollections.SearchAndRead)]
    private sealed class InAReadingCollection
    {
        private readonly LiveSearchAndReadFixture _fixture;

        public InAReadingCollection(LiveSearchAndReadFixture fixture)
        {
            _fixture = fixture;
        }

        public void OnlyReads()
        {
            _ = _fixture.Service.Search(new SearchRequest { Query = "control", IndexOnly = true, Top = 1 });
        }
    }
}
