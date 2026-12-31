// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.Mapi;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The parts of question 260's measuring harness that need no Outlook: what it refuses to send or change, how it compares
/// the two counts, and how it reads Outlook's own statements out of a trace. A measurement is worth what these are worth.
/// </summary>
public sealed class SearchTruthHarnessTests
{
    private const string Marker = "s1truth-0123456789";
    private static readonly string Tagged = LiveOutlookTestMailer.TaggedSubject(Marker, "label");

    [Fact]
    public void RawMail_GoesToTheLoopbackSink_ToTheHub_WithTagAndMarker()
    {
        Assert.Null(SinkInjector.Refuse("127.0.0.1", "hub@vm.invalid", Marker, new[] { Tagged }));
    }

    [Theory]
    [InlineData("192.0.2.1", "hub@vm.invalid", Marker)]
    [InlineData("mail.example.com", "hub@vm.invalid", Marker)]
    [InlineData("127.0.0.1", "someone@example.com", Marker)]
    [InlineData("127.0.0.1", "hub@vm.invalid", "short")]
    [InlineData("127.0.0.1", "hub@vm.invalid", "another-marker-0123")]
    public void RawMail_ToAnyOtherPlaceOrWithoutTheRunsMarker_IsRefused(string host, string hub, string marker)
    {
        Assert.NotNull(SinkInjector.Refuse(host, hub, marker, new[] { Tagged }));
    }

    [Fact]
    public void RawMail_WithOneUntaggedSubjectAmongThem_IsRefused()
    {
        Assert.NotNull(SinkInjector.Refuse("127.0.0.1", "hub@vm.invalid", Marker, new[] { Tagged, "label " + Marker }));
    }

    [Fact]
    public void TheIndexsFolderPaths_LoseTheStoresName()
    {
        IReadOnlyDictionary<string, int> hub = StateWatch.Hub(new Dictionary<string, int> { ["/hub@vm.invalid/Inbox"] = 3, ["/hub@vm.invalid/Inbox/Under"] = 1 });
        Assert.Equal(3, hub["/Inbox"]);
        Assert.Equal(1, hub["/Inbox/Under"]);
    }

    [Fact]
    public void AMoveThatKeepsTheTotal_StillDiffers()
    {
        var outlook = new Dictionary<string, int> { ["/Inbox"] = 2, ["/Drafts"] = 1, ["/Empty"] = 0 };
        var index = new Dictionary<string, int> { ["/Inbox"] = 3 };
        Dictionary<string, int> differs = StateWatch.Differences(outlook, index);
        Assert.Equal(2, differs.Count);
        Assert.Equal(-1, differs["/Inbox"]);
        Assert.Equal(1, differs["/Drafts"]);
    }

    [Theory]
    [InlineData("walnut", "CONTAINS(*, '\"walnut*\"')")]
    [InlineData("walnut finch", "CONTAINS(*, '\"walnut*\"') AND CONTAINS(*, '\"finch*\"')")]
    [InlineData("\"walnut finch\"", "CONTAINS(*, '\"walnut finch\"')")]
    [InlineData("notes.txt", "CONTAINS(*, '\"notes*\"') AND CONTAINS(*, '\"txt*\"')")]
    [InlineData("a'b", "CONTAINS(*, '\"a*\"') AND CONTAINS(*, '\"b*\"')")]
    [InlineData("\"walnut-finch\"", "CONTAINS(*, '\"walnut finch\"')")]
    [InlineData("\"it's\"", "CONTAINS(*, '\"it s\"')")]
    [InlineData("1.234,56", "CONTAINS(*, '\"1.234,56*\"')")]
    [InlineData("\"annual rep*\"", "CONTAINS(*, '\"annual rep*\"')")]
    [InlineData("\u26A0\uFE0F down", "CONTAINS(*, '\"down*\"')")]
    [InlineData("3.5.", "CONTAINS(*, '\"3.5*\"')")]
    [InlineData("28-12-2026", "CONTAINS(*, '\"28*\"') AND CONTAINS(*, '\"12*\"') AND CONTAINS(*, '\"2026*\"')")]
    [InlineData("v1.2", "CONTAINS(*, '\"v1*\"') AND CONTAINS(*, '\"2*\"')")]
    [InlineData("?", "CONTAINS(*, '\"qnothingtoask\"')")]
    [InlineData("\u201Cannual report\u201D", "CONTAINS(*, '\"annual report\"')")]
    public void TheBoxsRule_AsFarAsItIsMeasured(string query, string condition)
    {
        Assert.Equal(condition, SearchBoxRule.Condition(query, "*"));
    }

    [Fact]
    public void AMailLeftOut_SaysWhatTheIndexLacksOfIt()
    {
        var whole = new IndexedMail("large", "AB0102030405060708", "mapi16://m", true, "mapi16://m/at=1:a.txt", true, true);
        Assert.Null(whole.Lacks);
        Assert.Equal("large (05060708)", whole.Name);
        Assert.Null((whole with { End = null }).Lacks);
        Assert.Equal("the last word of the attachment", (whole with { End = false }).Lacks);
        Assert.Equal("the words of the attachment", (whole with { Start = false, End = false }).Lacks);
        Assert.Equal("the words of the mail", (whole with { Text = false }).Lacks);
        Assert.Equal("the mail's entry and the attachment's entry", (whole with { Url = null, Text = false, AttachmentUrl = null, Start = false, End = false }).Lacks);
    }

    [Fact]
    public void AMailWithoutAnEntry_GetsTheAddressItsNeighboursShow()
    {
        string sibling = "mapi16://{S}/hub($1)/0/Inbox/" + EntryIdCodec.EncodeBytes(new byte[] { 0xEF, 0, 0, 0, 1, 2, 3, 4 });
        var missing = new IndexedMail("one", "0000000001020905", null, false, null, false, null);
        Assert.Equal("mapi16://{S}/hub($1)/0/Inbox/" + EntryIdCodec.EncodeBytes(new byte[] { 0xEF, 0, 0, 0, 1, 2, 9, 5 }), missing.AddressBeside(sibling));
        Assert.Equal("mapi16://{S}/hub($1)/0/Inbox/" + EntryIdCodec.EncodeBytes(new byte[] { 0, 0, 0, 0, 1, 2, 9, 5 }), missing.AddressAsLogged(sibling));
    }

    [Theory]
    [InlineData("8000000c\t0\t80040db4\t\t6\t4294967295\t81", "80040db4")]
    [InlineData("0\t0\t0\t\t6\t4294967295\t81", null)]
    public void ALineOfTheIndexersLog_NamesTheMailAndTheFailure(string rest, string? code)
    {
        string mail = "mapi16://{S-1-5-21-1}/hub($1)/0/Inbox/" + EntryIdCodec.EncodeBytes(Convert.FromHexString("00000000000102030405060708090A0B0C0D0E0F843A2000"));
        GatherLine? line = GatherLine.Read("d30c615b\t1dd5361\t" + mail + "\t" + rest);
        Assert.Equal(code, line?.Code);
        Assert.Equal(code == null ? null : "843A2000", line?.IdEnd);
        Assert.Null(GatherLine.Read("d30c615b\t1dd5361\tfile:C:/a.txt\t" + rest));
    }

    /// <summary>They take hours and crash Windows Search: a run of the whole live tier must pass every one of them by.</summary>
    [Fact]
    public void EveryMeasurement_AsksFirstWhetherItIsWanted()
    {
        string[] files = Directory.GetFiles(Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.McpServer.Tests", "T2"), "LiveSearchTruth*.cs");
        string[] tests = files.SelectMany(f => Regex.Matches(File.ReadAllText(f), @"\[Fact\][^{]*?public void (\w+)\(\)\s*\{\s*([^\r\n]*)")).Select(m => m.Groups[1].Value + ": " + m.Groups[2].Value).ToArray();
        Assert.Equal(typeof(LiveSearchTruthMeasurementTests).GetMethods().Count(m => m.IsDefined(typeof(FactAttribute), false)), tests.Length);
        Assert.All(tests, t => Assert.EndsWith(": if (!Wanted())", t, StringComparison.Ordinal));
    }

    [Fact]
    public void TheHelpersAnswer_IsWaitedForWhileItIsHeld_AndNotForEver()
    {
        string path = Path.GetTempFileName();
        try
        {
            File.WriteAllText(path, "ended SearchFilterHost 12");
            var held = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
            Assert.Throws<IOException>(() => SearchServiceRequests.WhenLetGo(path, TimeSpan.Zero));
            using var letGo = new Timer(_ => held.Dispose(), null, 200, Timeout.Infinite);
            Assert.Equal("ended SearchFilterHost 12", SearchServiceRequests.WhenLetGo(path, TimeSpan.FromMinutes(1)));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void OutlooksStatement_IsReadOutOfATraceEvent()
    {
        const string Line = "<Event><System><TimeCreated SystemTime=\"2026-10-03T19:57:06.0\" /><Execution ProcessID=\"12\" ThreadID=\"3\" /></System><EventData>"
            + "<Data Name=\"QueryText\">SELECT System.ItemUrl FROM SystemIndex..SCOPE() WHERE WITH (System.Subject, A7) AS #G0 (Directory=&apos;mapi16://{x}/o&apos;&apos;b($1)/0/Inbox/&apos;) "
            + "AND (CONTAINS(#G0, &apos;&quot;b*&quot;&apos;, 8192) AND CONTAINS(#G0, &apos;&quot;a*&quot;&apos;, 8192)) AND NOT (CONTAINS(A8, &apos;&quot;NNOLKNotInCurrentFolder&quot;&apos;, 1033))</Data></EventData></Event>";
        LoggedQuery one = Assert.Single(LoggedQuery.Read(new[] { Line, "<Event>no statement</Event>" }));
        Assert.Equal("12", one.Process);
        Assert.Equal("System.Subject, A7", one.Properties());
        Assert.Equal("(CONTAINS(#G0, '\"b*\"', 8192) AND CONTAINS(#G0, '\"a*\"', 8192))", one.Words());
    }
}
