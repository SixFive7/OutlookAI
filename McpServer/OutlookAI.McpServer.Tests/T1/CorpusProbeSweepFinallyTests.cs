// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// After its probes the corpus tool looks in the other stores of the profile for items that a probe left there, also
/// when a probe throws. A probe that failed is the one that leaves something behind, so the look may not be skipped
/// then.
/// <para>
/// Where that look stands is read from the source, because the probes need a real Outlook. What it says is tested on
/// made-up results.
/// </para>
/// </summary>
public sealed class CorpusProbeSweepFinallyTests
{
    private const string AfterCall = "SweepOtherStores(options, planOptions.CorpusId, output, \"after the probes\");";
    private const string BeforeCall = "SweepOtherStores(options, planOptions.CorpusId, output, \"before the probes\");";

    [Fact]
    public void EverySweepAfterTheProbes_IsTheFirstStatementOfAFinally()
    {
        string source = Source();
        List<int> sites = Sites(source, AfterCall);

        // probe and build: a third site is a new verb, and it needs the same guarantee.
        Assert.Equal(2, sites.Count);
        foreach (int site in sites)
        {
            Assert.True(
                OpensAFinally(source, site),
                "a sweep 'after the probes' is not the first statement of a finally block, so a probe that "
                + "throws skips it (line " + LineOf(source, site) + " of CorpusCommands)");
        }
    }

    [Fact]
    public void TheSweepsBeforeTheProbes_AreNotInAFinally_TheControl()
    {
        // The control: this look comes before the probes and outside any try. If the reader took it for the first
        // statement of a finally, the test above would prove nothing.
        string source = Source();
        List<int> sites = Sites(source, BeforeCall);
        Assert.Equal(2, sites.Count);
        foreach (int site in sites)
        {
            Assert.False(OpensAFinally(source, site), "line " + LineOf(source, site));
        }
    }

    [Fact]
    public void NothingFoundInAnyOtherStore_IsSaidOnlyWhenEveryOneWasRead()
    {
        Assert.Equal(
            "Cross-store residue sweep (teardown): no probe item of 'vm1' in any other store.",
            Assert.Single(Lines()));

        IReadOnlyList<string> lines = Lines(
            new ComCorpusMailbox.ResidueSweep("archive", 0, 0, new[] { "Drafts - COMException: busy" }),
            new ComCorpusMailbox.ResidueSweep("store 3 of the profile", 0, 0, new[] { "its name could not be read" }));
        Assert.Equal(3, lines.Count);
        Assert.DoesNotContain(lines, line => line.Contains("in any other store", StringComparison.Ordinal));
        Assert.EndsWith("NOT READ, so a probe item there would not be known - 'archive': Drafts - COMException: busy", lines[1], StringComparison.Ordinal);
        Assert.EndsWith("'store 3 of the profile': its name could not be read", lines[2], StringComparison.Ordinal);
    }

    [Fact]
    public void WhatWasFoundInAnotherStore_IsSaidWithItsCounts_BesideWhatWasNotRead()
    {
        IReadOnlyList<string> lines = Lines(
            new ComCorpusMailbox.ResidueSweep("archive", 2, 1, new[] { "Deleted Items - COMException: busy" }));
        Assert.Equal(2, lines.Count);
        Assert.Contains("2 probe item(s) of 'vm1' found in 'archive', which is NOT the target; 1 deleted", lines[0], StringComparison.Ordinal);
        Assert.Contains("NOT READ", lines[1], StringComparison.Ordinal);
    }

    private static IReadOnlyList<string> Lines(params ComCorpusMailbox.ResidueSweep[] swept)
        => CorpusCommands.OtherStoreSweepLines(swept, "vm1", "teardown");

    /// <summary>
    /// True when the only text between the nearest preceding <c>finally</c> keyword and the call is
    /// the block's opening brace and whitespace.
    /// </summary>
    private static bool OpensAFinally(string source, int site)
    {
        int keyword = source.LastIndexOf("finally", site, StringComparison.Ordinal);
        if (keyword < 0)
        {
            return false;
        }

        string between = source.Substring(keyword + "finally".Length, site - keyword - "finally".Length);
        return Regex.IsMatch(between, @"^\s*\{\s*$");
    }

    private static List<int> Sites(string source, string call)
    {
        var sites = new List<int>();
        for (int at = source.IndexOf(call, StringComparison.Ordinal); at >= 0;
             at = source.IndexOf(call, at + call.Length, StringComparison.Ordinal))
        {
            sites.Add(at);
        }

        return sites;
    }

    private static int LineOf(string source, int index) => source.AsSpan(0, index).Count('\n') + 1;

    private static string Source()
        => SourceText.OfType("McpServer/OutlookAI.RemediationTools/CorpusCommands");
}
