// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// After its probes the corpus tool looks in the other stores of the profile for items that a probe left there, also
/// when a probe throws. A probe that failed is the one that leaves something behind, so the look may not be skipped
/// then.
/// <para>
/// The test reads the source, because the probes need a real Outlook.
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

        // probe, build, reanchor: a fourth site is a new verb, and it needs the same guarantee.
        Assert.Equal(3, sites.Count);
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
        Assert.Equal(3, sites.Count);
        foreach (int site in sites)
        {
            Assert.False(OpensAFinally(source, site), "line " + LineOf(source, site));
        }
    }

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
