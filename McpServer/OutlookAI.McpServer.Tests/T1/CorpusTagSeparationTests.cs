// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The measurement corpus and the live tests' own items carry different subject tags, and neither tag contains the
/// other.
/// <para>
/// The live tests end with a sweep that deletes every item with their tag from the Inbox, Sent Items, Deleted Items
/// and other folders of the stores they use. A corpus under that tag would lose nearly all its items to tested code
/// that breaks no rule.
/// </para>
/// <para>
/// The texts without brackets are compared as well, because the sweep searches by them: in a LIKE pattern a <c>[</c>
/// opens a set of characters. A corpus tag <c>"[X-OutlookAI-McpTest-Corpus]"</c> differs from the live tests' tag,
/// and the sweep would still find it.
/// </para>
/// </summary>
public sealed class CorpusTagSeparationTests
{
    private const string CorpusId = "vm1";
    private static readonly DateTime Anchor = new(2026, 8, 1, 0, 0, 0, DateTimeKind.Utc);

    /// <summary>
    /// The text without brackets that the sweep searches for. It is written out here and not taken from
    /// <c>LiveOutlookTestMailer.TagText</c>, so that a change there which lets the corpus in makes these tests fail.
    /// </summary>
    private const string SweepMatchText = "OutlookAI-McpTest";

    /// <summary>
    /// What the live tests delete as their own: a subject that carries
    /// <see cref="LiveOutlookTestMailer.SubjectTag"/>, letter for letter.
    /// </summary>
    private static bool IsSweptAsArtifact(string? subject)
        => LiveOutlookTestMailer.CarriesSubjectTag(subject);

    private static CorpusPlan Plan(string corpusId = CorpusId)
        => new(new CorpusPlanOptions(corpusId, 4242, Anchor));

    // ------------------------------------------------------------------ the two tags differ

    [Fact]
    public void TheCorpusTagAndTheArtifactTagAreDifferentStrings()
    {
        Assert.NotEqual(LiveOutlookTestMailer.SubjectTag, CorpusPlan.SubjectTag);

        // To be different is not enough: "[OutlookAI-McpTest][Corpus]" differs too, and a search for the live tests'
        // tag finds it.
        Assert.DoesNotContain(LiveOutlookTestMailer.SubjectTag, CorpusPlan.SubjectTag, StringComparison.Ordinal);
        Assert.DoesNotContain(CorpusPlan.SubjectTag, LiveOutlookTestMailer.SubjectTag, StringComparison.Ordinal);
    }

    [Fact]
    public void NeitherTagCarriesTheOthersBracketFreeFragment()
    {
        // The sweep's filter searches by these texts.
        Assert.DoesNotContain(LiveArtifactSweep.TagText, CorpusPlan.SubjectTag, StringComparison.Ordinal);
        Assert.DoesNotContain(LiveArtifactSweep.TagText, CorpusPlan.CorpusTagOpen, StringComparison.Ordinal);
        Assert.DoesNotContain(CorpusPlan.DaslCountFragment, LiveOutlookTestMailer.SubjectTag, StringComparison.Ordinal);
        Assert.NotEqual(LiveArtifactSweep.TagText, CorpusPlan.DaslCountFragment);
    }

    [Fact]
    public void NoCorpusSubjectContainsTheTextTheArtifactSweepMatches()
    {
        CorpusPlan plan = Plan();
        foreach (int ordinal in new[] { 1, 2, 7, 99, 1_234, 20_000, CorpusPlan.ProbeOrdinal })
        {
            string subject = plan.BuildSubject(ordinal);
            Assert.DoesNotContain(SweepMatchText, subject, StringComparison.Ordinal);
            Assert.DoesNotContain(SweepMatchText, subject, StringComparison.OrdinalIgnoreCase);
            Assert.False(IsSweptAsArtifact(subject), $"ordinal {ordinal} would be swept as an artifact");
        }
    }

    [Fact]
    public void NoCorpusSubjectContainsTheTextTheArtifactSweepMatchesForAnyCorpusId()
    {
        // A person chooses the id, and it stands in the subject. It may hold letters, digits, '-' and '_', so it may
        // well contain "McpTest".
        foreach (string id in new[] { "vm1", "corpus-b", "a_b", "McpTest", "OutlookAI" })
        {
            string subject = Plan(id).BuildSubject(1);
            Assert.False(
                IsSweptAsArtifact(subject),
                $"corpus id '{id}' produced a subject the artifact sweep would delete");
        }
    }

    [Fact]
    public void AnArtifactSubjectIsNotACorpusItem()
    {
        // The other way round: a teardown may never take an item of the live tests for one of its corpus.
        string artifact = LiveOutlookTestMailer.SubjectTag + " r7-draft-seed";
        Assert.False(CorpusPlan.TryParseOrdinal(artifact, CorpusId, out _));
        Assert.Equal(CorpusSubjectKind.NotCorpus, CorpusPlan.ClassifySubject(artifact, CorpusId, out _));
    }

    // ------------------------------------------------------------------ what deletes, counts and probes

    [Fact]
    public void TheDeleteAndRewriteGuardsFollowTheNewTag()
    {
        // A teardown deletes an item only when its EntryID is on the list and its subject carries the tag. Both keys
        // are tried with the tag that the tool writes: a key that looks for another tag protects nothing.
        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { "ID-1" });
        string subject = Plan().BuildSubject(42);

        Assert.True(CorpusSafety.MayDelete("ID-1", subject, allowlist, CorpusId));
        Assert.True(CorpusSafety.MayRewrite("ID-1", subject, allowlist, CorpusId, 42));

        // Same item, old tag: both refuse.
        string legacy = LegacySubject(42);
        Assert.False(CorpusSafety.MayDelete("ID-1", legacy, allowlist, CorpusId));
        Assert.False(CorpusSafety.MayRewrite("ID-1", legacy, allowlist, CorpusId, 42));

        // And the artifact tag on its own is not a corpus key at all.
        Assert.False(CorpusSafety.MayDelete("ID-1", LiveOutlookTestMailer.SubjectTag + " x", allowlist, CorpusId));
        Assert.False(CorpusSafety.MayRewrite("ID-1", LiveOutlookTestMailer.SubjectTag + " x", allowlist, CorpusId, 42));
    }

    [Fact]
    public void TheCensusAndProbeFiltersStillSelectACorpusSubject()
    {
        // The census and the probes search by these two texts, so what BuildSubject writes has to contain both.
        CorpusPlan plan = Plan();
        string subject = plan.BuildSubject(1_234);
        Assert.Contains(CorpusPlan.DaslCountFragment, subject, StringComparison.Ordinal);
        Assert.Contains(CorpusPlan.DaslSubjectFragment(CorpusId, 1_234), subject, StringComparison.Ordinal);

        // A probe item is deleted by the same two keys, so its subject carries the tag as well.
        string probe = CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + CorpusId + "#"
            + CorpusPlan.ProbeOrdinal.ToString("D7", System.Globalization.CultureInfo.InvariantCulture)
            + "] placement probe";
        Assert.True(CorpusPlan.TryParseOrdinal(probe, CorpusId, out int probeOrdinal));
        Assert.Equal(CorpusPlan.ProbeOrdinal, probeOrdinal);
        Assert.False(IsSweptAsArtifact(probe));
    }

    // ------------------------------------------------------------------ a corpus with the old tag

    [Fact]
    public void AnOldTaggedCorpusIsRecognisedRatherThanUnmatched()
    {
        // Without the answer Legacy such a corpus would not be found at all, and the census would call every item
        // missing, as if nothing had been built.
        Assert.Equal(
            CorpusSubjectKind.Legacy,
            CorpusPlan.ClassifySubject(LegacySubject(7), CorpusId, out int ordinal));
        Assert.Equal(7, ordinal);
    }

    [Fact]
    public void AnOldTaggedCorpusIsStillRefusedByEveryWritePredicate()
    {
        // Found, and still no item that the tool may delete.
        Assert.False(CorpusPlan.TryParseOrdinal(LegacySubject(7), CorpusId, out _));
    }

    [Fact]
    public void AnOldTaggedItemOfAnotherCorpusIsNotThisCorpusAtAll()
    {
        Assert.Equal(
            CorpusSubjectKind.NotCorpus,
            CorpusPlan.ClassifySubject(LegacySubject(7, "vm2"), CorpusId, out _));
    }

    [Fact]
    public void CarryingBothTagsCountsAsCurrent()
    {
        // An item can carry both tags. The corpus tag makes it an item of the corpus, so a teardown can still delete
        // it.
        string both = LiveOutlookTestMailer.SubjectTag + Plan().BuildSubject(7);
        Assert.Equal(CorpusSubjectKind.Current, CorpusPlan.ClassifySubject(both, CorpusId, out int ordinal));
        Assert.Equal(7, ordinal);
        Assert.True(CorpusPlan.TryParseOrdinal(both, CorpusId, out _));
    }

    [Fact]
    public void TheLegacyTagIsAFrozenLiteralNotAliasedToTheCurrentOne()
    {
        // With equal tags the answer Legacy could not be given, and a corpus with the old tag would go unseen.
        Assert.NotEqual(CorpusPlan.SubjectTag, CorpusPlan.LegacySubjectTag);
        Assert.Equal("[OutlookAI-McpTest]", CorpusPlan.LegacySubjectTag);
    }

    [Fact]
    public void TheCensusSaysWhatAnOldTaggedCorpusIsRatherThanCallingItMissing()
    {
        CorpusPlan plan = Plan();
        CorpusCensusReport report = CorpusCensus.Compare(
            plan, 100, Array.Empty<CorpusSighting>(), legacyTagged: 100);
        (bool clean, string message) = CorpusCensus.Decide(report);

        Assert.False(clean);
        Assert.Equal(100, report.LegacyTagged);
        Assert.Contains(CorpusPlan.LegacySubjectTag, message, StringComparison.Ordinal);
        Assert.Contains("REBUILD", message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheLegacyRefusalNamesBothTagsAndTheRemedy()
    {
        string refusal = CorpusCommands.LegacyCorpusRefusal(20_000);
        Assert.Contains(CorpusPlan.LegacySubjectTag, refusal, StringComparison.Ordinal);
        Assert.Contains(CorpusPlan.SubjectTag, refusal, StringComparison.Ordinal);
        Assert.Contains("20,000", refusal, StringComparison.Ordinal);
        Assert.Contains(".pst", refusal, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ re-anchoring is retired

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ReanchorRefusesAndSaysRebuildingIsTheMaintenancePath()
    {
        // Decision 2, 2026-08-25. The notice is in the TOOL, not only in the docs - and it is
        // printed before every argument check, so an operator who also mistyped an argument is
        // still told the command is retired rather than being sent to fix the typo.
        using var writer = new StringWriter();
        int exit = CorpusCommands.RunReanchor(CorpusOptions.Parse(Array.Empty<string>()), writer);

        Assert.Equal(1, exit);
        string printed = writer.ToString();
        Assert.Contains("RETIRED", printed, StringComparison.Ordinal);
        Assert.Contains("Rebuilding is the supported way", printed, StringComparison.Ordinal);
        Assert.Contains("13m25s", printed, StringComparison.Ordinal);
        Assert.Contains("THROWAWAY ITEMS", printed, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ReanchorRefusesEvenWhenEveryArgumentIsPresent()
    {
        // No COM is reached: the refusal is ahead of Vet(), which is what makes this testable
        // from CI at all.
        using var writer = new StringWriter();
        int exit = CorpusCommands.RunReanchor(
            CorpusOptions.Parse(new[]
            {
                "--store", "Corpus A", "--allow-store", "Corpus A", "--corpus-id", CorpusId,
                "--seed", "4242", "--anchor", "2026-08-01", "--count", "20000",
                "--manifest", @"D:\corpus\vm1.jsonl", "--to", "now", "--execute",
            }),
            writer);

        Assert.Equal(1, exit);
        Assert.Contains("RETIRED", writer.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheDiagnosticEscapeHatchStillPrintsTheNotice()
    {
        // Kept so the write path can be diagnosed, which is the stated condition for
        // un-retiring the command. It fails on --count long before COM, which is enough to
        // prove the notice is printed on the way past.
        CorpusOptions options = CorpusOptions.Parse(new[] { "--diagnose-write-path" });
        Assert.True(options.DiagnoseWritePath);

        using var writer = new StringWriter();
        Assert.Throws<ArgumentException>(() => CorpusCommands.RunReanchor(options, writer));
        Assert.Contains("DIAGNOSIS ONLY", writer.ToString(), StringComparison.Ordinal);
    }

    private static string LegacySubject(int ordinal, string corpusId = CorpusId)
        => CorpusPlan.LegacySubjectTag + CorpusPlan.CorpusTagOpen + corpusId + "#"
            + ordinal.ToString("D7", System.Globalization.CultureInfo.InvariantCulture)
            + "] renewal invoice handover";
}
