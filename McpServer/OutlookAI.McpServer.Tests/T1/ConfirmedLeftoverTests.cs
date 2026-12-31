// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using System.Text;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pins the one write a bystander ever gets (Q138, Q219): the confirmed leftover's pin and selection - its EntryID
/// AND its subject, both exactly - the gate that allows it only on the Exchange VM's test-account profile, only in
/// its one bystander and only from Deleted Items, the purge's read-back verdict, the count tripwire accepting that
/// one tagged departure and no other, and the sweep's pre-run count coming down by it. That no derived filter selects the
/// one-off test is <c>LiveTierInventoryTests</c>' to pin. Nothing here touches an Outlook: the EntryIDs are made up.
/// </summary>
public sealed class ConfirmedLeftoverTests
{
    private const string Hub = "test-account@example.invalid";
    private const string Bystander = "bystander@example.invalid";

    // Made-up 70-byte Exchange-shaped EntryIDs: flags, a provider id, the message type, then two halves.
    private const string Synthetic =
        "00000000AAAABBBBCCCCDDDDEEEEFFFF0000111107001111222233334444555566667777888800000000010A000011112222333344445555666677778888000000001234567800";
    private const string Other =
        "00000000AAAABBBBCCCCDDDDEEEEFFFF0000111107001111222233334444555566667777888800000000010A000011112222333344445555666677778888000000009876543200";

    private static readonly string TaggedSubject = LiveOutlookTestMailer.SubjectTag + " abc123def4567890 x1 seed";

    private static ConfirmedLeftover Pin() => ConfirmedLeftover.Create("T", ConfirmedLeftover.DeletedItemsFolderId, TaggedSubject, ConfirmedLeftover.HashEntryId(Synthetic));

    [Fact]
    public void TheQ138Pin_IsTaggedTestData_InDeletedItems_AndCarriesTheEntryIdOnlyAsAHash()
    {
        // Confirmed in Sent Items on 2026-11-18; run 10 moved it to Deleted Items, where it has another EntryID, pinned
        // on the maintainer's go of 2026-12-15 (Q219 (a)).
        ConfirmedLeftover q138 = ConfirmedLeftover.Q138;
        Assert.StartsWith(LiveOutlookTestMailer.SubjectTag + " ", q138.Subject, StringComparison.Ordinal);
        Assert.Equal("[OutlookAI-McpTest] d3994a2ad25309442 d39 move seed", q138.Subject);
        Assert.Equal(3, ConfirmedLeftover.DeletedItemsFolderId);
        Assert.Equal(ConfirmedLeftover.DeletedItemsFolderId, q138.DefaultFolderId);
        Assert.NotEqual("e9c3c7c43ba9729ba939b22fb0ab401b9c4ce2af07a8ac828ff2afb3711033fe", q138.EntryIdSha256);
        Assert.Equal("Q138", q138.Decision);
        Assert.Matches("^[0-9a-f]{64}$", q138.EntryIdSha256);
        string described = q138.Describe();
        Assert.Contains(q138.EntryIdSha256[..12], described, StringComparison.Ordinal);
        Assert.DoesNotContain(q138.EntryIdSha256, described, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHash_IsTheSha256OfTheTrimmedUpperCaseHex_InLowerCaseHex()
    {
        string expected = Convert.ToHexString(SHA256.HashData(Encoding.ASCII.GetBytes(Synthetic))).ToLowerInvariant();
        Assert.Equal(expected, ConfirmedLeftover.HashEntryId(Synthetic));
        Assert.Equal(expected, ConfirmedLeftover.HashEntryId(Synthetic.ToLowerInvariant()));
        Assert.Equal(expected, ConfirmedLeftover.HashEntryId("  " + Synthetic + "\r\n"));
        Assert.NotEqual(expected, ConfirmedLeftover.HashEntryId(Other));
    }

    [Theory]
    [InlineData(Synthetic, true, true)]
    [InlineData(Synthetic, true, false)]
    [InlineData(Other, false, false)]
    public void TheItem_IsItsEntryIdAndItsExactSubject(string entryId, bool expected, bool lowerCaseId)
    {
        Assert.Equal(expected, Pin().IsTheItem(lowerCaseId ? entryId.ToLowerInvariant() : entryId, TaggedSubject));
    }

    [Fact]
    public void ASubjectThatIsNotExactlyTheConfirmedOne_IsNeverTheItem_WhateverTheEntryId()
    {
        ConfirmedLeftover pin = Pin();
        Assert.False(pin.IsTheItem(Synthetic, TaggedSubject.ToUpperInvariant()));
        Assert.False(pin.IsTheItem(Synthetic, TaggedSubject + " "));
        Assert.False(pin.IsTheItem(Synthetic, " " + TaggedSubject));
        Assert.False(pin.IsTheItem(Synthetic, "RE: " + TaggedSubject));
        Assert.False(pin.IsTheItem(Synthetic, TaggedSubject.Replace("[OutlookAI-McpTest]", "[OutlookAI-Corpus]", StringComparison.Ordinal)));
        Assert.False(pin.IsTheItem(Synthetic, null));
        Assert.False(pin.IsTheItem(null, TaggedSubject));
        Assert.False(pin.IsTheItem(string.Empty, TaggedSubject));
        Assert.False(pin.IsTheItem("   ", TaggedSubject));
    }

    [Fact]
    public void APin_IsRefusedWithoutTheTagAtTheStart_OrWithAMalformedHash_OrOutsideDeletedItems()
    {
        string hash = ConfirmedLeftover.HashEntryId(Synthetic);
        const int deleted = ConfirmedLeftover.DeletedItemsFolderId;
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", deleted, "abc123def4567890 x1 seed", hash));
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", deleted, "OutlookAI-McpTest x1 seed", hash));
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", deleted, "RE: " + TaggedSubject, hash));
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", deleted, TaggedSubject, hash.ToUpperInvariant()));
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", deleted, TaggedSubject, hash[..63]));
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", deleted, TaggedSubject, Synthetic));
        Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create(" ", deleted, TaggedSubject, hash));

        // The purge takes an item out of Deleted Items alone: Sent Items, the Inbox or Drafts are refused.
        foreach (int folder in new[] { 5, 6, 16, 0, -1 })
        {
            Assert.Throws<ArgumentException>(() => ConfirmedLeftover.Create("T", folder, TaggedSubject, hash));
        }
    }

    [Fact]
    public void TheSelection_FindsExactlyOne_CountsTheRest_AndNeverGoesBySubjectAlone()
    {
        ConfirmedLeftover pin = Pin();

        ConfirmedLeftoverSelection none = pin.Select(Array.Empty<(string?, string?)>());
        Assert.Equal(ConfirmedLeftoverOutcome.NotPresent, none.Outcome);
        Assert.Null(none.EntryId);
        Assert.Equal(0, none.OtherTagged);

        ConfirmedLeftoverSelection one = pin.Select(new (string?, string?)[] { (Other, TaggedSubject), (Synthetic, TaggedSubject), (null, null) });
        Assert.Equal(ConfirmedLeftoverOutcome.Found, one.Outcome);
        Assert.Equal(Synthetic, one.EntryId);
        Assert.Equal(2, one.OtherTagged);

        // The same subject under another EntryID is not the item: the subject alone never selects.
        ConfirmedLeftoverSelection sameSubject = pin.Select(new (string?, string?)[] { (Other, TaggedSubject) });
        Assert.Equal(ConfirmedLeftoverOutcome.NotPresent, sameSubject.Outcome);
        Assert.Equal(1, sameSubject.OtherTagged);

        // One EntryID cannot be two items; if it ever reads so, nothing is chosen.
        ConfirmedLeftoverSelection twice = pin.Select(new (string?, string?)[] { (Synthetic, TaggedSubject), (Synthetic.ToLowerInvariant(), TaggedSubject) });
        Assert.Equal(ConfirmedLeftoverOutcome.Ambiguous, twice.Outcome);
        Assert.Null(twice.EntryId);
    }

    [Fact]
    public void TheGate_IsTheExchangeTestAccountsOneBystander_AndNothingElse()
    {
        ConfirmedLeftover pin = Pin();
        string[] one = { Bystander };
        Assert.Null(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, one, Hub, Bystander));
        Assert.Null(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, one, Hub, Bystander.ToUpperInvariant()));

        foreach (LiveMachineProfile profile in Enum.GetValues<LiveMachineProfile>().Where(p => p != LiveMachineProfile.ExchangeTestAccount))
        {
            Assert.StartsWith("REFUSING", pin.RefusalFor(profile, one, Hub, Bystander), StringComparison.Ordinal);
        }

        Assert.NotNull(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, Array.Empty<string>(), Hub, Bystander));
        Assert.NotNull(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, new[] { Bystander, "other@example.invalid" }, Hub, Bystander));
        Assert.NotNull(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, one, Hub, "other@example.invalid"));
        Assert.NotNull(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, one, Hub, Hub));
        Assert.NotNull(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, one, Hub, string.Empty));
        Assert.NotNull(pin.RefusalFor(LiveMachineProfile.ExchangeTestAccount, one, Bystander, Bystander));
    }

    [Fact]
    public void ThePurge_ReadsGone_OnlyWithNoRowLeft_AndOneItemFewerAfterADelete()
    {
        // After a delete: no row is the item, none carries its subject, and the folder lost exactly that one item.
        Assert.True(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 0, 5, 4));

        // Run 10's failure: the delete returned and a row with the subject stayed - not gone, whatever the count says.
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 1, 5, 5));
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 1, 5, 4));
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.Found, 0, 5, 4));

        // No row left, but the folder did not lose exactly one item: the delete is not proven to have taken that one.
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 0, 5, 5));
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 0, 5, 3));
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 0, 0, -1));
        Assert.False(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 0, -1, -2));

        // Nothing to purge: gone exactly when no row is the item or carries its subject - a second run passes on that.
        Assert.True(DeletedItemsPurge.ReadsGone(false, ConfirmedLeftoverOutcome.NotPresent, 0, -1, -1));
        Assert.False(DeletedItemsPurge.ReadsGone(false, ConfirmedLeftoverOutcome.NotPresent, 1, -1, -1));
    }

    [Fact]
    public void ThePurgesLine_SaysWhatItDidAndWhatItReadBack_WithNoIdButThePinsHashPrefix()
    {
        ConfirmedLeftover pin = Pin();
        string purged = new DeletedItemsPurge(Present: true, Purged: true, Gone: true, OtherTagged: 0, RowsWithSubjectAfter: 0, ItemsBefore: 5, ItemsAfter: 4).Describe(pin);
        Assert.Contains("purged from Deleted Items", purged, StringComparison.Ordinal);
        Assert.Contains("gone=True", purged, StringComparison.Ordinal);
        Assert.Contains("Deleted Items 5 -> 4 item(s)", purged, StringComparison.Ordinal);
        Assert.Contains(pin.EntryIdSha256[..12], purged, StringComparison.Ordinal);
        Assert.DoesNotContain(pin.EntryIdSha256, purged, StringComparison.Ordinal);
        Assert.DoesNotContain(Synthetic, purged, StringComparison.OrdinalIgnoreCase);

        string absent = new DeletedItemsPurge(Present: false, Purged: false, Gone: true, OtherTagged: 0, RowsWithSubjectAfter: 0, ItemsBefore: -1, ItemsAfter: -1).Describe(pin);
        Assert.Contains("not in Deleted Items - nothing purged", absent, StringComparison.Ordinal);
        Assert.DoesNotContain("->", absent, StringComparison.Ordinal);
    }

    // ---- the count tripwire ----

    private static Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Census(
        IReadOnlyList<CensusItem> bystanderSent, IReadOnlyList<CensusItem>? bystanderInbox = null)
    {
        return new Dictionary<string, IReadOnlyDictionary<string, FolderCensus>>(StringComparer.OrdinalIgnoreCase)
        {
            [Hub] = new Dictionary<string, FolderCensus>(StringComparer.Ordinal) { ["Inbox"] = FolderCensus.WithItems(Array.Empty<CensusItem>()) },
            [Bystander] = new Dictionary<string, FolderCensus>(StringComparer.Ordinal)
            {
                ["Sent Items"] = FolderCensus.WithItems(bystanderSent),
                ["Inbox"] = FolderCensus.WithItems(bystanderInbox ?? new[] { new CensusItem("REAL-1", "fp-r1", false) }),
            },
        };
    }

    private static readonly CensusItem Leftover = new(Synthetic, "fp-leftover", tagged: true);
    private static readonly CensusItem RealSent = new("REAL-2", "fp-r2", tagged: false);

    [Fact]
    public void WithoutAConfirmation_TheTaggedDepartureFromTheBystanderFails_AsTheSuites()
    {
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Census(new[] { Leftover, RealSent }), Census(new[] { RealSent }), Hub);
        Assert.True(verdict.Failed);
        Assert.StartsWith("ATTRIBUTION: THE SUITE", verdict.Attribution, StringComparison.Ordinal);
    }

    [Fact]
    public void AConfirmedTaggedRemoval_IsNoted_NotFailed()
    {
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(
            Census(new[] { Leftover, RealSent }), Census(new[] { RealSent }), Hub, null,
            new[] { new ConfirmedRemoval(Bystander.ToUpperInvariant(), Synthetic.ToLowerInvariant()) });
        Assert.False(verdict.Failed, string.Join(Environment.NewLine, verdict.Failures));
        Assert.Null(verdict.Attribution);
        Assert.Contains(verdict.Notes, n => n.Contains("removed as confirmed", StringComparison.Ordinal) && n.Contains(Synthetic, StringComparison.Ordinal));
    }

    [Fact]
    public void AConfirmation_ExoneratesNothingElse()
    {
        ConfirmedRemoval[] confirmed = { new(Bystander, Synthetic) };

        // Another item leaving beside it still fails.
        TripwireVerdict alsoReal = StoreCountTripwire.Evaluate(Census(new[] { Leftover, RealSent }), Census(Array.Empty<CensusItem>()), Hub, null, confirmed);
        Assert.True(alsoReal.Failed);
        Assert.Single(alsoReal.Failures);
        Assert.Contains("REAL-2", alsoReal.Failures[0], StringComparison.Ordinal);
        Assert.DoesNotContain(Synthetic, alsoReal.Failures[0], StringComparison.Ordinal);

        // The confirmed EntryID on an item the census did NOT see tagged is no test item: it fails.
        CensusItem untagged = new(Synthetic, "fp-leftover", tagged: false);
        Assert.True(StoreCountTripwire.Evaluate(Census(new[] { untagged }), Census(Array.Empty<CensusItem>()), Hub, null, confirmed).Failed);

        // Confirmed for another store: it fails here.
        Assert.True(StoreCountTripwire.Evaluate(
            Census(new[] { Leftover }), Census(Array.Empty<CensusItem>()), Hub, null, new[] { new ConfirmedRemoval("other@example.invalid", Synthetic) }).Failed);

        // Another EntryID confirmed: it fails.
        Assert.True(StoreCountTripwire.Evaluate(
            Census(new[] { Leftover }), Census(Array.Empty<CensusItem>()), Hub, null, new[] { new ConfirmedRemoval(Bystander, Other) }).Failed);
    }

    [Fact]
    public void AConfirmation_IsUsedOnce_AndNeverForAFolderReadOnlyAsACount()
    {
        ConfirmedRemoval[] confirmed = { new(Bystander, Synthetic) };

        // The same EntryID leaving two folders: the second departure is not covered.
        CensusItem inInbox = new(Synthetic, "fp-other", tagged: true);
        TripwireVerdict twice = StoreCountTripwire.Evaluate(
            Census(new[] { Leftover }, new[] { inInbox }), Census(Array.Empty<CensusItem>(), Array.Empty<CensusItem>()), Hub, null, confirmed);
        Assert.True(twice.Failed);
        Assert.Single(twice.Failures);

        // A folder counted, not identified: a decrease fails as before, confirmation or not.
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> before = Census(Array.Empty<CensusItem>());
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> after = Census(Array.Empty<CensusItem>());
        before[Bystander] = new Dictionary<string, FolderCensus>(StringComparer.Ordinal) { ["Sent Items"] = FolderCensus.CountOnly(1, CensusCountReason.AbovePerFolderLimit) };
        after[Bystander] = new Dictionary<string, FolderCensus>(StringComparer.Ordinal) { ["Sent Items"] = FolderCensus.CountOnly(0, CensusCountReason.AbovePerFolderLimit) };
        TripwireVerdict counted = StoreCountTripwire.Evaluate(before, after, Hub, null, confirmed);
        Assert.True(counted.Failed);
        Assert.Contains("ITEMS LOST", counted.Failures[0], StringComparison.Ordinal);
    }

    // ---- the sweep's pre-run count ----

    [Fact]
    public void TheSweepsPreRunCount_ComesDownByEachConfirmedRemoval_NeverBelowZero_AndOnlyInItsStore()
    {
        Dictionary<string, int> one = new(StringComparer.OrdinalIgnoreCase) { [Bystander] = 1 };
        Assert.Equal(0, LiveArtifactBaseline.AdjustedFor(one, new[] { new ConfirmedRemoval(Bystander.ToUpperInvariant(), Synthetic) })[Bystander]);
        Assert.Equal(1, LiveArtifactBaseline.AdjustedFor(one, Array.Empty<ConfirmedRemoval>())[Bystander]);

        IReadOnlyDictionary<string, int> elsewhere = LiveArtifactBaseline.AdjustedFor(one, new[] { new ConfirmedRemoval("other@example.invalid", Synthetic) });
        Assert.Equal(1, elsewhere[Bystander]);
        Assert.False(elsewhere.ContainsKey("other@example.invalid"));

        Dictionary<string, int> zero = new(StringComparer.OrdinalIgnoreCase) { [Bystander] = 0 };
        Assert.Equal(0, LiveArtifactBaseline.AdjustedFor(zero, new[] { new ConfirmedRemoval(Bystander, Synthetic) })[Bystander]);

        Dictionary<string, int> two = new(StringComparer.OrdinalIgnoreCase) { [Bystander] = 2 };
        Assert.Equal(0, LiveArtifactBaseline.AdjustedFor(two, new[] { new ConfirmedRemoval(Bystander, Synthetic), new ConfirmedRemoval(Bystander, Other) })[Bystander]);
    }

    [Fact]
    public void AfterTheRemoval_TheSweepPassesTheBystanderAtZero_AndWouldFailItAtOne()
    {
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(new[] { Hub, Bystander }, new StoreWriteAllowlist(Hub, null, null, new[] { Bystander }));
        Dictionary<string, int> before = new(StringComparer.OrdinalIgnoreCase) { [Bystander] = 1 };
        IReadOnlyDictionary<string, int> adjusted = LiveArtifactBaseline.AdjustedFor(before, new[] { new ConfirmedRemoval(Bystander, Synthetic) });

        ArtifactSweepPolicy.Run(plan, _ => 0, _ => Assert.Fail("nothing to purge"), _ => { }, adjusted);
        Assert.Throws<InvalidOperationException>(() => ArtifactSweepPolicy.Run(plan, store => store == Bystander ? 1 : 0, _ => { }, _ => { }, adjusted));
    }
}
