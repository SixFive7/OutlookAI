// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using System.Text;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The purge of one confirmed item from Deleted Items: an item is chosen by its EntryID and its subject together,
/// both exactly, and after the delete it has to read as gone. The count tripwire accepts that one tagged departure
/// and no other, and the sweep's count from before the run comes down by it. Nothing here touches an Outlook: the
/// EntryIDs are made up.
/// </summary>
public sealed class ConfirmedLeftoverTests
{

    // Made up, in the form of Exchange's 70-byte EntryIDs: flags, a provider id, the message type, then two halves.
    private const string Synthetic =
        "00000000AAAABBBBCCCCDDDDEEEEFFFF0000111107001111222233334444555566667777888800000000010A000011112222333344445555666677778888000000001234567800";
    private const string Other =
        "00000000AAAABBBBCCCCDDDDEEEEFFFF0000111107001111222233334444555566667777888800000000010A000011112222333344445555666677778888000000009876543200";

    private static readonly string TaggedSubject = LiveOutlookTestMailer.SubjectTag + " abc123def4567890 x1 seed";

    private static ConfirmedLeftover Pin() => ConfirmedLeftover.Create("T", ConfirmedLeftover.DeletedItemsFolderId, TaggedSubject, ConfirmedLeftover.HashEntryId(Synthetic));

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
    public void ThePurge_ReadsGone_OnlyWithNoRowLeft_AndOneItemFewerAfterADelete()
    {
        // After a delete: no row is the item, none carries its subject, and the folder lost exactly that one item.
        Assert.True(DeletedItemsPurge.ReadsGone(true, ConfirmedLeftoverOutcome.NotPresent, 0, 5, 4));

        // The delete returned and a row with the subject stayed: not gone, whatever the count says.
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
}
