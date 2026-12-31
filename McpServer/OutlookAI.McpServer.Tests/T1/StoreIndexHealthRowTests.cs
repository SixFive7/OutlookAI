// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using System.Text.Json;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pins what outlook_health SAYS about how each store was tied to the index (Q92/Q99, Q113):
/// <c>index.perStore[].matchedBy / matchedInput / indexStore / matchNote</c> and
/// <c>index.storesNotInProfile</c>. Built from the real matcher over one profile holding every
/// kind of store the rule tells apart, so each wire value is pinned against the case that
/// produces it - and against the neighbouring case that must not.
/// </summary>
public sealed class StoreIndexHealthRowTests
{
    private const string Root = "mapi16://{S-1-5-21-1-2-3-1000}/";

    private static StoreIndexIdentity PstStore(string displayName, string path, string ownName)
        => new(displayName, 3, StoreHash.Candidates(Convert.ToHexString(TestFolders.PstStoreEntryId(path)), false, false, null, null, null),
            filePath: path, ownName: ownName);

    private static StoreScopeInfo IndexRoot(string ownName, uint hash)
        => StoreScopeInfo.FromStorePrefix(Root + ownName + "($" + hash.ToString("x", System.Globalization.CultureInfo.InvariantCulture) + ")")!;

    // One profile: a PST indexed under its own (different) name, a PST the index lacks, an
    // Exchange mailbox tied by its name and its signature's hash, one whose hash is not in the index, a
    // delegate - and, in the index, another profile's store of the missing PST's name.
    private static readonly StoreIndexIdentity IdentityPst = PstStore("identity@vm.invalid", @"C:\OutlookAI-Tier\identity.pst", "Outlook Data File");
    private static readonly StoreIndexIdentity MissingPst = PstStore("archive", @"C:\OutlookAI-Tier\archive.pst", "archive");
    private static readonly StoreIndexIdentity TiedExchange = new("alice@example.com", 0,
        StoreHash.Candidates("00112233", true, false, "0A0B0C0D", null, null), filePath: @"C:\Users\a\alice.ost");
    private static readonly StoreIndexIdentity UntiedExchange = new("bob@example.com", 4,
        StoreHash.Candidates("44556677", true, false, "0E0F1011", null, null), filePath: @"C:\Users\a\bob.ost");
    private static readonly StoreIndexIdentity Delegate = new("Ann", 1, Array.Empty<StoreHashCandidate>());

    private static readonly StoreScopeInfo IdentityRoot = IndexRoot("Outlook Data File", StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\OutlookAI-Tier\identity.pst")));
    private static readonly StoreScopeInfo AliceRoot = IndexRoot("alice@example.com", StoreHash.Compute(new byte[] { 0x0A, 0x0B, 0x0C, 0x0D }));
    private static readonly StoreScopeInfo BobRoot = IndexRoot("bob@example.com", 0x13579BDF);
    private static readonly StoreScopeInfo OtherProfiles = IndexRoot("archive", StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\Other\archive.pst")));

    private static StoreIndexMap Map() => StoreIndexMatcher.Match(
        new[] { IdentityPst, MissingPst, TiedExchange, UntiedExchange, Delegate },
        new[] { IdentityRoot, AliceRoot, BobRoot, OtherProfiles });

    [Fact]
    public void EachStoreSaysHowItWasTied()
    {
        StoreIndexMap map = Map();

        // The rule: name and hash, both the store's own.
        StoreStaleness identity = MailService.DescribeStoreMatch(map.Stores[0]);
        Assert.Equal(("identity@vm.invalid", "nameAndHash", "entryId", "Outlook Data File($b25ac20a)"),
            (identity.Store, identity.MatchedBy, identity.MatchedInput, identity.IndexStore));
        Assert.Null(identity.MatchNote);

        // The PST the index lacks says so, although a store of its name is indexed, and its note names the near miss, so
        // nobody has to wonder why.
        StoreStaleness missing = MailService.DescribeStoreMatch(map.Stores[1]);
        Assert.Equal(("none", (string?)null, (string?)null), (missing.MatchedBy, missing.MatchedInput, missing.IndexStore));
        Assert.Contains(OtherProfiles.StoreSegment, missing.MatchNote, StringComparison.Ordinal);
        Assert.Contains("carries another hash", missing.MatchNote, StringComparison.Ordinal);

        // An Exchange mailbox by the same rule (Q113 (b); by its hash alone until 2026-12-28), and one whose hash the index
        // does not carry by nothing: a place of its name used to be reported as its own, matchedBy displayName.
        StoreStaleness alice = MailService.DescribeStoreMatch(map.Stores[2]);
        Assert.Equal(("nameAndHash", "mappingSignature", AliceRoot.StoreSegment), (alice.MatchedBy, alice.MatchedInput, alice.IndexStore));
        StoreStaleness bob = MailService.DescribeStoreMatch(map.Stores[3]);
        Assert.Equal(("none", (string?)null, (string?)null), (bob.MatchedBy, bob.MatchedInput, bob.IndexStore));
        Assert.Contains("the index store of its name (bob@example.com($13579bdf)) carries another hash", bob.MatchNote, StringComparison.Ordinal);

        StoreStaleness ann = MailService.DescribeStoreMatch(map.Stores[4]);
        Assert.Equal(("delegateFolder", (string?)null), (ann.MatchedBy, ann.IndexStore));
    }

    [Fact]
    public void TwoStoresTheIndexCannotTellApart_SayAmbiguous_AndNameEachOther()
    {
        // Two PSTs sharing both the name and the hash of one index store (the same entry ID, as a
        // stand-in for a 32-bit collision under one name).
        string path = @"C:\OutlookAI-Tier\shared.pst";
        StoreScopeInfo shared = IndexRoot("Archive", StoreHash.Compute(TestFolders.PstStoreEntryId(path)));
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("Archive A", path, "Archive"), PstStore("Archive B", path, "Archive") }, new[] { shared });

        StoreStaleness a = MailService.DescribeStoreMatch(map.Stores[0]);
        Assert.Equal(("ambiguous", (string?)null, shared.StoreSegment), (a.MatchedBy, a.MatchedInput, a.IndexStore));
        Assert.Contains("'Archive B'", a.MatchNote, StringComparison.Ordinal);

        StoreStaleness b = MailService.DescribeStoreMatch(map.Stores[1]);
        Assert.Equal("ambiguous", b.MatchedBy);
        Assert.Contains("'Archive A'", b.MatchNote, StringComparison.Ordinal);

        // Not "not in this profile": the index store is this profile's, only not attributable.
        Assert.Empty(map.Unclaimed);

        // The problem outlook_health raises names both, and says what happens to searches.
        string problem = MailService.DescribeUnmatchableStores(new[] { "Archive A", "Archive B" });
        Assert.Contains("Archive A, Archive B", problem, StringComparison.Ordinal);
        Assert.Contains("a search that covers one is refused while it holds mail", problem, StringComparison.Ordinal);
        Assert.Contains("Rename one store of each pair in Outlook", problem, StringComparison.Ordinal);
    }

    [Fact]
    public void ARenamesLeftoverRoot_IsNotTheStores_AndTheRowExplains()
    {
        // The store's hash under its OLD name only: not tied - the pre-Q113 rule took that root -
        // and the note says what the leftover is.
        StoreScopeInfo leftover = IndexRoot("old name", StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\OutlookAI-Tier\identity.pst")));
        StoreIndexMatch match = Assert.Single(StoreIndexMatcher.Match(new[] { IdentityPst }, new[] { leftover }).Stores);

        StoreStaleness row = MailService.DescribeStoreMatch(match);

        Assert.Equal("none", row.MatchedBy);
        Assert.Contains("hash only under another name (old name($b25ac20a))", row.MatchNote, StringComparison.Ordinal);

        // Control: with its current root listed too, it is tied there and nothing is noted.
        StoreIndexMatch tied = Assert.Single(StoreIndexMatcher.Match(new[] { IdentityPst }, new[] { leftover, IdentityRoot }).Stores);
        StoreStaleness tiedRow = MailService.DescribeStoreMatch(tied);
        Assert.Equal(("nameAndHash", "Outlook Data File($b25ac20a)"), (tiedRow.MatchedBy, tiedRow.IndexStore));
        Assert.Null(tiedRow.MatchNote);
    }

    [Fact]
    public void ThePlacesOfNoMailboxHere_AreTheUnclaimedOnes_AlsoWhereOneHasTheNameOfAnOpenMailbox()
    {
        // index.storesNotInProfile, and the ground no search gives a hit from: the other profile's 'archive', and the one of
        // bob's name that is not bob's as he is now.
        StoreIndexMap map = Map();
        Assert.Equal(new[] { BobRoot, OtherProfiles }, map.Unclaimed);
        Assert.Equal(new[] { IdentityRoot, AliceRoot }, map.Tied);
    }

    [Fact]
    public void TheMatchFields_TravelUnderTheirWireNames()
    {
        // The tools' own serializer settings (OutlookTools: web defaults, nulls omitted).
        var options = new JsonSerializerOptions(JsonSerializerDefaults.Web)
        {
            DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
        };
        StoreStaleness row = MailService.DescribeStoreMatch(Map().Stores[0]);
        string json = JsonSerializer.Serialize(row, options);

        Assert.Contains("\"matchedBy\":\"nameAndHash\"", json, StringComparison.Ordinal);
        Assert.Contains("\"matchedInput\":\"entryId\"", json, StringComparison.Ordinal);
        Assert.Contains("\"indexStore\":\"Outlook Data File($b25ac20a)\"", json, StringComparison.Ordinal);
        Assert.DoesNotContain("matchNote", json, StringComparison.Ordinal);
    }
}
