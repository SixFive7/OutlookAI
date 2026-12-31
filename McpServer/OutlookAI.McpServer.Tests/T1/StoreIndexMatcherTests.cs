// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pins <see cref="StoreIndexMatcher"/> - which index store is which Outlook store (Q92/Q99) - to
/// the maintainer's Q113 (a) decision of 2026-10-03: DETERMINISTIC MATCHING, NEVER A GUESS. A store
/// is tied to the index store whose NAME is its name AND whose HASH is its hash; the index URL carries both, so where two
/// stores differ in either the match is certain, and where two share both, the store is refused
/// (<see cref="StoreIndexMatchKind.Ambiguous"/>) - never picked, and never handed to a name lookup.
/// An Exchange mailbox is held to the same rule since its name and its hash's input were measured (Q113 (b)).
/// <para>
/// Every PST shape is one MEASURED on the indexed test guest (Docs/live-tier-on-the-vm.md section 8
/// item 24), driven through the pure matcher with index roots built the way the index spells them.
/// Each test pairs the case with its control, so the rule is pinned from both sides.
/// </para>
/// </summary>
public sealed class StoreIndexMatcherTests
{
    private const string Root = "mapi16://{S-1-5-21-1-2-3-1000}/";

    private static string Hex(byte[] bytes) => Convert.ToHexString(bytes);

    /// <summary>A PST as Outlook reports it: profile name, StoreID, not Exchange, a .pst path, and its own (root folder) name.</summary>
    private static StoreIndexIdentity PstStore(string displayName, string path, string? ownName = null)
        => new(displayName, 3, StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(path)), false, false, null, null, null),
            filePath: path, ownName: ownName ?? displayName);

    /// <summary>An index root as the DIRECTORY listing returns it: the store's own name and its hash.</summary>
    private static StoreScopeInfo IndexRoot(string ownName, uint hash)
        => StoreScopeInfo.FromStorePrefix(Root + ownName + "($" + hash.ToString("x", System.Globalization.CultureInfo.InvariantCulture) + ")")!;

    private static StoreScopeInfo IndexRootOf(string ownName, string path) => IndexRoot(ownName, StoreHash.Compute(TestFolders.PstStoreEntryId(path)));

    // ============================================================ the rule: name AND hash

    [Fact]
    public void NameAndHashBothMatch_TheStoreIsTiedToThatIndexStore_WhateverTheProfileCallsIt()
    {
        // The measured identity store: Store.DisplayName 'identity@vm.invalid', own name (root
        // folder, and the index's) 'Outlook Data File'. The match is on the OWN name.
        StoreScopeInfo root = IndexRootOf("Outlook Data File", @"C:\OutlookAI-Tier\identity.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("identity@vm.invalid", @"C:\OutlookAI-Tier\identity.pst", "Outlook Data File") }, new[] { root });

        StoreIndexMatch match = Assert.Single(map.Stores);
        Assert.Equal(StoreIndexMatchKind.NameAndHash, match.Kind);
        Assert.Equal(StoreHashInput.EntryId, match.Input);
        Assert.Same(root, match.Root);
        Assert.Null(match.Note);
        Assert.Empty(map.Unclaimed);
        Assert.Equal("identity@vm.invalid", map.StoreForPrefix(root.StorePrefix)!.DisplayName);

        // Control: matched against the PROFILE's name instead, the same root is not this store's.
        StoreIndexMatch byProfileName = Assert.Single(StoreIndexMatcher.Match(
            new[] { PstStore("identity@vm.invalid", @"C:\OutlookAI-Tier\identity.pst", "identity@vm.invalid") }, new[] { root }).Stores);
        Assert.Equal(StoreIndexMatchKind.None, byProfileName.Kind);
    }

    [Fact]
    public void TheHashMatchesButTheNameDiffers_TheIndexStoreIsNotTheStores_AndTheNoteSaysWhy()
    {
        // A rename: the index still holds the store's hash under its OLD name (measured: the old
        // root goes within seconds, the new one comes back under the new name). Same hash, other
        // name - not this store's index store as it is now.
        StoreScopeInfo oldName = IndexRootOf("old name", @"C:\OutlookAI-Tier\Outlook.pst");
        StoreIndexMatch match = Assert.Single(StoreIndexMatcher.Match(
            new[] { PstStore("tier@vm.invalid", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { oldName }).Stores);

        Assert.Equal(StoreIndexMatchKind.None, match.Kind);
        Assert.Null(match.Root);
        Assert.Contains("hash only under another name (old name($", match.Note, StringComparison.Ordinal);

        // Control: with the new root there too, the store is tied to it - the case the hash alone
        // could not decide (two index stores carried the hash, and the pre-Q113 rule refused both).
        StoreScopeInfo newName = IndexRootOf("tier@vm.invalid", @"C:\OutlookAI-Tier\Outlook.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("tier@vm.invalid", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { oldName, newName });
        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Same(newName, map.Stores[0].Root);
        Assert.Same(oldName, Assert.Single(map.Unclaimed));
    }

    [Fact]
    public void TheNameMatchesButTheHashDiffers_TheIndexStoreIsAnothers_AndIsNeverUsed()
    {
        // The guest's index held another PROFILE's 'Outlook Data File'. A name lookup scoped this
        // profile's store to that one - answering with the other profile's mail.
        StoreScopeInfo otherProfiles = IndexRootOf("Outlook Data File", @"C:\OutlookAI-Tier\Outlook Data File - CorpusProfile.pst");
        StoreIndexMatch match = Assert.Single(StoreIndexMatcher.Match(
            new[] { PstStore("Outlook Data File", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { otherProfiles }).Stores);

        Assert.Equal(StoreIndexMatchKind.None, match.Kind);
        Assert.Null(match.Root);
        Assert.Contains("the index store of its name (Outlook Data File($", match.Note, StringComparison.Ordinal);
        Assert.Contains("carries another hash", match.Note, StringComparison.Ordinal);

        // Control: the same store, indexed - tied to its own, and the other root still unclaimed.
        StoreScopeInfo own = IndexRootOf("Outlook Data File", @"C:\OutlookAI-Tier\Outlook.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("Outlook Data File", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { otherProfiles, own });
        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Same(own, map.Stores[0].Root);
        Assert.Same(otherProfiles, Assert.Single(map.Unclaimed));
    }

    [Fact]
    public void TwoStoresSharingBothNameAndHash_AreRefused_NeitherIsPicked()
    {
        // The index itself cannot tell these apart: one index store carries the name and hash of
        // both. Picking one would answer with mail that may be the other's.
        string path = @"C:\OutlookAI-Tier\shared.pst";
        StoreScopeInfo shared = IndexRootOf("Archive", path);
        StoreIndexIdentity a = PstStore("Archive A", path, "Archive");
        StoreIndexIdentity b = PstStore("Archive B", path, "Archive");

        StoreIndexMap map = StoreIndexMatcher.Match(new[] { a, b }, new[] { shared });

        Assert.All(map.Stores, m =>
        {
            Assert.Equal(StoreIndexMatchKind.Ambiguous, m.Kind);
            Assert.Null(m.Root);
            Assert.Same(shared, Assert.Single(m.Contested));
            Assert.Contains("cannot tell this store apart from", m.Note, StringComparison.Ordinal);
        });
        Assert.Equal(new[] { "Archive B" }, map.Stores[0].SharedWith);
        Assert.Equal(new[] { "Archive A" }, map.Stores[1].SharedWith);
        Assert.Empty(map.Tied);
        Assert.Null(map.StoreForPrefix(shared.StorePrefix));
        Assert.Empty(map.Unclaimed); // the index store is this profile's - only not attributable

        // Control: either store alone is tied by name and hash.
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { a }, new[] { shared }).Stores[0].Kind);
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { b }, new[] { shared }).Stores[0].Kind);
    }

    [Fact]
    public void TwoStoresSharingTheHashButNotTheName_AreEachTiedToTheirOwn()
    {
        // The other half of "the URL carries both": a hash two stores share (a 32-bit collision)
        // no longer refuses both, because the name tells them apart.
        string path = @"C:\OutlookAI-Tier\collide.pst";
        StoreScopeInfo first = IndexRootOf("first", path);
        StoreScopeInfo second = IndexRootOf("second", path);

        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("one", path, "first"), PstStore("two", path, "second") }, new[] { first, second });

        Assert.Same(first, map.Stores[0].Root);
        Assert.Same(second, map.Stores[1].Root);
        Assert.All(map.Stores, m => Assert.Equal(StoreIndexMatchKind.NameAndHash, m.Kind));
        Assert.Equal(new[] { first, second }, map.Tied);
    }

    [Fact]
    public void TwoStoresWithOneDisplayName_EachFindTheirOwnRoot()
    {
        // Measured: a PST and its copy at another path, both named 'q98scratch@vm.invalid', two
        // roots of that name. The hash tells them apart; the display name cannot.
        StoreScopeInfo original = IndexRootOf("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\q98-scratch.pst");
        StoreScopeInfo copy = IndexRootOf("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\moved\q98-scratch.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[]
            {
                PstStore("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\moved\q98-scratch.pst"),
                PstStore("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\q98-scratch.pst"),
            },
            new[] { original, copy });

        Assert.Same(copy, map.Stores[0].Root);
        Assert.Same(original, map.Stores[1].Root);
        Assert.All(map.Stores, m => Assert.Equal(StoreIndexMatchKind.NameAndHash, m.Kind));
    }

    [Fact]
    public void NamesCompareAsTheIndexSpellsThem_PercentEncodingCaseAndEdgeSpace()
    {
        // Measured: 'q99 50% off*?x' is spelled 'q99 50%25 off%2A%3Fx($5159380d)' in the index.
        StoreScopeInfo root = StoreScopeInfo.FromStorePrefix(Root + "q99 50%25 off%2A%3Fx($5159380d)")!;
        var special = new StoreIndexIdentity("q99 50% off*?x", 3,
            new[] { new StoreHashCandidate(StoreHashInput.EntryId, 0x5159380d) }, filePath: @"C:\q99-special.pst", ownName: "q99 50% off*?x");
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { special }, new[] { root }).Stores[0].Kind);

        // Case and a trailing space do not count (the server treats index prefixes as
        // case-insensitive, and the URL parser trims a trailing space); any other letter does.
        var cased = new StoreIndexIdentity("x", 3,
            new[] { new StoreHashCandidate(StoreHashInput.EntryId, 0x5159380d) }, filePath: @"C:\x.pst", ownName: "Q99 50% OFF*?X ");
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { cased }, new[] { root }).Stores[0].Kind);
        var other = new StoreIndexIdentity("x", 3,
            new[] { new StoreHashCandidate(StoreHashInput.EntryId, 0x5159380d) }, filePath: @"C:\x.pst", ownName: "q99 50% off*?y");
        Assert.Equal(StoreIndexMatchKind.None, StoreIndexMatcher.Match(new[] { other }, new[] { root }).Stores[0].Kind);
    }

    [Fact]
    public void AStoreWithoutAReadableIdOrOwnName_IsTiedToNothing_NeverByWhatIsLeft()
    {
        // No id: no hash. No own name: no name. Either way there is no name-and-hash to match, and
        // no store falls back to its name alone (Q113 (a)).
        StoreScopeInfo root = IndexRoot("Archive", 0xABCDEF01);
        var noId = new StoreIndexIdentity("Archive", 3, Array.Empty<StoreHashCandidate>(), filePath: @"C:\Archive.pst", ownName: "Archive");
        StoreIndexMatch noIdMatch = StoreIndexMatcher.Match(new[] { noId }, new[] { root }).Stores[0];
        Assert.Equal(StoreIndexMatchKind.None, noIdMatch.Kind);
        Assert.Contains("store ID would not read", noIdMatch.Note, StringComparison.Ordinal);
        Assert.True(StoreIndexMatcher.Match(new[] { noId }, new[] { root }).CannotTell(noIdMatch)); // the place of its name may be its own

        StoreIndexIdentity noName = PstStore("Archive", @"C:\Archive.pst", ownName: "");
        Assert.Null(noName.OwnName);
        StoreIndexMap noNameMap = StoreIndexMatcher.Match(new[] { noName }, new[] { IndexRootOf("Archive", @"C:\Archive.pst") });
        StoreIndexMatch noNameMatch = noNameMap.Stores[0];
        Assert.Equal(StoreIndexMatchKind.None, noNameMatch.Kind);
        Assert.Contains("own name (its root folder's) would not read", noNameMatch.Note, StringComparison.Ordinal);
        Assert.True(noNameMap.CannotTell(noNameMatch)); // and so may the place of its hash

        // Control: with nothing in the index that fits what did read, neither is there.
        Assert.False(StoreIndexMatcher.Match(new[] { noName }, new[] { root }).CannotTell(noNameMatch));
        Assert.False(StoreIndexMatcher.Match(new[] { noId }, new[] { IndexRoot("Other", 0xABCDEF01) }).CannotTell(noIdMatch));
    }

    [Fact]
    public void ARootWithoutAHash_IsNeverClaimed()
    {
        StoreScopeInfo noHash = StoreScopeInfo.FromStorePrefix(Root + "Legacy")!;
        Assert.Null(noHash.StoreHash);
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("Legacy", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { noHash });
        Assert.Equal(StoreIndexMatchKind.None, map.Stores[0].Kind);
        Assert.Same(noHash, Assert.Single(map.Unclaimed));
    }

    // ============================================================ IMAP / Outlook.com .ost

    [Fact]
    public void AnImapOrOutlookComOst_IsMatchedByNameAndHash_LikeAPst_AndNeverByNameAlone()
    {
        // Outlook reports an IMAP or Outlook.com (EAS) store as olNotExchange, like a PST, in an
        // .ost. It is held to the same rule: tied when its own name and its entry-ID hash are both
        // in the index, tied to NOTHING otherwise. Its input is documented, not measured, and its note says so.
        string path = @"C:\Users\a\AppData\Local\Microsoft\Outlook\bob@example.com.ost";
        var ost = new StoreIndexIdentity("bob@example.com", 3,
            StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(path)), false, false, null, null, null), filePath: path, ownName: "bob@example.com");
        Assert.False(ost.IsPstFile);

        StoreScopeInfo byNameOnly = IndexRoot("bob@example.com", 0x0BADF00D);
        StoreIndexMatch untied = StoreIndexMatcher.Match(new[] { ost }, new[] { byNameOnly }).Stores[0];
        Assert.Equal(StoreIndexMatchKind.None, untied.Kind);
        Assert.Contains("documented, not measured", untied.Note, StringComparison.Ordinal);

        // Its display name is no name of its own here: only an Exchange mailbox was measured to stand under that.
        var renamed = new StoreIndexIdentity("shown as", 3, ost.Candidates, filePath: path, ownName: "bob@example.com");
        Assert.Equal(new[] { "bob@example.com" }, renamed.NamesInIndex);

        // Control: its own name with its hash - tied.
        StoreScopeInfo own = IndexRootOf("bob@example.com", path);
        StoreIndexMatch tied = StoreIndexMatcher.Match(new[] { ost }, new[] { byNameOnly, own }).Stores[0];
        Assert.Equal(StoreIndexMatchKind.NameAndHash, tied.Kind);
        Assert.Same(own, tied.Root);

        // And the PST of the same name, missing from the index, says nothing about measurement.
        string pstPath = Path.ChangeExtension(path, ".PST");
        StoreIndexIdentity pst = PstStore("bob@example.com", pstPath);
        Assert.True(pst.IsPstFile);
        Assert.DoesNotContain("not measured", StoreIndexMatcher.Match(new[] { pst }, new[] { byNameOnly }).Stores[0].Note ?? string.Empty, StringComparison.Ordinal);
    }

    // ============================================================ Exchange (Q113 (b))

    private const string Signature = "8899AABBCCDDEEFF0011223344556677", Address = "alice@example.com";

    private static uint HashOf(string signature) => StoreHash.Compute(Convert.FromHexString(signature));

    /// <summary>A cached Exchange mailbox whose profile section gives this mapping signature, or none.</summary>
    private static StoreIndexIdentity Exchange(
        string displayName, string? signature = Signature, int? type = 0, string? ownName = null, bool nameUnreadable = false)
        => new(displayName, type, StoreHash.Candidates("00112233", true, false, null, signature, @"C:\Users\a\alice.ost"), nameUnreadable, ownName: ownName);

    private static StoreIndexMatch MatchOf(StoreIndexIdentity store, params StoreScopeInfo[] roots)
        => Assert.Single(StoreIndexMatcher.Match(new[] { store }, roots).Stores);

    [Theory]
    [InlineData(0)]
    [InlineData(4)]
    [InlineData(null)]
    public void AnExchangeMailbox_IsTiedByItsNameAndTheHashOfItsSignature_AndNeverByOneOfTheTwo(int? type)
    {
        // Measured on the Exchange VM for a primary mailbox (0) and an additional one (4): the index files it under the name
        // Outlook shows for it, with the hash of the signature its profile section holds. One whose kind does not read is
        // held to the same.
        StoreIndexIdentity mailbox = Exchange(Address, type: type);
        StoreScopeInfo own = IndexRoot(Address, HashOf(Signature)), sameName = IndexRoot(Address, 0xDEADBEEF),
            sameHash = IndexRoot("the name before", HashOf(Signature));

        StoreIndexMatch tied = MatchOf(mailbox, sameName, sameHash, own);
        Assert.Equal((StoreIndexMatchKind.NameAndHash, StoreHashInput.ProfileMappingSignature), (tied.Kind, tied.Input!.Value));
        Assert.Same(own, tied.Root);

        // The hash alone tied it until 2026-12-28, whatever the name, and without a hash that fits the name alone did.
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { mailbox }, new[] { sameName, sameHash });
        StoreIndexMatch untied = Assert.Single(map.Stores);
        Assert.Equal(StoreIndexMatchKind.None, untied.Kind);
        Assert.Null(untied.Root);
        Assert.Empty(map.Tied);
        Assert.Equal(new[] { sameName, sameHash }, map.Unclaimed);
        Assert.Contains("hash only under another name (the name before($", untied.Note, StringComparison.Ordinal);
        Assert.Contains("the index store of its name (" + sameName.StoreSegment + ") carries another hash", untied.Note, StringComparison.Ordinal);
        Assert.False(map.CannotTell(untied)); // it was read, so the place of its name is known to be another's
    }

    [Fact]
    public void AnExchangeMailbox_StandsUnderTheNameOutlookShows_OrItsTopFolders_AndUnderBothItIsRefused()
    {
        // That the two are always one name was not measured, so either will do.
        StoreIndexIdentity mailbox = Exchange(Address, ownName: "Alice");
        StoreScopeInfo shown = IndexRoot(Address, HashOf(Signature)), top = IndexRoot("Alice", HashOf(Signature));
        Assert.Same(shown, MatchOf(mailbox, shown).Root);
        Assert.Same(top, MatchOf(mailbox, top).Root);

        StoreIndexMatch both = MatchOf(mailbox, shown, top);
        Assert.Equal(StoreIndexMatchKind.Ambiguous, both.Kind);
        Assert.Equal(new[] { shown, top }, both.Contested);
        Assert.Contains("more than one index store carries this store's own name and hash", both.Note, StringComparison.Ordinal);

        // A label in place of a name that would not read is no name.
        Assert.Equal(StoreIndexMatchKind.None, MatchOf(Exchange(Address, nameUnreadable: true), shown).Kind);
        Assert.Same(top, MatchOf(Exchange(Address, ownName: "Alice", nameUnreadable: true), shown, top).Root);
    }

    [Fact]
    public void AnExchangeMailboxWhoseSignatureDoesNotRead_IsTiedToNothing_AndThePlaceOfItsNameMayBeItsOwn()
    {
        StoreScopeInfo byName = IndexRoot(Address, HashOf(Signature));
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { Exchange(Address, signature: null) }, new[] { byName });

        StoreIndexMatch untied = Assert.Single(map.Stores);
        Assert.Equal(StoreIndexMatchKind.None, untied.Kind);
        Assert.Contains("its mapping signature, of which the index makes an Exchange mailbox's hash, would not read", untied.Note, StringComparison.Ordinal);
        Assert.Contains("(" + byName.StoreSegment + ") may be its own or another store's", untied.Note, StringComparison.Ordinal);
        Assert.True(map.CannotTell(untied));

        // With no place of its name there is nothing to be in doubt about, and one another store is tied to is that store's.
        Assert.False(StoreIndexMatcher.Match(new[] { Exchange(Address, signature: null) }, Array.Empty<StoreScopeInfo>()).CannotTell(untied));
        StoreIndexMap taken = StoreIndexMatcher.Match(new[] { Exchange(Address, signature: null), Exchange(Address) }, new[] { byName });
        Assert.False(taken.CannotTell(taken.Stores[0]));
        Assert.Same(byName, taken.Stores[1].Root);
    }

    [Fact]
    public void AMailboxAndADataFileOfOneHash_AndTwoMailboxesOfOneSignature_AreToldApartByTheirNames()
    {
        // By its hash alone the mailbox laid claim to the data file's place, and both were refused.
        const string path = @"C:\a.pst";
        StoreScopeInfo file = IndexRootOf("a", path);
        StoreIndexIdentity pst = PstStore("a", path);
        var sameHash = new StoreIndexIdentity("b", 0, StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(path)), true, false, null, null, null));
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { pst, sameHash }, new[] { file });
        Assert.Same(file, map.Stores[0].Root);
        Assert.Equal(StoreIndexMatchKind.None, map.Stores[1].Kind);

        StoreScopeInfo one = IndexRoot(Address, HashOf(Signature)), two = IndexRoot("bob@example.com", HashOf(Signature));
        map = StoreIndexMatcher.Match(new[] { Exchange(Address), Exchange("bob@example.com", type: 4) }, new[] { two, one });
        Assert.Equal(new[] { one, two }, map.Tied);

        // With one name as well nothing tells them apart, and neither is picked.
        map = StoreIndexMatcher.Match(new[] { Exchange(Address), Exchange(Address, type: 4) }, new[] { one });
        Assert.All(map.Stores, m => Assert.Equal(StoreIndexMatchKind.Ambiguous, m.Kind));
        Assert.True(map.CannotTell(map.Stores[0]));
    }

    [Fact]
    public void PublicFolders_AreHeldToTheRule_AndTheNoteSaysThatTheirsWasNotMeasured()
    {
        StoreIndexIdentity folders = new("Public Folders", 2, StoreHash.Candidates("00112233", true, true, null, Signature, null));
        StoreScopeInfo own = IndexRoot("Public Folders", StoreHash.Compute(Convert.FromHexString(Signature), publicStore: true));
        Assert.Same(own, MatchOf(folders, own).Root);
        Assert.Contains("the index files public folders was not measured", MatchOf(folders, IndexRoot("Public Folders", HashOf(Signature))).Note, StringComparison.Ordinal);
    }

    [Fact]
    public void ADelegateStore_IsNeverAStoreOfItsOwn()
    {
        StoreIndexIdentity host = PstStore("host", @"C:\h.pst");
        var delegated = new StoreIndexIdentity("Ann", 1, StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(@"C:\h.pst")), true, false, null, null, null));
        StoreScopeInfo root = IndexRootOf("host", @"C:\h.pst");

        StoreIndexMap map = StoreIndexMatcher.Match(new[] { host, delegated }, new[] { root });

        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Equal(StoreIndexMatchKind.Delegate, map.Stores[1].Kind);
        Assert.Null(map.Stores[1].Root);
    }
}
