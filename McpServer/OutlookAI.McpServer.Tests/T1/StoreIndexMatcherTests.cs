// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <see cref="StoreIndexMatcher"/>: which store in the index is which store in Outlook. A store is tied to the one that has both
/// its name and its hash, and never by a guess. Where two stores share both, they are refused
/// (<see cref="StoreIndexMatchKind.Ambiguous"/>): neither is picked and no lookup by name takes over, because the answer could
/// hold the other one's mail.
/// <para>
/// The data files have the shapes found on a test machine, with index roots as the index spells them, and each test has its
/// control beside it.
/// </para>
/// </summary>
public sealed class StoreIndexMatcherTests
{
    private static string Hex(byte[] bytes) => Convert.ToHexString(bytes);

    private static StoreScopeInfo IndexRootOf(string ownName, string path) => TestFolders.IndexRoot(ownName, StoreHash.Compute(TestFolders.PstStoreEntryId(path)));

    // ============================================================ the rule: name and hash

    [Fact]
    public void NameAndHashBothMatch_TheStoreIsTiedToThatIndexStore_WhateverTheProfileCallsIt()
    {
        // The profile can show a data file as 'identity@vm.invalid' while its own name - its root folder's, and the one in the
        // index - is 'Outlook Data File'. The own name is what counts.
        StoreScopeInfo root = IndexRootOf("Outlook Data File", @"C:\OutlookAI-Tier\identity.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("identity@vm.invalid", @"C:\OutlookAI-Tier\identity.pst", "Outlook Data File") }, new[] { root });

        StoreIndexMatch match = Assert.Single(map.Stores);
        Assert.Equal(StoreIndexMatchKind.NameAndHash, match.Kind);
        Assert.Equal(StoreHashInput.EntryId, match.Input);
        Assert.Same(root, match.Root);
        Assert.Null(match.Note);
        Assert.Empty(map.Unclaimed);
        Assert.Equal("identity@vm.invalid", map.StoreForPrefix(root.StorePrefix)!.DisplayName);

        // Control: with the profile's name for its own, the same root is not this store's.
        StoreIndexMatch byProfileName = Assert.Single(StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("identity@vm.invalid", @"C:\OutlookAI-Tier\identity.pst", "identity@vm.invalid") }, new[] { root }).Stores);
        Assert.Equal(StoreIndexMatchKind.None, byProfileName.Kind);
    }

    [Fact]
    public void TheHashMatchesButTheNameDiffers_TheIndexStoreIsNotTheStores_AndTheNoteSaysWhy()
    {
        // What a rename leaves for some seconds: the store's hash under its old name. That is not this store's place as it is now.
        StoreScopeInfo oldName = IndexRootOf("old name", @"C:\OutlookAI-Tier\Outlook.pst");
        StoreIndexMatch match = Assert.Single(StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("tier@vm.invalid", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { oldName }).Stores);

        Assert.Equal(StoreIndexMatchKind.None, match.Kind);
        Assert.Null(match.Root);
        Assert.Contains("hash only under another name (old name($", match.Note, StringComparison.Ordinal);

        // Control: with the new root there too, the store is tied to it. The hash alone could not decide between the two.
        StoreScopeInfo newName = IndexRootOf("tier@vm.invalid", @"C:\OutlookAI-Tier\Outlook.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("tier@vm.invalid", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { oldName, newName });
        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Same(newName, map.Stores[0].Root);
        Assert.Same(oldName, Assert.Single(map.Unclaimed));
    }

    [Fact]
    public void TheNameMatchesButTheHashDiffers_TheIndexStoreIsAnothers_AndIsNeverUsed()
    {
        // The index can hold a store of the same name from another profile. A lookup by name would answer with that profile's mail.
        StoreScopeInfo otherProfiles = IndexRootOf("Outlook Data File", @"C:\OutlookAI-Tier\Outlook Data File - CorpusProfile.pst");
        StoreIndexMatch match = Assert.Single(StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("Outlook Data File", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { otherProfiles }).Stores);

        Assert.Equal(StoreIndexMatchKind.None, match.Kind);
        Assert.Null(match.Root);
        Assert.Contains("The index store of its name (Outlook Data File($", match.Note, StringComparison.Ordinal);
        Assert.Contains("carries another hash", match.Note, StringComparison.Ordinal);

        // Control: the same store, indexed, is tied to its own, and the other root stays unclaimed.
        StoreScopeInfo own = IndexRootOf("Outlook Data File", @"C:\OutlookAI-Tier\Outlook.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("Outlook Data File", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { otherProfiles, own });
        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Same(own, map.Stores[0].Root);
        Assert.Same(otherProfiles, Assert.Single(map.Unclaimed));
    }

    [Fact]
    public void TwoStoresSharingBothNameAndHash_AreRefused_NeitherIsPicked()
    {
        // One index store has the name and hash of both. Picking one would answer with mail that may be the other's.
        string path = @"C:\OutlookAI-Tier\shared.pst";
        StoreScopeInfo shared = IndexRootOf("Archive", path);
        StoreIndexIdentity a = TestFolders.PstStore("Archive A", path, "Archive");
        StoreIndexIdentity b = TestFolders.PstStore("Archive B", path, "Archive");

        StoreIndexMap map = StoreIndexMatcher.Match(new[] { a, b }, new[] { shared });

        Assert.All(map.Stores, m =>
        {
            Assert.Equal(StoreIndexMatchKind.Ambiguous, m.Kind);
            Assert.Null(m.Root);
            Assert.Same(shared, Assert.Single(m.Contested));
            Assert.Contains("The index cannot tell this store apart from", m.Note, StringComparison.Ordinal);
        });
        Assert.Equal(new[] { "Archive B" }, map.Stores[0].SharedWith);
        Assert.Equal(new[] { "Archive A" }, map.Stores[1].SharedWith);
        Assert.Empty(map.Tied);
        Assert.Null(map.StoreForPrefix(shared.StorePrefix));
        Assert.Empty(map.Unclaimed); // it belongs to one of this profile's two stores

        // Control: either store alone is tied by name and hash.
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { a }, new[] { shared }).Stores[0].Kind);
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { b }, new[] { shared }).Stores[0].Kind);
    }

    [Fact]
    public void TwoStoresSharingTheHashButNotTheName_AreEachTiedToTheirOwn()
    {
        // Two stores can have one 32-bit hash. Their names tell them apart.
        string path = @"C:\OutlookAI-Tier\collide.pst";
        StoreScopeInfo first = IndexRootOf("first", path);
        StoreScopeInfo second = IndexRootOf("second", path);

        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("one", path, "first"), TestFolders.PstStore("two", path, "second") }, new[] { first, second });

        Assert.Same(first, map.Stores[0].Root);
        Assert.Same(second, map.Stores[1].Root);
        Assert.All(map.Stores, m => Assert.Equal(StoreIndexMatchKind.NameAndHash, m.Kind));
        Assert.Equal(new[] { first, second }, map.Tied);
    }

    [Fact]
    public void TwoStoresWithOneDisplayName_EachFindTheirOwnRoot()
    {
        // A PST and its copy at another path have one name, and so two roots of that name. The hash tells them apart.
        StoreScopeInfo original = IndexRootOf("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\q98-scratch.pst");
        StoreScopeInfo copy = IndexRootOf("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\moved\q98-scratch.pst");
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[]
            {
                TestFolders.PstStore("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\moved\q98-scratch.pst"),
                TestFolders.PstStore("q98scratch@vm.invalid", @"C:\OutlookAI-Tier\q98-scratch.pst"),
            },
            new[] { original, copy });

        Assert.Same(copy, map.Stores[0].Root);
        Assert.Same(original, map.Stores[1].Root);
        Assert.All(map.Stores, m => Assert.Equal(StoreIndexMatchKind.NameAndHash, m.Kind));
    }

    [Fact]
    public void NamesCompareAsTheIndexSpellsThem_PercentEncodingCaseAndEdgeSpace()
    {
        // As the index spells it: 'q99 50% off*?x' is 'q99 50%25 off%2A%3Fx($5159380d)'.
        StoreScopeInfo root = StoreScopeInfo.FromStorePrefix(TestFolders.IndexOfOnePerson + "q99 50%25 off%2A%3Fx($5159380d)")!;
        var special = new StoreIndexIdentity("q99 50% off*?x", 3,
            new[] { new StoreHashCandidate(StoreHashInput.EntryId, 0x5159380d) }, filePath: @"C:\q99-special.pst", ownName: "q99 50% off*?x");
        Assert.Equal(StoreIndexMatchKind.NameAndHash, StoreIndexMatcher.Match(new[] { special }, new[] { root }).Stores[0].Kind);

        // Case and a trailing space do not count: addresses in the index compare without case, and reading one trims the space. Any
        // other letter does count.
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
        // Without an ID there is no hash, and without an own name no name. Either way there is nothing to match, and no store is
        // tied by its name alone.
        StoreScopeInfo root = TestFolders.IndexRoot("Archive", 0xABCDEF01);
        var noId = new StoreIndexIdentity("Archive", 3, Array.Empty<StoreHashCandidate>(), filePath: @"C:\Archive.pst", ownName: "Archive");
        StoreIndexMatch noIdMatch = StoreIndexMatcher.Match(new[] { noId }, new[] { root }).Stores[0];
        Assert.Equal(StoreIndexMatchKind.None, noIdMatch.Kind);
        Assert.Contains("Outlook did not give its store ID", noIdMatch.Note, StringComparison.Ordinal);
        Assert.True(StoreIndexMatcher.Match(new[] { noId }, new[] { root }).CannotTell(noIdMatch)); // the place of its name may be its own

        StoreIndexIdentity noName = TestFolders.PstStore("Archive", @"C:\Archive.pst", ownName: "");
        Assert.Null(noName.OwnName);
        StoreIndexMap noNameMap = StoreIndexMatcher.Match(new[] { noName }, new[] { IndexRootOf("Archive", @"C:\Archive.pst") });
        StoreIndexMatch noNameMatch = noNameMap.Stores[0];
        Assert.Equal(StoreIndexMatchKind.None, noNameMatch.Kind);
        Assert.Contains("Outlook did not give its own name", noNameMatch.Note, StringComparison.Ordinal);
        Assert.True(noNameMap.CannotTell(noNameMatch)); // and so may the place of its hash

        // Control: with nothing in the index that fits what did read, neither is there.
        Assert.False(StoreIndexMatcher.Match(new[] { noName }, new[] { root }).CannotTell(noNameMatch));
        Assert.False(StoreIndexMatcher.Match(new[] { noId }, new[] { TestFolders.IndexRoot("Other", 0xABCDEF01) }).CannotTell(noIdMatch));
    }

    [Fact]
    public void ARootWithoutAHash_IsNeverClaimed()
    {
        StoreScopeInfo noHash = StoreScopeInfo.FromStorePrefix(TestFolders.IndexOfOnePerson + "Legacy")!;
        Assert.Null(noHash.StoreHash);
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("Legacy", @"C:\OutlookAI-Tier\Outlook.pst") }, new[] { noHash });
        Assert.Equal(StoreIndexMatchKind.None, map.Stores[0].Kind);
        Assert.Same(noHash, Assert.Single(map.Unclaimed));
    }

    // ============================================================ IMAP / Outlook.com .ost

    [Fact]
    public void AnImapOrOutlookComOst_IsMatchedByNameAndHash_LikeAPst_AndNeverByNameAlone()
    {
        // Outlook reports an IMAP or Outlook.com store as olNotExchange, like a PST, but keeps it in an .ost. The same rule holds
        // for it. Windows Search may file one elsewhere, and its note says so.
        string path = @"C:\Users\a\AppData\Local\Microsoft\Outlook\bob@example.com.ost";
        var ost = new StoreIndexIdentity("bob@example.com", 3,
            StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(path)), false, false, null, null, null), filePath: path, ownName: "bob@example.com");
        Assert.False(ost.IsPstFile);

        StoreScopeInfo byNameOnly = TestFolders.IndexRoot("bob@example.com", 0x0BADF00D);
        StoreIndexMatch untied = StoreIndexMatcher.Match(new[] { ost }, new[] { byNameOnly }).Stores[0];
        Assert.Equal(StoreIndexMatchKind.None, untied.Kind);
        Assert.Contains("at a place that OutlookAI does not know", untied.Note, StringComparison.Ordinal);

        // The name the profile shows is no name of its own here: only an Exchange mailbox was seen to stand under that.
        var renamed = new StoreIndexIdentity("shown as", 3, ost.Candidates, filePath: path, ownName: "bob@example.com");
        Assert.Equal(new[] { "bob@example.com" }, renamed.NamesInIndex);

        // Control: its own name with its hash.
        StoreScopeInfo own = IndexRootOf("bob@example.com", path);
        StoreIndexMatch tied = StoreIndexMatcher.Match(new[] { ost }, new[] { byNameOnly, own }).Stores[0];
        Assert.Equal(StoreIndexMatchKind.NameAndHash, tied.Kind);
        Assert.Same(own, tied.Root);

        // That is not said of a PST.
        string pstPath = Path.ChangeExtension(path, ".PST");
        StoreIndexIdentity pst = TestFolders.PstStore("bob@example.com", pstPath);
        Assert.True(pst.IsPstFile);
        Assert.DoesNotContain("does not know", StoreIndexMatcher.Match(new[] { pst }, new[] { byNameOnly }).Stores[0].Note ?? string.Empty, StringComparison.Ordinal);
    }

    // ============================================================ Exchange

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
        // On the Exchange test machine the index files a primary mailbox (0) and an additional one (4) under the name Outlook shows
        // for it, with the hash of the signature its profile section holds. One whose kind does not read is held to the same.
        StoreIndexIdentity mailbox = Exchange(Address, type: type);
        StoreScopeInfo own = TestFolders.IndexRoot(Address, HashOf(Signature)), sameName = TestFolders.IndexRoot(Address, 0xDEADBEEF),
            sameHash = TestFolders.IndexRoot("the name before", HashOf(Signature));

        StoreIndexMatch tied = MatchOf(mailbox, sameName, sameHash, own);
        Assert.Equal((StoreIndexMatchKind.NameAndHash, StoreHashInput.ProfileMappingSignature), (tied.Kind, tied.Input!.Value));
        Assert.Same(own, tied.Root);

        // Its hash under another name does not tie it, nor its name with another hash.
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { mailbox }, new[] { sameName, sameHash });
        StoreIndexMatch untied = Assert.Single(map.Stores);
        Assert.Equal(StoreIndexMatchKind.None, untied.Kind);
        Assert.Null(untied.Root);
        Assert.Empty(map.Tied);
        Assert.Equal(new[] { sameName, sameHash }, map.Unclaimed);
        Assert.Contains("hash only under another name (the name before($", untied.Note, StringComparison.Ordinal);
        Assert.Contains("The index store of its name (" + sameName.StoreSegment + ") carries another hash", untied.Note, StringComparison.Ordinal);
        Assert.False(map.CannotTell(untied)); // it was read, so the place of its name is known to be another's
    }

    [Fact]
    public void AnExchangeMailbox_StandsUnderTheNameOutlookShows_OrItsTopFolders_AndUnderBothItIsRefused()
    {
        // That the two are always one name was not measured, so either will do.
        StoreIndexIdentity mailbox = Exchange(Address, ownName: "Alice");
        StoreScopeInfo shown = TestFolders.IndexRoot(Address, HashOf(Signature)), top = TestFolders.IndexRoot("Alice", HashOf(Signature));
        Assert.Same(shown, MatchOf(mailbox, shown).Root);
        Assert.Same(top, MatchOf(mailbox, top).Root);

        StoreIndexMatch both = MatchOf(mailbox, shown, top);
        Assert.Equal(StoreIndexMatchKind.Ambiguous, both.Kind);
        Assert.Equal(new[] { shown, top }, both.Contested);
        Assert.Contains("More than one index store carries this store's own name and hash", both.Note, StringComparison.Ordinal);

        // A label in place of a name that would not read is no name.
        Assert.Equal(StoreIndexMatchKind.None, MatchOf(Exchange(Address, nameUnreadable: true), shown).Kind);
        Assert.Same(top, MatchOf(Exchange(Address, ownName: "Alice", nameUnreadable: true), shown, top).Root);
    }

    [Fact]
    public void AnExchangeMailboxWhoseSignatureDoesNotRead_IsTiedToNothing_AndThePlaceOfItsNameMayBeItsOwn()
    {
        StoreScopeInfo byName = TestFolders.IndexRoot(Address, HashOf(Signature));
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { Exchange(Address, signature: null) }, new[] { byName });

        StoreIndexMatch untied = Assert.Single(map.Stores);
        Assert.Equal(StoreIndexMatchKind.None, untied.Kind);
        Assert.Contains("Outlook did not give what the index makes an Exchange mailbox's hash of", untied.Note, StringComparison.Ordinal);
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
        // By its hash alone the mailbox would claim the data file's place, and both would be refused.
        const string path = @"C:\a.pst";
        StoreScopeInfo file = IndexRootOf("a", path);
        StoreIndexIdentity pst = TestFolders.PstStore("a", path);
        var sameHash = new StoreIndexIdentity("b", 0, StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(path)), true, false, null, null, null));
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { pst, sameHash }, new[] { file });
        Assert.Same(file, map.Stores[0].Root);
        Assert.Equal(StoreIndexMatchKind.None, map.Stores[1].Kind);

        StoreScopeInfo one = TestFolders.IndexRoot(Address, HashOf(Signature)), two = TestFolders.IndexRoot("bob@example.com", HashOf(Signature));
        map = StoreIndexMatcher.Match(new[] { Exchange(Address), Exchange("bob@example.com", type: 4) }, new[] { two, one });
        Assert.Equal(new[] { one, two }, map.Tied);

        // With one name as well nothing tells them apart, and neither is picked.
        map = StoreIndexMatcher.Match(new[] { Exchange(Address), Exchange(Address, type: 4) }, new[] { one });
        Assert.All(map.Stores, m => Assert.Equal(StoreIndexMatchKind.Ambiguous, m.Kind));
        Assert.True(map.CannotTell(map.Stores[0]));
    }

    [Fact]
    public void PublicFolders_AreHeldToTheRule_AndTheNoteSaysThatNoSearchCoversThem()
    {
        StoreIndexIdentity folders = new("Public Folders", 2, StoreHash.Candidates("00112233", true, true, null, Signature, null));
        StoreScopeInfo own = TestFolders.IndexRoot("Public Folders", StoreHash.Compute(Convert.FromHexString(Signature), publicStore: true));
        Assert.Same(own, MatchOf(folders, own).Root);
        Assert.Contains("no search covers them", MatchOf(folders, TestFolders.IndexRoot("Public Folders", HashOf(Signature))).Note, StringComparison.Ordinal);
    }

    /// <summary>A person or an AI reads it. How the matching was made, and how sure its maker was of it, is no fault of this PC.</summary>
    [Fact]
    public void ANote_SaysWhatItMeansForASearch_AndNothingOfHowTheMatchingWasMade()
    {
        string path = @"C:\Data\box.ost";
        StoreIndexIdentity[] untied =
        {
            new("Public Folders", 2, StoreHash.Candidates("00112233", true, true, null, Signature, null)),
            new("No id", 3, Array.Empty<StoreHashCandidate>(), filePath: path, ownName: "No id"),
            new("Box", 3, StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(path)), false, false, null, null, null), filePath: path, ownName: "Box"),
            Exchange(Address, signature: null),
            Exchange("bob@example.com"),
        };
        StoreIndexMap map = StoreIndexMatcher.Match(untied, new[] { TestFolders.IndexRoot("Box", 1), TestFolders.IndexRoot(Address, 2), TestFolders.IndexRoot("bob@example.com", 3), TestFolders.IndexRoot("old", HashOf(Signature)) });
        Assert.All(map.Stores, m => Assert.Contains("search", m.Note, StringComparison.Ordinal));
        foreach (string inside in new[] { "measured", "documented", "hash input", "mapping signature", "attributed" })
        {
            Assert.All(map.Stores, m => Assert.DoesNotContain(inside, m.Note, StringComparison.Ordinal));
        }
    }

    [Fact]
    public void ADelegateStore_IsNeverAStoreOfItsOwn()
    {
        StoreIndexIdentity host = TestFolders.PstStore("host", @"C:\h.pst");
        var delegated = new StoreIndexIdentity("Ann", 1, StoreHash.Candidates(Hex(TestFolders.PstStoreEntryId(@"C:\h.pst")), true, false, null, null, null));
        StoreScopeInfo root = IndexRootOf("host", @"C:\h.pst");

        StoreIndexMap map = StoreIndexMatcher.Match(new[] { host, delegated }, new[] { root });

        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Equal(StoreIndexMatchKind.Delegate, map.Stores[1].Kind);
        Assert.Null(map.Stores[1].Root);
    }
}
