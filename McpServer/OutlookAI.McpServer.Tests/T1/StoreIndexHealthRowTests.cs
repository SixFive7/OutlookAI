// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What <c>outlook_health</c> says of how each store was tied to the index: <c>matchedBy</c>, <c>matchedInput</c>,
/// <c>indexStore</c> and <c>matchNote</c> of <c>index.perStore</c>, and <c>index.storesNotInProfile</c>. The real matcher runs
/// over one profile that holds every kind of store the rule tells apart.
/// </summary>
public sealed class StoreIndexHealthRowTests
{
    // One profile: a PST indexed under its own (different) name, a PST the index lacks, an
    // Exchange mailbox tied by its name and its signature's hash, one whose hash is not in the index, a
    // delegate - and, in the index, another profile's store of the missing PST's name.
    private static readonly StoreIndexIdentity IdentityPst = TestFolders.PstStore("identity@vm.invalid", @"C:\OutlookAI-Tier\identity.pst", "Outlook Data File");
    private static readonly StoreIndexIdentity MissingPst = TestFolders.PstStore("archive", @"C:\OutlookAI-Tier\archive.pst", "archive");
    private static readonly StoreIndexIdentity TiedExchange = new("alice@example.com", 0,
        StoreHash.Candidates("00112233", true, false, "0A0B0C0D", null, null), filePath: @"C:\Users\a\alice.ost");
    private static readonly StoreIndexIdentity UntiedExchange = new("bob@example.com", 4,
        StoreHash.Candidates("44556677", true, false, "0E0F1011", null, null), filePath: @"C:\Users\a\bob.ost");
    private static readonly StoreIndexIdentity Delegate = new("Ann", 1, Array.Empty<StoreHashCandidate>());

    private static readonly StoreScopeInfo IdentityRoot = TestFolders.IndexRoot("Outlook Data File", StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\OutlookAI-Tier\identity.pst")));
    private static readonly StoreScopeInfo AliceRoot = TestFolders.IndexRoot("alice@example.com", StoreHash.Compute(new byte[] { 0x0A, 0x0B, 0x0C, 0x0D }));
    private static readonly StoreScopeInfo BobRoot = TestFolders.IndexRoot("bob@example.com", 0x13579BDF);
    private static readonly StoreScopeInfo OtherProfiles = TestFolders.IndexRoot("archive", StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\Other\archive.pst")));

    private static StoreIndexMap Map() => StoreIndexMatcher.Match(
        new[] { IdentityPst, MissingPst, TiedExchange, UntiedExchange, Delegate },
        new[] { IdentityRoot, AliceRoot, BobRoot, OtherProfiles });

    [Fact]
    public void EachStoreSaysHowItWasTied()
    {
        StoreIndexMap map = Map();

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

        // An Exchange mailbox by the same rule. One whose hash the index does not hold is tied to nothing, also where a place has
        // its name.
        StoreStaleness alice = MailService.DescribeStoreMatch(map.Stores[2]);
        Assert.Equal(("nameAndHash", "mappingSignature", AliceRoot.StoreSegment), (alice.MatchedBy, alice.MatchedInput, alice.IndexStore));
        StoreStaleness bob = MailService.DescribeStoreMatch(map.Stores[3]);
        Assert.Equal(("none", (string?)null, (string?)null), (bob.MatchedBy, bob.MatchedInput, bob.IndexStore));
        Assert.Contains("The index store of its name (bob@example.com($13579bdf)) carries another hash", bob.MatchNote, StringComparison.Ordinal);

        StoreStaleness ann = MailService.DescribeStoreMatch(map.Stores[4]);
        Assert.Equal(("delegateFolder", (string?)null), (ann.MatchedBy, ann.IndexStore));
    }

    [Fact]
    public void TwoStoresTheIndexCannotTellApart_SayAmbiguous_AndNameEachOther()
    {
        // Two PSTs with the name and the hash of one index store: one entry ID for both stands in for two IDs that happen to have
        // one 32-bit hash.
        string path = @"C:\OutlookAI-Tier\shared.pst";
        StoreScopeInfo shared = TestFolders.IndexRoot("Archive", StoreHash.Compute(TestFolders.PstStoreEntryId(path)));
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { TestFolders.PstStore("Archive A", path, "Archive"), TestFolders.PstStore("Archive B", path, "Archive") }, new[] { shared });

        StoreStaleness a = MailService.DescribeStoreMatch(map.Stores[0]);
        Assert.Equal(("ambiguous", (string?)null, shared.StoreSegment), (a.MatchedBy, a.MatchedInput, a.IndexStore));
        Assert.Contains("'Archive B'", a.MatchNote, StringComparison.Ordinal);

        StoreStaleness b = MailService.DescribeStoreMatch(map.Stores[1]);
        Assert.Equal("ambiguous", b.MatchedBy);
        Assert.Contains("'Archive A'", b.MatchNote, StringComparison.Ordinal);

        // It belongs to one of this profile's two stores, so it is no place of another profile's.
        Assert.Empty(map.Unclaimed);

        // The problem outlook_health raises for them.
        string problem = MailService.DescribeUnmatchableStores(new[] { "Archive A", "Archive B" });
        Assert.Contains("Archive A, Archive B", problem, StringComparison.Ordinal);
        Assert.Contains("a search that covers one is refused while it holds mail", problem, StringComparison.Ordinal);
        Assert.Contains("Rename one store of each pair in Outlook", problem, StringComparison.Ordinal);
    }

    [Fact]
    public void ARenamesLeftoverRoot_IsNotTheStores_AndTheRowExplains()
    {
        // The store's hash under an old name does not tie it, and the note says what that place is.
        StoreScopeInfo leftover = TestFolders.IndexRoot("old name", StoreHash.Compute(TestFolders.PstStoreEntryId(@"C:\OutlookAI-Tier\identity.pst")));
        StoreIndexMatch match = Assert.Single(StoreIndexMatcher.Match(new[] { IdentityPst }, new[] { leftover }).Stores);

        StoreStaleness row = MailService.DescribeStoreMatch(match);

        Assert.Equal("none", row.MatchedBy);
        Assert.Contains("hash only under another name (old name($b25ac20a))", row.MatchNote, StringComparison.Ordinal);

        // Control: with the place of its present name there too, it is tied to that one and nothing is noted.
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
    [Trait("TimeZone", "Machine")]
    public void WithoutOutlook_EachStoreTheIndexHoldsSomethingOfHasARow_AlsoASmallOne()
    {
        SearchWorld world = SearchWorld.OneDataFile(out _, mails: 2100);
        world.PutIndexed(world.DataFile("small").Holding(world, "Inbox", 0), "The only mail", SearchWorld.Noon.AddYears(-1));
        world.DataFile("listed with nothing in it").Holding(world, "Inbox", 0);
        using MailService service = world.Service();
        var rows = new List<StoreStaleness>();

        Assert.True(service.AddPerStoreFromIndex(rows, System.Diagnostics.Stopwatch.StartNew(), new List<string>()));

        Assert.Equal(new[] { "alice@example.com", "small" }, rows.Select(r => r.Store));
        Assert.Equal(new DateTime?[] { SearchWorld.Noon.AddDays(-1), SearchWorld.Noon.AddYears(-1) }, rows.Select(r => r.NewestIndexedUtc));
        Assert.All(rows, r => Assert.True(r.InLocalIndex));
        Assert.All(rows, r => Assert.Null(r.MatchedBy));
    }

    /// <summary>outlook_health, over an Outlook that runs and answers.</summary>
    private static HealthOutcome HealthOf(MailService service)
    {
        service.OutlookRuns = () => true;
        service.LookAtOutlook = () => new OutlookStartObservation(
            DateTime.UtcNow, new OutlookLivenessSnapshot(OutlookLivenessState.Responsive, "what a test saw", null, null, IntPtr.Zero, true), null,
            AddInStartupStamp.Evaluate(null, null, null, null, null, null), connectLockHeldElsewhere: false, connectLockAbandoned: false, connect: null);
        return service.Health();
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AMailboxThatOpensAgain_HasItsPlaceInTheIndex_InTheFirstReportThatListsIt()
    {
        SearchWorld world = SearchWorld.OneDataFile(out _);
        world.PutIndexed(world.DataFile("archive").Holding(world, "Inbox", 2), "An old mail", SearchWorld.Noon.AddYears(-1));
        SearchWorld.Mailbox archive = world.Unopened(2, "COMException 0x8004011D");
        using MailService service = world.Service();

        // Every list with a mailbox that did not open is past its time at once.
        service.StoreListWithUnopenedKeptFor = TimeSpan.FromMilliseconds(-1);
        Assert.Single(HealthOf(service).Outlook.StoresNotOpened!);

        world.Close(archive);
        world.PutIndexed(world.DataFile("came back").Holding(world, "Inbox", 2), "Another old mail", SearchWorld.Noon.AddYears(-1));
        HealthOutcome health = HealthOf(service);

        Assert.Equal(new[] { "alice@example.com", "archive", "came back" }, health.Outlook.Stores);
        Assert.Equal(health.Outlook.Stores, health.Index.PerStore!.Select(r => r.Store));
        Assert.All(health.Index.PerStore!, r => Assert.Equal(("nameAndHash", (bool?)true), (r.MatchedBy, r.InLocalIndex)));
        Assert.Empty(health.Index.StoresNotInProfile!);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(true)]
    [InlineData(false)]
    public void ASecondView_IsAsMuchInTheIndex_AsItsOwnMailbox_AndNotAsAnotherOfThatName(bool mailboxIsIndexed)
    {
        // First a data file called Sales, then a mailbox of that name, and then that mailbox again as a shared one.
        SearchWorld world = new();
        SearchWorld.Mailbox file = world.DataFile("Sales");
        string top = TestFolders.RootEntryId("sales@example.com");
        SearchWorld.Mailbox own = world.Add(new SearchWorld.Mailbox(
            new ComStoreDetail("Sales", "AA80", 0, true, mappingSignatureHex: SearchWorld.SignatureOf("3c4d"), rootFolderEntryId: top),
            IndexSearchService.CurrentUserMapiRoot() + "Sales($3c4d)", "Sales", null, "sales@example.com"));
        world.Add(new SearchWorld.Mailbox(new ComStoreDetail("Team", "AA80", 1, false, rootFolderEntryId: top), null, "Sales", null));
        world.PutIndexed((mailboxIsIndexed ? own : file).Holding(world, "Inbox", 2), "A mail", SearchWorld.Noon.AddDays(-3));
        using MailService service = world.Service();

        List<StoreStaleness> rows = HealthOf(service).Index.PerStore!.ToList();

        Assert.Equal(new[] { "nameAndHash", "nameAndHash", "secondView" }, rows.Select(r => r.MatchedBy));
        Assert.Equal(new bool?[] { !mailboxIsIndexed, mailboxIsIndexed, mailboxIsIndexed }, rows.Select(r => r.InLocalIndex));
        Assert.Equal(rows[1].StoreId, rows[2].StoreId);
        Assert.DoesNotContain("index", rows[2].MatchNote, StringComparison.Ordinal);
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
