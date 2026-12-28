using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which place in the index a search takes for a mailbox (Q92/Q99), under the maintainer's Q113 (a) decision: matched by rule,
/// never by a guess.
/// <list type="bullet">
/// <item>A store Outlook reports as not Exchange - a data file, an IMAP or Outlook.com .ost - is at the index store carrying its
/// own NAME AND its HASH, whatever the profile calls it. One no index store carries both for is not in the index, whatever store
/// of its name, or of its hash under another name, the index holds; a search of it is refused.</item>
/// <item>Two stores the index cannot tell apart, sharing both name and hash, are refused as well.</item>
/// <item>THE ONE OPEN EXCEPTION: an Exchange store keeps the name rule (Q113 (b)), which every test here with an account rests on.</item>
/// <item>A hit comes back under the name Outlook gives its store.</item>
/// </list>
/// The scenes carry a DECOY: a place in the index whose name is the one the profile gives the mailbox, and whose hash is another
/// store's. The name rule chose the decoy every time.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class StoreIndexHashScopeTests
{
    private const string InProfile = "identity@vm.invalid", OwnName = "Outlook Data File";

    /// <summary>A data file the profile calls by another name than its own, which is the common case (measured 2026-10-03), and the decoy.</summary>
    private static SearchWorld WithADecoy(bool indexed, out Mailbox dataFile)
    {
        SearchWorld world = new();
        dataFile = world.DataFile(InProfile, indexed, ownName: OwnName);
        world.PutIndexed(dataFile.Holding(world, "Inbox", 3), "invoice of its own", Noon.AddDays(-2));
        world.PutIndexed(world.OldCopy(dataFile, "11111111", InProfile).Holding(world, "Inbox", 3), "invoice of another profile", Noon.AddDays(-2));
        return world;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ADataFile_IsSearchedWhereItsOwnNameAndHashAre_NotWhereItsNameInTheProfileIs(bool alone)
    {
        SearchWorld world = WithADecoy(true, out Mailbox dataFile);
        using MailService service = world.Service();

        SearchOutcome outcome = service.Search(Request(alone ? dataFile.Id : null));

        // Under Outlook's name for it, not the index's.
        HitSummary hit = Assert.Single(outcome.Hits);
        Assert.Equal(("invoice of its own", InProfile, "index"), (hit.Subject, hit.Store, hit.Source));
        Assert.True(!alone || world.Searched.All(sql => IndexRows.ScopeOf(sql)!.StartsWith(dataFile.IndexPrefix!, StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WithoutAPlaceOfItsOwn_ItIsRefused_AndTheDecoyIsNotSearched(bool alone)
    {
        // The name rule answered with the other store's mail.
        SearchWorld world = WithADecoy(false, out Mailbox dataFile);
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service, Request(alone ? dataFile.Id : null)).Refusal;

        Assert.Equal(("notInTheIndex", InProfile, dataFile.Id), (refusal.Reason, refusal.Store, refusal.StoreId));
        Assert.Empty(world.Searched);
    }

    [Fact]
    public void ItsHashUnderAnotherName_IsWhatARenameLeaves_AndIsNotItsPlaceEither()
    {
        SearchWorld world = new();
        Mailbox dataFile = world.DataFile(InProfile, indexed: false, ownName: OwnName);
        dataFile.Holding(world, "Inbox", 3);
        TakeIn(dataFile);
        string own = dataFile.IndexPrefix!;
        dataFile.IndexPrefix = null;
        string hash = own[(own.LastIndexOf('$') + 1)..^1];
        world.PutIndexed(world.OldCopy(dataFile, hash, "the name before").Holding(world, "Inbox", 3), "invoice as it was", Noon.AddDays(-2));
        using MailService service = world.Service();
        Assert.Equal("notInTheIndex", Refused(service, Request(dataFile.Id)).Refusal.Reason);
        Assert.Empty(world.Searched);

        // Windows Search files it under its new name, beside the leftover: searched there.
        TakeIn(dataFile);
        Assert.Empty(service.Search(Request(dataFile.Id)).Hits);
        Assert.All(world.Searched, sql => Assert.StartsWith(own, IndexRows.ScopeOf(sql), StringComparison.Ordinal));
    }

    [Fact]
    public void AStoreOfItsOwnNameWithAnotherHash_IsNotSearchedInItsPlace()
    {
        // As with an IMAP account's .ost, which is no Exchange store: D55 handed one to the name rule, Q113 (a) does not.
        SearchWorld world = new();
        Mailbox imap = world.DataFile("carol@example.com", indexed: false, file: @"C:\Data\carol@example.com.ost");
        imap.Holding(world, "Inbox", 3);
        world.PutIndexed(world.OldCopy(imap, "22222222").Holding(world, "Inbox", 3), "invoice of another store", Noon.AddDays(-2));
        using MailService service = world.Service();

        Assert.Equal(("indexedAtAnotherPlace", imap.Id), (Refused(service, Request(imap.Id)).Refusal.Reason, Refused(service, Request(imap.Id)).Refusal.StoreId));
        Assert.Empty(world.Searched);

        TakeIn(imap);
        Assert.Empty(service.Search(Request(imap.Id)).Hits);
        Assert.All(world.Searched, sql => Assert.StartsWith(imap.IndexPrefix!, IndexRows.ScopeOf(sql), StringComparison.Ordinal));
    }

    [Fact]
    public void TwoStoresTheIndexCannotTellApart_AreRefused_AndAThirdIsNot()
    {
        // Each hash step multiplies by 33, so one more in a pair of characters and 33 less in the next give one hash for two paths.
        const string pathA = @"C:\Data\A-z.pst", pathB = @"C:\Data\B-Y.pst";
        Assert.Equal(StoreHash.Compute(TestFolders.PstStoreEntryId(pathA)), StoreHash.Compute(TestFolders.PstStoreEntryId(pathB)));
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice of alice", Noon.AddDays(-2));
        Mailbox a = world.DataFile("Archive A", ownName: "Archive", file: pathA), b = world.DataFile("Archive B", ownName: "Archive", file: pathB);
        a.Holding(world, "Inbox", 3);
        b.Holding(world, "Inbox", 3);
        using MailService service = world.Service();

        SearchRefusal one = Refused(service, Request(b.Id)).Refusal;
        Assert.Equal(("sharesItsIndexStore", "Archive B", null), (one.Reason, one.Store, one.AlsoNotComplete));
        SearchRefusal all = Refused(service).Refusal;
        Assert.Equal(("sharesItsIndexStore", "Archive A"), (all.Reason, all.Store));
        Assert.Equal(new[] { "Archive B" }, all.AlsoNotComplete);
        Assert.Empty(world.Searched);

        Assert.Equal(new[] { "invoice of alice" }, Subjects(service.Search(Request(inbox.Mailbox.Id))));
    }

    [Fact]
    public void TwoStoresOfOneName_AreToldApartByTheirIds_AndEachIsSearchedAtItsOwnPlace()
    {
        SearchWorld world = new();
        Mailbox a = world.DataFile("Shared", file: @"C:\Data\shared-a.pst"), b = world.DataFile("Shared", file: @"C:\Data\shared-b.pst");
        world.PutIndexed(a.Holding(world, "Inbox", 3), "invoice in the first", Noon.AddDays(-2));
        world.PutIndexed(b.Holding(world, "Inbox", 3), "invoice in the second", Noon.AddDays(-3));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice in the second" }, Subjects(service.Search(Request(b.Id))));
        Assert.All(world.Searched, sql => Assert.StartsWith(b.IndexPrefix!, IndexRows.ScopeOf(sql), StringComparison.Ordinal));
        Assert.Equal(new[] { "invoice in the first", "invoice in the second" }, Subjects(service.Search(Request())));
    }

    [Fact]
    public void ARebuiltOstsOldCopy_IsLeftOut_AndNamed()
    {
        // Measured on the Exchange guest (2026-11-17): after an .ost is rebuilt, Windows Search keeps the old copy of the mailbox
        // as a second place of the same name and folder paths. The mailbox is tied to the live one by its hash, so the other is
        // the stale one (decided 2026-11-18). Where nothing ties it, it is refused: SearchAnswerOrRefusalTests has that case.
        const string signature = "0A0B0C0D";
        string hash = StoreHash.Compute(Convert.FromHexString(signature)).ToString("x", System.Globalization.CultureInfo.InvariantCulture);
        SearchWorld world = new();
        Mailbox alice = world.Account("alice@example.com", "AA10", hash, signature);
        world.PutIndexed(alice.Holding(world, "Inbox", 3), "invoice that is there", Noon.AddDays(-3));
        world.PutIndexed(world.OldCopy(alice, "9b7b502").Holding(world, "Inbox", 9), "invoice deleted since", Noon.AddDays(-2));
        using MailService service = world.Service();

        SearchOutcome everywhere = service.Search(Request());
        Assert.Equal(new[] { "invoice that is there" }, Subjects(everywhere));
        Assert.Equal(new[] { "alice@example.com($9b7b502)" }, everywhere.Index!.StoreCopiesLeftOut);

        // Of its own mailbox it is not worth a word.
        SearchOutcome alone = service.Search(Request(alice.Id));
        Assert.Equal(new[] { "invoice that is there" }, Subjects(alone));
        Assert.Null(alone.Index!.StoreCopiesLeftOut);
    }

    [Fact]
    public void WithoutTheIndexsListOfStores_NothingIsLookedUpByItsNameInstead()
    {
        SearchWorld world = WithADecoy(true, out Mailbox dataFile);
        Mailbox alice = world.Account("alice@example.com", "AA10", "2468ace0");
        alice.Holding(world, "Inbox", 3);
        world.Before = (step, _) =>
        {
            if (step == "places")
            {
                throw new InvalidOperationException("the list did not come");
            }
        };
        using MailService service = world.Service();

        foreach (string? storeId in new[] { null, dataFile.Id, alice.Id })
        {
            SearchRefusedException refused = Refused(service, Request(storeId));
            Assert.Equal("notChecked", refused.Refusal.Reason);
            Assert.Contains("the list did not come", refused.Message, StringComparison.Ordinal);
        }

        Assert.Empty(world.Searched);

        // It is asked for again at once: a list that failed a moment ago is no reason to refuse now.
        world.Before = null;
        Assert.Equal(new[] { "invoice of its own" }, Subjects(service.Search(Request())));
    }
}
