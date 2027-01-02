// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which entries of the index may be hits, and that a page asked for is filled past those that may not; and what is remembered
/// of entries whose mail is gone.
/// </summary>
public sealed class SearchedPlacesTests
{
    private const string Alice = "mapi16://{S-1-5-21-1-2-3-1001}/alice@example.com($1a2b)";
    private const string Archive = "mapi16://{S-1-5-21-1-2-3-1001}/Archive($3c4d)";
    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    /// <summary>One entry's row. Its number makes the address; an attachment stands below its mail's.</summary>
    private static Dictionary<string, object?> Row(string place, int number = 1, string? attachment = null, string? kind = "email", DateTime? receivedUtc = null)
    {
        byte[] id = new byte[24];
        BitConverter.GetBytes(number).CopyTo(id, 20);
        return new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = place + "/" + EntryIdCodec.EncodeBytes(id)
                + (attachment == null ? string.Empty : "/at=" + EntryIdCodec.EncodeBytes(new byte[] { 1 }) + ":" + attachment),
            ["System.Kind"] = kind == null ? null : new[] { kind },
            ["System.Message.DateReceived"] = receivedUtc ?? Noon,
        };
    }

    private static IndexHit Hit(string place, int number = 1, string? attachment = null, string? kind = "email") => IndexRowMapper.Map(Row(place, number, attachment, kind));

    private static MailboxStanding Standing(MailboxToJudge mailbox, IReadOnlyCollection<string>? leftovers = null) =>
        new(new MailboxVerdict(mailbox, SearchVerdict.Complete, Array.Empty<FolderVerdict>()), SearchVerdict.Complete, null, null, null)
        {
            LeftoverUrls = leftovers ?? Array.Empty<string>(),
        };

    private static SearchedPlaces Places(bool everywhere, IEnumerable<string> inTheIndex, params MailboxStanding[] mailboxes) =>
        Places(everywhere, inTheIndex, Array.Empty<string>(), mailboxes);

    private static SearchedPlaces Places(bool everywhere, IEnumerable<string> inTheIndex, ICollection<string> unchanged, params MailboxStanding[] mailboxes)
    {
        List<StoreScopeInfo> stores = mailboxes.Select(m => m.Compared.Mailbox.IndexStore!).DistinctBy(s => s.StorePrefix).ToList();
        IndexFolderCounts counts = IndexFolderCounts.Place(
            inTheIndex.Select(path => new IndexFolderCount(path, 1)).ToList(), stores, new Dictionary<string, IReadOnlyList<IndexFolderCount>>());
        return SearchedPlaces.Of(
            new SearchStanding(
                new SearchJudgement(
                    mailboxes.Select(m => m.Compared).ToList(), new WindowsSearchReading(), WindowsSearchCondition.Done, TimeSpan.Zero, 1, counts: counts), mailboxes),
            everywhere, unchanged);
    }

    private static MailboxToJudge Box(string prefix, params OutlookFolderCount[] folders) => new()
    {
        Name = "a mailbox", IndexStore = StoreScopeInfo.FromStorePrefix(prefix), Folders = folders,
    };

    private static OutlookFolderCount Folder(string path, long items = 1, bool forMail = true, bool readWhole = false) =>
        new(path, path.Split('/')[^1], "id of " + path, items, isMailFolder: forMail, readWhole: readWhole);

    [Fact]
    public void AHitComesFromAFolderThatWasCompared()
    {
        string[] inTheIndex =
        {
            "/alice@example.com/Inbox", "/alice@example.com/Empty in Outlook", "/alice@example.com/Gone from Outlook", "/alice@example.com/Not searchable",
            "/alice@example.com/Inbox/Not searchable",
        };
        MailboxToJudge box = Box(Alice, Folder("Inbox"), Folder("Empty in Outlook", 0), Folder("Not searchable"), Folder("Inbox/Not searchable"));
        SearchedPlaces places = Places(true, inTheIndex, Standing(box, leftovers: new[] { Hit(Alice + "/0/Inbox", 7).ItemUrl }));

        Assert.True(places.Admits(Hit(Alice + "/0/Inbox")));
        Assert.True(places.Admits(Hit(Alice + "/0/Inbox", 1, "offer.pdf", "document")));
        Assert.True(places.Admits(Hit(Alice + "/0/Inbox/Not searchable")));

        // What Windows Search could read after a mail was moved there.
        Assert.True(places.Admits(Hit(Alice + "/0/Not searchable")));

        // The entries of mail that is gone, with their attachments; of a folder that is empty, or gone.
        Assert.False(places.Admits(Hit(Alice + "/0/Inbox", 7)));
        Assert.False(places.Admits(Hit(Alice + "/0/Inbox", 7, "offer.pdf", "document")));
        Assert.False(places.Admits(Hit(Alice + "/0/Empty in Outlook")));
        Assert.False(places.Admits(Hit(Alice + "/0/Gone from Outlook")));

        // Another index store: of no open mailbox, or of one that is left out.
        Assert.False(places.Admits(Hit(Archive + "/0/Inbox")));

        // The index can write a folder's name in its address in a way the count does not know. A mail is not dropped over that.
        Assert.True(places.Admits(Hit(Alice + "/0/A name the count does not have")));
    }

    [Fact]
    public void ASharedMailboxsMail_IsNotTheAccountsItIsFiledUnder()
    {
        string[] inTheIndex = { "/alice@example.com/Inbox", "/alice@example.com/Sales/Inbox" };
        MailboxToJudge account = Box(Alice, Folder("Inbox"));
        account.SharedMailboxes = new[] { "Sales" };
        MailboxToJudge sales = Box(Alice, Folder("Inbox"));
        sales.FiledAs = "Sales";
        IndexHit hit = Hit(Alice + "/1/Sales/Inbox");

        Assert.True(Places(true, inTheIndex, Standing(account), Standing(sales)).Admits(hit));

        // Left out, or not asked for: the account alone does not answer for it, nor it for the account.
        Assert.False(Places(true, inTheIndex, Standing(account)).Admits(hit));
        Assert.False(Places(true, inTheIndex, Standing(sales)).Admits(Hit(Alice + "/0/Inbox")));
    }

    /// <summary>
    /// Windows Search keeps some 60 entries of kind mail at the very top of a shared mailbox that have no subject, no sender and no date. A
    /// search without words would end with that many hits nobody can open.
    /// </summary>
    [Theory]
    [InlineData("Sales", "/1/Sales")]
    [InlineData(null, "/0")]
    public void AtTheVeryTopOfAMailbox_AMailIsAHit_AndABlankEntryIsNot(string? filedAs, string top)
    {
        MailboxToJudge box = Box(Alice, Folder("Inbox"));
        box.FiledAs = filedAs;
        SearchedPlaces places = Places(true, new[] { "/alice@example.com/" + (filedAs == null ? string.Empty : filedAs + "/") + "Inbox" }, Standing(box));

        Dictionary<string, object?> blank = Row(Alice + top);
        blank.Remove("System.Message.DateReceived");
        Assert.False(places.Admits(IndexRowMapper.Map(blank)));

        Assert.True(places.Admits(Hit(Alice + top)));
        foreach (string property in new[] { "System.Subject", "System.Message.FromName", "System.Message.FromAddress" })
        {
            Dictionary<string, object?> mail = new(blank, StringComparer.OrdinalIgnoreCase) { [property] = "something" };
            Assert.True(places.Admits(IndexRowMapper.Map(mail)), property);
        }
    }

    [Fact]
    public void ASearchOverEverything_IsAboutMail_AndTakesEveryKindOfAttachmentInAMailFolder()
    {
        string[] inTheIndex = { "/alice@example.com/Inbox", "/alice@example.com/Contacts", "/alice@example.com/Calendar" };
        MailboxToJudge box = Box(Alice, Folder("Inbox"), Folder("Contacts", forMail: false), Folder("Calendar", forMail: false));
        SearchedPlaces everything = Places(true, inTheIndex, Standing(box));
        Assert.True(everything.Admits(Hit(Alice + "/0/Inbox", 1, "numbers.json", null)));
        Assert.True(everything.Admits(Hit(Alice + "/0/Calendar", 1, null, "calendar")));
        Assert.False(everything.Admits(Hit(Alice + "/0/Contacts", 1, null, "contact")));

        // Asked for by its folder, a contact is a hit.
        Assert.True(Places(false, inTheIndex, Standing(box)).Admits(Hit(Alice + "/0/Contacts", 1, null, "contact")));
    }

    [Fact]
    public void AFolderReadWholeFromOutlook_GivesNoHitsOfTheIndex_ButTheMailsItHoldsAsTheyAre()
    {
        string[] inTheIndex = { "/alice@example.com/Drafts" };
        MailboxToJudge box = Box(Alice, Folder("Drafts", items: 2, readWhole: true));
        IndexHit held = Hit(Alice + "/0/Drafts", 1);

        Assert.False(Places(true, inTheIndex, Standing(box)).Admits(held));
        SearchedPlaces one = Places(true, inTheIndex, new[] { held.ItemUrl }, Standing(box));
        Assert.True(one.Admits(held));
        Assert.True(one.Admits(Hit(Alice + "/0/Drafts", 1, "offer.pdf", null)));
        Assert.False(one.Admits(Hit(Alice + "/0/Drafts", 2)));
    }

    [Fact]
    public void NothingTheIndexHoldsOfTheOutbox_IsAHit_AlsoWhereItWasNotRead()
    {
        MailboxToJudge box = Box(Alice, Folder("Inbox"), new OutlookFolderCount("To send", "To send", "an id", 2, isOutbox: true));
        SearchedPlaces places = Places(true, new[] { "/alice@example.com/Inbox", "/alice@example.com/To send" }, Standing(box));
        Assert.True(places.Admits(Hit(Alice + "/0/Inbox")));
        Assert.False(places.Admits(Hit(Alice + "/0/To send")));
        Assert.False(places.Admits(Hit(Alice + "/0/To send", 1, "offer.pdf", null)));
    }

    // ------------------------------------------------------------------ a page is filled past what is no hit

    /// <summary>An index of so many rows, newest first, that notes how many each statement asked for.</summary>
    private sealed class Rows : IIndexClient
    {
        private readonly int _rows;

        internal Rows(int rows) => _rows = rows;

        internal List<int> Asked { get; } = new();

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Asked.Add(maxRows);
            return Enumerable.Range(1, Math.Min(_rows, maxRows)).Select(i => Row(Alice + "/0/Inbox", i, receivedUtc: Noon.AddMinutes(-i))).ToList();
        }
    }

    private static IndexSearchResult Search(Rows index, int top, Func<IndexHit, bool>? admits) => new IndexSearchService(index).Search(new IndexQuery
    {
        Scope = Alice, Words = SearchWords.Parse("invoice", "query"), Top = top, Admits = admits,
    });

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AStatementCutOffWithTooFewHits_IsAskedForMore_UntilThePageIsFullOrTheRowsEnd()
    {
        Rows index = new(3000);
        IndexSearchResult found = Search(index, 5, hit => hit.DateReceivedUtc <= Noon.AddMinutes(-1000));
        Assert.Equal(5, found.Hits.Count);
        Assert.False(found.CandidatesExhausted);
        Assert.True(index.Asked.Count > 1, string.Join(", ", index.Asked));
        Assert.Equal(index.Asked.OrderBy(n => n), index.Asked);

        // Nothing but entries that are no hits, and all of them seen: that is no match, and nothing is hidden.
        IndexSearchResult none = Search(new Rows(3000), 5, _ => false);
        Assert.Equal((0, false), (none.Hits.Count, none.CandidatesExhausted));

        // More of them than one search goes through: what stands behind them is not known, and that is said.
        Rows many = new(WsSqlBuilder.MaxTop + 1);
        IndexSearchResult unknown = Search(many, 5, _ => false);
        Assert.Equal((0, true, WsSqlBuilder.MaxTop), (unknown.Hits.Count, unknown.CandidatesExhausted, many.Asked[^1]));

        // A page that is full at once costs one statement.
        Rows full = new(3000);
        Search(full, 5, null);
        Assert.Single(full.Asked);
    }

    // ------------------------------------------------------------------ what is remembered of entries whose mail is gone

    private static FolderLook Look(int leftovers, int missing = 0) => new(
        new MissingMailsView
        {
            Missing = Enumerable.Range(0, missing).Select(i => new MissingMailView { EntryId = "m" + i }).ToList(),
            LeftoverEntries = Enumerable.Range(0, leftovers).Select(i => new IndexFolderRow("gone", 1, Noon.AddDays(-i), null, "url" + i)).ToList(),
            InOutlook = 10,
            InIndex = 10 + leftovers,
        },
        Noon, 42, null, TimeSpan.FromSeconds(40));

    [Fact]
    public void WhatIsRemembered_IsBounded_AndTheFolderNotAskedForLongestMakesRoom()
    {
        FolderLooks looks = new(mostEntries: 20);
        looks.Remember("a", Look(6), Noon);
        looks.Remember("b", Look(2, missing: 4), Noon.AddSeconds(1));
        Assert.NotNull(looks.Find("A", Noon.AddSeconds(2)));

        // 7 and 7 are held, and 7 more do not fit: b was asked for longest ago.
        looks.Remember("c", Look(6), Noon.AddSeconds(3));
        Assert.Equal((true, false, true), (looks.Find("a", Noon) != null, looks.Find("b", Noon) != null, looks.Find("c", Noon) != null));

        // One folder larger than all the room is kept all the same: without it every search would read the folder again.
        looks.Remember("d", Look(100), Noon.AddSeconds(4));
        Assert.Equal((false, false, true), (looks.Find("a", Noon) != null, looks.Find("c", Noon) != null, looks.Find("d", Noon) != null));
    }

    /// <summary>What a look remembers is what is counted: none of the other lists of its report, and no leftover that the index has dropped.</summary>
    [Fact]
    public void OfALook_NothingIsRememberedThatIsNotCounted_AndItsOwnReportStaysWhole()
    {
        MissingMailsView report = new()
        {
            Missing = new[] { new MissingMailView { EntryId = "m0" } },
            IndexedAsTheyWere = Enumerable.Range(0, 5).Select(i => new MissingMailView { EntryId = "changed" + i }).ToList(),
            LeftoverEntries = Enumerable.Range(0, 4).Select(i => new IndexFolderRow("gone", 1, Noon, null, "url" + i)).ToList(),
            InOutlook = 10,
            InIndex = 13,
        };

        FolderLook kept = new FolderLook(report, Noon, 42, null, TimeSpan.FromSeconds(40)).KeepOnly(new[] { "url1" });

        Assert.Equal(("m0", "url1"), (Assert.Single(kept.Found.Missing).EntryId, Assert.Single(kept.Leftovers).ItemUrl));
        Assert.Empty(kept.Found.IndexedAsTheyWere);
        Assert.Empty(kept.Found.LeftoverEntries);
        Assert.Equal((5, 4), (report.IndexedAsTheyWere.Count, report.LeftoverEntries.Count));
    }

    [Fact]
    public void KnownLeftovers_AreCountedByTheirAge_AndForgottenWhenTheIndexDropsThem()
    {
        FolderLook look = Look(4, missing: 1);
        Assert.Equal((4, 2), (look.LeftoversBefore(null), look.LeftoversBefore(Noon.AddDays(-1))));

        FolderLook kept = look.KeepOnly(new[] { "url1", "url3", "an entry of a mail that is there" });
        Assert.Equal(new[] { "url1", "url3" }, kept.Leftovers.Select(l => l.ItemUrl));
        Assert.True(kept.IsOf(10, 14));
        Assert.Equal((look.TakenUtc, look.Indexer, look.MissingSince), (kept.TakenUtc, kept.Indexer, kept.MissingSince));
    }

    /// <summary>Two numbers are no mail: how long one has been missing goes by the looks that did not find it.</summary>
    [Fact]
    public void AMailIsMissingSinceTheFirstLookThatDidNotFindIt()
    {
        static MissingMailsView Missing(int inOutlook, params string[] mails) => new()
        {
            InOutlook = inOutlook, InIndex = inOutlook - mails.Length, Missing = mails.Select(m => new MissingMailView { EntryId = m }).ToList(),
        };
        TimeSpan For(FolderLook look, int second, int? indexer = 42) => look.MissingFor(look.Found.Missing, indexer, Noon.AddSeconds(second));

        // Without a look before it there is only the time the numbers have stood.
        FolderLook first = new(Missing(10, "a"), Noon.AddSeconds(100), 42, null, TimeSpan.FromSeconds(40));
        Assert.Equal(TimeSpan.FromSeconds(50), For(first, 110));
        Assert.Equal(TimeSpan.Zero, For(first, 110, indexer: 43));

        // The numbers are the same and the mail is another: the look before would have found it.
        FolderLook another = new(Missing(10, "b"), Noon.AddSeconds(200), 42, first, TimeSpan.FromSeconds(140));
        Assert.Equal(TimeSpan.FromSeconds(10), For(another, 210));

        // Of two the younger counts, by the time of the numbers, which are new, and never from before the look that did not find it.
        FolderLook both = new(Missing(12, "B", "c"), Noon.AddSeconds(300), 42, another, TimeSpan.FromSeconds(5));
        Assert.Equal(TimeSpan.FromSeconds(15), For(both, 310));
        Assert.Equal(TimeSpan.FromSeconds(110), both.MissingFor(both.Found.Missing.Take(1), 42, Noon.AddSeconds(310)));
        FolderLook back = new(Missing(12, "c"), Noon.AddSeconds(300), 42, another, TimeSpan.FromSeconds(240));
        Assert.Equal(TimeSpan.FromSeconds(110), For(back, 310));

        // Once the folder was whole, the time starts with the numbers again, also for a mail that was missing before.
        FolderLook whole = both.NothingMissingAnyMore();
        Assert.Equal((false, 0, TimeSpan.Zero), (whole.IsOf(12, 10), whole.Found.Missing.Count, whole.MissingFor(both.Found.Missing, 42, Noon.AddSeconds(310))));
        FolderLook afterIt = new(Missing(12, "b", "c"), Noon.AddSeconds(400), 42, whole.KeepOnly(Array.Empty<string>()), TimeSpan.FromSeconds(20));
        Assert.Equal(TimeSpan.FromSeconds(30), For(afterIt, 410));

        // An indexer that was started anew is told again what the one before had been told.
        FolderLook anew = new(Missing(12, "b", "c"), Noon.AddSeconds(400), 43, both, TimeSpan.Zero);
        Assert.Equal(TimeSpan.FromSeconds(10), For(anew, 410, indexer: 43));
    }
}
