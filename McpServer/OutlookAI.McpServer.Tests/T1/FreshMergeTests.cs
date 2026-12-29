using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// T1: fresh-mode merge logic (v3.MD D19) - the words of a search over gap-swept items
/// and boundary de-duplication against index hits. Index hits are fabricated through
/// the public IndexRowMapper (synthetic URLs, S6-safe).
/// </summary>
public sealed class FreshMergeTests
{
    private static readonly DateTime BaseUtc = new(2026, 07, 23, 10, 00, 00, DateTimeKind.Utc);

    private static ComMailBrief Brief(
        string subject = "Quarterly invoice",
        string store = "alice@example.com",
        string folder = "Inbox",
        DateTime? received = null,
        string? body = null,
        string? senderName = null,
        string? senderAddress = null,
        ComSearchFields? searchFields = null,
        long sizeBytes = 1000)
    {
        return new ComMailBrief(
            entryId: "AA" + Guid.NewGuid().ToString("N"),
            storeDisplayName: store,
            storeId: null,
            folderName: folder,
            folderKind: "inbox",
            subject: subject,
            senderName: senderName,
            senderAddress: senderAddress,
            receivedTime: received ?? BaseUtc,
            isRead: false,
            hasAttachments: false,
            sizeBytes: sizeBytes,
            body: body,
            searchFields: searchFields);
    }

    private static IndexHit Hit(string subject = "Quarterly invoice", string store = "alice@example.com", string folder = "Inbox", DateTime? receivedUtc = null, long? sizeBytes = null)
    {
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] =
                $"mapi16://{{S-1-5-21-1-2-3-1001}}/{store}($abcd1234)/0/{folder}/{EntryIdCodecTests.SyntheticEncodedTail()}",
            ["System.Subject"] = subject,
            ["System.Message.DateReceived"] = (receivedUtc ?? BaseUtc).ToUniversalTime(),
            ["System.Size"] = sizeBytes,
        };
        return IndexRowMapper.Map(row);
    }

    // ---------------------------------------------------------------- MatchesWords
    //
    // What a word asks for is SearchWords', and T1/SearchWordsTests holds it against the lists of Outlook's own
    // search box. Here: which fields of a mail each search_in, from and to look in.

    private static bool? Holds(ComMailBrief item, string? query, SearchIn searchIn = SearchInValues.Default)
    {
        return FreshMerge.MatchesWords(item, SearchWords.Parse(query, "query"), searchIn);
    }

    [Fact]
    public void NoWords_MatchEveryMail()
    {
        Assert.True(Holds(Brief(), null));
        Assert.True(Holds(Brief(), "  "));
    }

    [Fact]
    public void EveryWordHasToBeThere_ButNotInTheSameField()
    {
        ComMailBrief item = Brief(subject: "Invoice for April", body: "total 100 EURO", senderName: "Carol Baker", senderAddress: "carol@example.com");

        Assert.True(Holds(item, "invoice euro"));
        Assert.True(Holds(item, "invoice euro baker"));
        Assert.False(Holds(item, "invoice missing"));
    }

    [Fact]
    public void AWordMayStandInAnyFieldOfTheMail()
    {
        ComMailBrief item = Brief(
            subject: "Hello", body: "world", senderName: "Carol Baker", senderAddress: "carol@example.com",
            searchFields: new ComSearchFields(
                new[] { "Office Desk" },
                new[] { "desk@example.com" },
                new[] { "Dave Smith" },
                new[] { "dave@example.com" },
                new[] { "report.pdf", "Travel" },
                senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true, othersComplete: true));

        foreach (string query in new[] { "hello", "world", "baker", "carol@example.com", "office", "desk@example.com", "smith", "dave@example.com", "report.pdf", "travel" })
        {
            Assert.True(Holds(item, query), query);
        }

        // Only everywhere looks there: subject and body keep to the field they name.
        foreach (string query in new[] { "baker", "office", "smith", "report.pdf", "travel" })
        {
            Assert.False(Holds(item, query, SearchIn.SubjectOnly), query);
            Assert.False(Holds(item, query, SearchIn.BodyOnly), query);
        }
    }

    [Fact]
    public void SubjectAndBodyScopes_LookInThatFieldAlone()
    {
        // The live example behind this: "alert" lives in the subject, "requeued" only in the body.
        ComMailBrief item = Brief(subject: "alert prefix", body: "requeued backend");

        Assert.True(Holds(item, "alert", SearchIn.SubjectOnly));
        Assert.False(Holds(item, "requeued", SearchIn.SubjectOnly));
        Assert.True(Holds(item, "requeued", SearchIn.BodyOnly));
        Assert.False(Holds(item, "alert", SearchIn.BodyOnly));
        Assert.True(Holds(item, "alert requeued"));
        Assert.False(Holds(item, "alert requeued", SearchIn.SubjectOnly));
        Assert.False(Holds(item, "alert requeued", SearchIn.BodyOnly));
    }

    [Fact]
    public void AMailWithoutABody_StillMatchesOnItsSubject()
    {
        ComMailBrief item = Brief(subject: "Order confirmation", body: null);

        Assert.True(Holds(item, "order"));
        Assert.False(Holds(item, "invoice"));
    }

    [Theory]
    [InlineData("baker", true)]
    [InlineData("bak", true)]
    [InlineData("carol@example.com", true)]
    [InlineData("office desk", true)] // Who sent it, on Carol's behalf.
    [InlineData("desk@example.com", true)]
    [InlineData("desk@exam", true)]
    [InlineData("example.com", true)]
    [InlineData("baker.carol", true)] // The pieces of a word that marks cut may stand anywhere in the names.
    [InlineData("baker@example.com", false)] // But not half in a name and half in an address: that is somebody else's.
    [InlineData("\"carol@example.com\"", true)]
    [InlineData("\"carol@exam\"", false)]
    [InlineData("aker", false)]
    [InlineData("smith", false)]
    [InlineData("hello", false)]
    public void TheSenderFilter_LooksInTheSendersNamesAndAddressesOnly(string from, bool expected)
    {
        ComMailBrief item = Brief(
            subject: "Hello", senderName: "Carol Baker", senderAddress: "carol@example.com",
            searchFields: new ComSearchFields(
                new[] { "Office Desk" }, new[] { "desk@example.com" }, new[] { "Dave Smith" }, null, null,
                senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true, othersComplete: true));

        Assert.Equal(expected, FreshMerge.MatchesSender(item, SearchWords.Parse(from, "from")));
    }

    [Theory]
    [InlineData("smith", true)]
    [InlineData("dave@example.com", true)]
    [InlineData("smith@example.com", false)]
    [InlineData("carol", false)]
    [InlineData("hello", false)]
    public void TheRecipientFilter_LooksInTheRecipientsOnly(string to, bool expected)
    {
        ComMailBrief item = Brief(
            subject: "Hello", senderName: "Carol Baker", senderAddress: "carol@example.com",
            searchFields: new ComSearchFields(
                null, null, new[] { "Dave Smith" }, new[] { "dave@example.com" }, null,
                senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true, othersComplete: true));

        Assert.Equal(expected, FreshMerge.MatchesRecipient(item, SearchWords.Parse(to, "to")));
    }

    /// <summary>One filter that only the index can judge leaves the mail in doubt, and one that rules it out rules it out all the same.</summary>
    [Theory]
    [InlineData("\u00E9cole", null, null, true)]
    [InlineData("l'\u00E9cole", null, null, true)]
    [InlineData("\u00E9cole missing", null, null, false)]
    [InlineData(null, "brien", null, true)]
    [InlineData(null, null, "connor", true)]
    [InlineData("\u00E9cole", "brien", "connor", true)]
    [InlineData("\u00E9cole", "brien", "smith", false)]
    [InlineData("missing", "brien", "connor", false)]
    public void AMailOnlyTheIndexCanJudge_MayMatch(string? query, string? from, string? to, bool expected)
    {
        ComMailBrief item = Brief(
            subject: "Devant l'\u00E9cole", senderName: "Pat O'Brien", senderAddress: "pat@example.com",
            searchFields: new ComSearchFields(
                null, null, new[] { "Chris O\u2019Connor" }, new[] { "chris@example.com" }, null,
                senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true, othersComplete: true));

        Assert.Equal(expected, FreshMerge.MayMatch(
            item, SearchWords.Parse(query, "query"), SearchIn.Everywhere, SearchWords.Parse(from, "from"), SearchWords.Parse(to, "to")));
    }

    [Fact]
    public void NoFilter_MatchesEverySenderAndRecipient_AndAMailReadWithoutItsRecipientsMatchesNone()
    {
        Assert.True(FreshMerge.MatchesSender(Brief(), null));
        Assert.True(FreshMerge.MatchesRecipient(Brief(), null));
        Assert.False(FreshMerge.MatchesRecipient(Brief(), SearchWords.Parse("dave", "to")));
    }

    [Fact]
    public void ExchangesOwnFormOfAnAddress_IsNotSearched()
    {
        ComMailBrief item = Brief(senderName: "Carol Baker", senderAddress: "/o=Example/ou=Group/cn=Recipients/cn=carolb");

        Assert.False(FreshMerge.MatchesSender(item, SearchWords.Parse("recipients", "from")));
        Assert.True(FreshMerge.MatchesSender(item, SearchWords.Parse("carol", "from")));
    }

    // ---------------------------------------------------------------- IsDuplicate

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void IsDuplicate_SameStoreFolderSubjectAndTime_IsTrue()
    {
        Assert.True(FreshMerge.IsDuplicate(Brief(), Hit()));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void IsDuplicate_DifferentFolder_SentVsInboxCopy_IsFalse()
    {
        // A self-send: identical subject + near-identical time, but Sent Items vs Inbox
        // must remain two distinct hits.
        ComMailBrief sentCopy = Brief(folder: "Sent Items");
        Assert.False(FreshMerge.IsDuplicate(sentCopy, Hit(folder: "Inbox")));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void IsDuplicate_DifferentStore_IsFalse()
    {
        Assert.False(FreshMerge.IsDuplicate(Brief(store: "bob@example.com"), Hit(store: "alice@example.com")));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void IsDuplicate_DifferentSubject_IsFalse()
    {
        Assert.False(FreshMerge.IsDuplicate(Brief(subject: "Other"), Hit(subject: "Quarterly invoice")));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void IsDuplicate_AnotherTime_IsFalse()
    {
        // An hourly report: the index has one, and those of the hours around it are other mails. Until 2026-12-29 a time was also read as
        // the clock on the wall, and as many hours apart as the PC's zone is from UTC, two counted as one and the new one was left out.
        foreach (double hours in new[] { -5, -4, -1, 1, 2, 1.0 / 60, 1.0 / 3600 })
        {
            Assert.False(FreshMerge.IsDuplicate(Brief(received: BaseUtc.AddHours(hours)), Hit(receivedUtc: BaseUtc)), hours.ToString(CultureInfo.InvariantCulture));
        }

        Assert.True(FreshMerge.IsDuplicate(Brief(received: BaseUtc.AddMilliseconds(-900)), Hit(receivedUtc: BaseUtc)));
    }

    // ---------------------------------------------------------------- SelectFreshOnly

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void SelectFreshOnly_DropsIndexDuplicates_KeepsNewItems()
    {
        var swept = new List<ComMailBrief>
        {
            Brief(subject: "Quarterly invoice"),               // duplicate of the index hit
            Brief(subject: "Brand new mail", folder: "Inbox"), // genuinely fresh
        };
        var hits = new List<IndexHit> { Hit(subject: "Quarterly invoice") };

        IReadOnlyList<ComMailBrief> fresh = FreshMerge.SelectFreshOnly(swept, hits, out int duplicates);

        Assert.Single(fresh);
        Assert.Equal("Brand new mail", fresh[0].Subject);
        Assert.Equal(1, duplicates);
    }

    [Fact]
    public void SelectFreshOnly_DropsRepeatedEntryIds()
    {
        ComMailBrief item = Brief(subject: "Once");
        var swept = new List<ComMailBrief> { item, item };

        IReadOnlyList<ComMailBrief> fresh = FreshMerge.SelectFreshOnly(swept, Array.Empty<IndexHit>(), out int duplicates);

        Assert.Single(fresh);
        Assert.Equal(1, duplicates);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(true)]
    [InlineData(false)]
    public void SelectFreshOnly_OfTwoMailsAlike_KeepsTheOneTheIndexLacks(bool newestFirst)
    {
        // The same mail sent twice within seconds, as programs do: the index has the first one, found by its own words and
        // by those of its attachment. The second used to be taken for it as well, and nothing said that it was there.
        ComMailBrief first = Brief();
        ComMailBrief second = Brief(received: BaseUtc.AddSeconds(5));
        IndexHit mail = Hit();
        IndexHit attachment = Hit();
        attachment.ParentItemUrl = mail.ItemUrl;
        attachment.ItemUrl = mail.ItemUrl + "/at=1";

        IReadOnlyList<ComMailBrief> fresh = FreshMerge.SelectFreshOnly(
            newestFirst ? new[] { second, first } : new[] { first, second }, new[] { attachment, mail }, out int duplicates);

        Assert.Same(second, Assert.Single(fresh));
        Assert.Equal(1, duplicates);

        // And with both in the index neither is new.
        IndexHit other = Hit(receivedUtc: BaseUtc.AddSeconds(5));
        other.ItemUrl = mail.ItemUrl + "-second";
        Assert.Empty(FreshMerge.SelectFreshOnly(new[] { second, first }, new[] { mail, other }, out _));
    }

    /// <summary>A hit of a mail that was read and is not known to match stands for that one, and for the other only when it is nearer to it.</summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(0, false)]
    [InlineData(500, true)]
    [InlineData(900, true)]
    public void SelectFreshOnly_AMailThatWasReadBesideThem_TakesTheHitThatIsItsOwn(int hitAfterMilliseconds, bool isOfTheOther)
    {
        ComMailBrief notKnownToMatch = Brief();
        ComMailBrief matches = Brief(received: BaseUtc.AddMilliseconds(900));
        IndexHit hit = Hit(receivedUtc: BaseUtc.AddMilliseconds(hitAfterMilliseconds));

        IReadOnlyList<ComMailBrief> fresh = FreshMerge.SelectFreshOnly(new[] { matches }, new[] { hit }, out _, new[] { notKnownToMatch, matches });

        Assert.Equal(isOfTheOther ? Array.Empty<ComMailBrief>() : new[] { matches }, fresh);
        Assert.Empty(FreshMerge.SelectFreshOnly(new[] { matches }, new[] { hit }, out _));
    }

    /// <summary>
    /// Of two mails with one title in one second the index has the one of its size, also when the other is nearer to a time that was cut off at its
    /// second, as on Exchange.
    /// </summary>
    [Fact]
    public void SelectFreshOnly_OfTwoInOneSecond_TheIndexHasTheOneOfItsSize()
    {
        ComMailBrief isNew = Brief(received: BaseUtc.AddMilliseconds(100), sizeBytes: 1001);
        ComMailBrief isIndexed = Brief(received: BaseUtc.AddMilliseconds(800));

        Assert.Same(isNew, Assert.Single(FreshMerge.SelectFreshOnly(new[] { isNew, isIndexed }, new[] { Hit(sizeBytes: 1000) }, out _)));
    }

    /// <summary>Of two that nothing tells apart one is shown twice at most, because the other way round it would not be shown at all.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void SelectFreshOnly_WhereNothingTellsTheTwoApart_TheMailIsShown()
    {
        ComMailBrief matches = Brief();
        Assert.Same(matches, Assert.Single(FreshMerge.SelectFreshOnly(new[] { matches }, new[] { Hit() }, out int duplicates, new[] { matches, Brief() })));
        Assert.Equal(0, duplicates);
    }

    // ---------------------------------------------------------------- ResolveHitStore

    [Fact]
    public void ResolveHitStore_DelegateSubtree_UsesFirstFolderSegment()
    {
        var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = "mapi16://{S-1-5-21-1-2-3-1001}/owner@example.com($abcd1234)/1/Delegate Name/Postvak IN/"
                + EntryIdCodecTests.SyntheticEncodedTail(),
            ["System.Subject"] = "x",
        };
        IndexHit hit = IndexRowMapper.Map(row);
        Assert.Equal(1, hit.StoreType);
        Assert.Equal("Delegate Name", FreshMerge.ResolveHitStore(hit));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ResolveHitStore_PrimaryStore_UsesStoreDisplayName()
    {
        Assert.Equal("alice@example.com", FreshMerge.ResolveHitStore(Hit()));
    }

    // ============================================== D47: what the sweep cannot answer

    [Fact]
    public void Sweep_IsRefused_ForAnAttachmentOnlySearch_BecauseItNeverOpensAnAttachment()
    {
        // THE DEFECT THIS PINS: the sweep reads the mail itself through COM, so every row it
        // can produce is a MESSAGE row. Merging those under an attachment-ONLY filter
        // returned precisely the rows the filter excludes.
        Assert.Equal(
            FreshMerge.AttachmentContentNotSweepable,
            FreshMerge.SweepRefusalReason(attachmentHitsOnly: true));
    }

    [Fact]
    public void Sweep_Runs_WhenAttachmentHitsAreMerelyExcluded_TheMirrorImageCase()
    {
        // The mirror image is NOT symmetric, and deliberately so: excluding attachment
        // hits asks for message rows, which is all the sweep produces. It must still run,
        // or freshness coverage would be lost for no reason.
        Assert.Null(FreshMerge.SweepRefusalReason(attachmentHitsOnly: false));
    }
}
