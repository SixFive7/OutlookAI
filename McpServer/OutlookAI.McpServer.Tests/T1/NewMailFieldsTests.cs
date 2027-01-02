// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a search knows of a mail that has just come in and that the index does not hold yet: who it is from and to, its
/// categories, the names of its attachments, and which of them Outlook did not give. A mail that was not read whole is
/// never "no match".
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class NewMailFieldsTests
{
    private const string From = "0x0042001F", FromAddress = "0x0065001F", FromSmtp = "0x5D02001F", Sender = "0x0C1A001F", SenderSmtp = "0x5D01001F",
        To = "0x0E04001F", Cc = "0x0E03001F", Bcc = "0x0E02001F", Categories = "#Keywords", Place = "8208001F", ToDo = "85A4001F", Delivered = "0x0E060040", Attachments = "0x0E1B000B";

    /// <summary>MAPI_E_NOT_ENOUGH_MEMORY: how Outlook refuses a text that is too long to be asked for this way.</summary>
    private const int TooLong = unchecked((int)0x8007000E);

    private static FakePropertyAccessor Having(params (string Property, object? Value)[] values) =>
        new() { Values = values.ToDictionary(v => v.Property, v => v.Value) };

    private static ComSearchFields Read(object item, bool textsRead = true) =>
        OutlookComSession.ReadSearchFields(item, textsRead, Array.Empty<ComAttachmentInfo>(), true, out _, out _);

    private static (bool Recipients, bool Attachments, bool Others) Whole(ComSearchFields fields) =>
        (fields.RecipientsComplete, fields.AttachmentsComplete, fields.OthersComplete);

    private static ComMailBrief Mail(
        ComSearchFields? fields, string? subject = "Offer", string? body = "See you tomorrow.", bool cut = false, string? sender = "Bob",
        string? senderAddress = "bob@example.com") => new(
        "AA", "alice@example.com", "store", "Inbox", "inbox", subject, sender, senderAddress, null, false, false, 1000, body, bodyTruncated: cut ? true : null,
        searchFields: fields);

    private static bool MayMatch(ComMailBrief mail, string? query = null, string? from = null, string? to = null, SearchIn searchIn = SearchIn.Everywhere) =>
        FreshMerge.MayMatch(mail, SearchWords.Parse(query, "query"), searchIn, SearchWords.Parse(from, "from"), SearchWords.Parse(to, "to"));

    // ------------------------------------------------------------------ what Outlook gives

    [Fact]
    public void EverythingASearchLooksIn_IsReadInOneCall()
    {
        FakePropertyAccessor properties = Having(
            (From, "Office Desk"), (FromAddress, "/o=Example/cn=desk"), (FromSmtp, "desk@example.com"), (Sender, "Carol Baker"), (SenderSmtp, "carol@example.com"),
            (To, "Dave Smith; Erin"), (Cc, ""), (Categories, new[] { "Travel", "Later" }), (Place, "Room 4"), (ToDo, "Call back"),
            (Delivered, new DateTime(2026, 7, 1, 12, 0, 0, DateTimeKind.Unspecified)));
        FakeNewMail mail = new()
        {
            PropertyAccessor = properties,
            Recipients = FakeOutlookList.Of(new FakeOutlookRecipient("Dave Smith", "dave@example.com"), new FakeOutlookRecipient("Erin", "erin@example.com")),
        };

        ComSearchFields read = OutlookComSession.ReadSearchFields(
            mail, true, new[] { new ComAttachmentInfo(1, "report.pdf", 1), new ComAttachmentInfo(2, null, 1, "Fwd: plan") }, true, out DateTime? delivered, out _);

        Assert.Equal(1, properties.Calls);
        Assert.Equal(new[] { "Office Desk", "Carol Baker" }, read.SenderNames);
        Assert.Equal(new[] { "desk@example.com", "carol@example.com" }, read.SenderAddresses);
        Assert.Equal(new[] { "Dave Smith", "Erin" }, read.RecipientNames);
        Assert.Equal(new[] { "dave@example.com", "erin@example.com" }, read.RecipientAddresses);
        Assert.Equal(new[] { "Travel", "Later", "Room 4", "Call back", "report.pdf", "Fwd: plan" }, read.Others);
        Assert.Equal((true, true, true), Whole(read));
        Assert.Equal(new DateTime(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc), delivered);
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(null, null)]
    public void WhetherAMailHasAttachments_IsWhatItsStoreSays_AsTheIndexHasIt(object? said, bool? read)
    {
        OutlookComSession.ReadSearchFields(
            new FakeReport { PropertyAccessor = said == null ? Having() : Having((Attachments, said)) }, true, new[] { new ComAttachmentInfo(1, "logo.png", 1) }, true, out _,
            out bool? hasAttachments);
        Assert.Equal(read, hasAttachments);
    }

    /// <summary>However the runtime hands the error number over, "the mail does not have it" is an answer.</summary>
    [Fact]
    public void APropertyTheMailDoesNotHave_WasReadAllTheSame()
    {
        foreach (object missing in new object[]
        {
            unchecked((int)0x8004010F), 0x8004010Fu, unchecked((int)0x80040102), new ErrorWrapper(unchecked((int)0x8004010F)), DBNull.Value, string.Empty,
        })
        {
            ComSearchFields read = Read(new FakeReport { PropertyAccessor = new FakePropertyAccessor { Missing = missing } });
            Assert.Equal((missing, (true, true, true)), (missing, Whole(read)));
            Assert.Empty(read.SenderNames.Concat(read.RecipientNames).Concat(read.Others));
        }
    }

    [Theory]
    [InlineData(From, true, false)]
    [InlineData(SenderSmtp, true, false)]
    [InlineData(Categories, true, false)]
    [InlineData(Place, true, false)]
    [InlineData(ToDo, true, false)]
    [InlineData(To, false, true)]
    [InlineData(Cc, false, true)]
    [InlineData(Bcc, false, true)]
    public void AnyOtherError_IsAPropertyThatWasNotRead(string property, bool recipients, bool others)
    {
        Assert.Equal((recipients, true, others), Whole(Read(new FakeReport { PropertyAccessor = Having((property, TooLong)) })));
    }

    [Fact]
    public void AMailThatGivesNoProperties_IsNotReadWhole()
    {
        FakePropertyAccessor refuses = new() { Refuses = true };
        Assert.Equal((false, true, false), Whole(Read(new FakeReport { PropertyAccessor = refuses })));

        // The list of recipients gives the names as well.
        FakeNewMail mail = new() { PropertyAccessor = refuses, Recipients = FakeOutlookList.Of(new FakeOutlookRecipient("Dave", "dave@example.com")) };
        Assert.Equal((true, true, false), Whole(Read(mail)));

        // And neither does one without a subject or a text to read.
        Assert.Equal((true, true, false), Whole(Read(new FakeNewMail(), textsRead: false)));
    }

    [Fact]
    public void ABounce_IsFoundByWhomItIsTo_ThoughItHasNoListOfRecipients()
    {
        ComSearchFields read = Read(new FakeReport { PropertyAccessor = Having((To, "Alice Example"), (Cc, "'team@example.com'")) });
        Assert.Equal(new[] { "Alice Example", "'team@example.com'" }, read.RecipientNames);
        Assert.True(read.RecipientsComplete);

        ComMailBrief bounce = Mail(read);
        foreach (string to in new[] { "alice", "Example Alice", "team@example.com", "example.com" })
        {
            Assert.True(FreshMerge.MatchesRecipient(bounce, SearchWords.Parse(to, "to")), to);
        }

        // Of Alice there is the name alone, and any other word may stand in the address behind it.
        foreach (string to in new[] { "erin", "erin@example.com", "example.org" })
        {
            Assert.True(MayMatch(bounce, to: to), to);
            Assert.True(MayMatch(bounce, query: to), to);
            Assert.False(FreshMerge.MatchesRecipient(bounce, SearchWords.Parse(to, "to")), to);
        }
    }

    /// <summary>
    /// A newsletter shows a text in the place of whom it is to, and its list of recipients is empty: nobody more can be
    /// looked for in it. Taken for a mail not read whole, it would make every search that it does not match refuse
    /// until the index has it.
    /// </summary>
    [Fact]
    public void AMailToUndisclosedRecipients_IsNotInDoubt_WhereOutlookGivesItsEmptyList()
    {
        FakePropertyAccessor shown = Having((From, "The shop"), (FromSmtp, "shop@example.com"), (To, "undisclosed-recipients:"));
        ComMailBrief newsletter = Mail(Read(new FakeNewMail { PropertyAccessor = shown, Recipients = FakeOutlookList.Of() }));
        Assert.False(MayMatch(newsletter, query: "invoice"));
        Assert.False(MayMatch(newsletter, to: "erin@example.com"));
        Assert.True(FreshMerge.MatchesRecipient(newsletter, SearchWords.Parse("undisclosed", "to")));

        // Without the list the name may be somebody's: where Outlook refuses it, and where the kind of item has none.
        foreach (object item in new object[]
        {
            new FakeNewMail { PropertyAccessor = shown, Recipients = FakeOutlookList.Of().Refusing(0) }, new FakeReport { PropertyAccessor = shown },
        })
        {
            Assert.True(MayMatch(Mail(Read(item)), query: "invoice"));
            Assert.True(MayMatch(Mail(Read(item)), to: "erin@example.com"));
        }

        // A name beside a list that has somebody is nobody's either, and a bounce to an address alone hides none.
        FakeOutlookList dave = FakeOutlookList.Of(new FakeOutlookRecipient("Dave", "dave@example.com"));
        Assert.False(MayMatch(Mail(Read(new FakeNewMail { PropertyAccessor = shown, Recipients = dave })), to: "erin@example.com"));
        Assert.False(MayMatch(Mail(Read(new FakeReport { PropertyAccessor = Having((To, "team@example.com")) })), to: "erin@example.com"));
    }

    [Fact]
    public void AMailToManyPeople_IsAskedForTheFirstOfThem_AndIsNotReadWhole()
    {
        object[] people = Enumerable.Range(1, OutlookComSession.MostRecipientsRead)
            .Select(i => (object)new FakeOutlookRecipient("Person " + i, "person" + i + "@example.com")).ToArray();
        Assert.True(Read(new FakeNewMail { Recipients = FakeOutlookList.Of(people) }).RecipientsComplete);

        // One more: it is not asked for, and refuses if it is.
        FakeOutlookList more = FakeOutlookList.Of(people.Append(new FakeOutlookRecipient("One More", "more@example.com")).ToArray());
        ComSearchFields read = Read(new FakeNewMail { Recipients = more.Refusing(people.Length + 1) });
        Assert.Equal(people.Length, read.RecipientAddresses.Count);
        Assert.False(read.RecipientsComplete);
        Assert.True(MayMatch(Mail(read), to: "more@example.com"));

        // `read` and a send still get everybody.
        Assert.Equal(people.Length + 1, MailRecipients.Read(new FakeNewMail { Recipients = more }, out bool complete).Count);
        Assert.True(complete);
    }

    [Fact]
    public void AnSmtpAddress_IsLookedUpOnlyForWhoShowsNone()
    {
        FakeExchangeRecipient outside = new("Dave", "dave@example.com", "other@example.com");
        FakeExchangeRecipient inside = new("Erin", "/o=Example/ou=Group/cn=Recipients/cn=erin", "erin@example.com");
        FakeExchangeRecipient unknown = new("Frank", "/o=Example/ou=Group/cn=Recipients/cn=frank", null);

        List<ComRecipientInfo> read = MailRecipients.Read(new FakeNewMail { Recipients = FakeOutlookList.Of(outside, inside, unknown) }, out bool complete);

        Assert.True(complete);
        Assert.Equal(new[] { "dave@example.com", "erin@example.com", unknown.Address }, read.Select(r => r.Address));
        Assert.Equal((0, 1, 1), (outside.PropertyAccessor.Calls, inside.PropertyAccessor.Calls, unknown.PropertyAccessor.Calls));

        // Exchange's own form is no address a person asks for, so of Frank only the name is known.
        ComSearchFields fields = Read(new FakeNewMail { Recipients = FakeOutlookList.Of(outside, unknown) });
        Assert.Equal(new[] { "dave@example.com" }, fields.RecipientAddresses);
        Assert.True(MayMatch(Mail(fields), to: "frank@example.com"));
        Assert.True(MayMatch(Mail(fields), to: "erin"));
        Assert.False(MayMatch(Mail(fields), from: "erin"));

        // Nobody was found yet for a name in a draft: it has no address, which is certain. One Outlook refuses to give is not.
        ComSearchFields draft = Read(new FakeNewMail { Recipients = FakeOutlookList.Of(outside, new FakeOutlookRecipient("Gina", null)) });
        Assert.False(MayMatch(Mail(draft), to: "gina@example.com"));
        ComSearchFields refused = Read(new FakeNewMail { Recipients = FakeOutlookList.Of(outside, new FakeRecipientWithoutAddress("Hal")) });
        Assert.True(MayMatch(Mail(refused), to: "hal@example.com"));
        Assert.Equal((true, true), (draft.RecipientsComplete, refused.RecipientsComplete));
    }

    [Fact]
    public void AnAttachedMail_HasTheNameItIsShownBy_AndOneWithoutANameAtAllIsNotRead()
    {
        static ComSearchFields Of(params object[] attachments)
        {
            IReadOnlyList<ComAttachmentInfo> read = OutlookComSession.SnapshotAttachments(
                new FakeOutlookItem { Attachments = FakeOutlookList.Of(attachments) }, out bool complete);
            return OutlookComSession.ReadSearchFields(new FakeNewMail(), true, read, complete, out _, out _);
        }

        FakeOutlookAttachment file = new("report.pdf", new byte[1]);
        ComSearchFields named = Of(file, new FakeAttachedMail("Fwd: plan"));
        Assert.Equal(new[] { "report.pdf", "Fwd: plan" }, named.Others);
        Assert.True(named.AttachmentsComplete);

        Assert.True(Of(file, new FakeAttachedMail(string.Empty)).AttachmentsComplete); // It has no name, and says so.
        Assert.False(Of(file, new FakeAttachedMail(null)).AttachmentsComplete);
    }

    // ------------------------------------------------------------------ what a search makes of it

    private static ComSearchFields Fields(bool recipients = true, bool attachments = true, bool others = true) => new(
        new[] { "Bob" }, new[] { "bob@example.com" }, new[] { "Dave" }, new[] { "dave@example.com" }, null, senderAddressesKnown: true, recipients,
        recipientAddressesKnown: true, attachments, others);

    [Fact]
    public void AWordTheMailDoesNotShow_IsInDoubt_OnlyWhereItCouldStandInWhatWasNotRead()
    {
        Assert.False(MayMatch(Mail(Fields()), query: "invoice"));
        Assert.True(MayMatch(Mail(Fields()), query: "offer"));

        foreach ((ComMailBrief mail, bool everywhere, bool body, bool subject) in new[]
        {
            (Mail(Fields(recipients: false)), true, false, false),
            (Mail(Fields(attachments: false)), true, false, false),
            (Mail(Fields(others: false)), true, false, false),
            (Mail(Fields(others: false), subject: null), true, false, true),
            (Mail(Fields(others: false), body: null), true, true, false),
            (Mail(Fields(), cut: true), true, true, false),
        })
        {
            Assert.Equal(
                (everywhere, body, subject),
                (MayMatch(mail, query: "invoice"), MayMatch(mail, query: "invoice", searchIn: SearchIn.BodyOnly),
                    MayMatch(mail, query: "invoice", searchIn: SearchIn.SubjectOnly)));
        }
    }

    [Fact]
    public void APersonTheMailDoesNotShow_IsInDoubt_OnlyWhereThePeopleWereNotRead()
    {
        Assert.True(MayMatch(Mail(Fields(recipients: false)), to: "erin"));
        Assert.False(MayMatch(Mail(Fields(others: false)), to: "erin"));
        Assert.True(MayMatch(Mail(Fields(others: false)), from: "erin"));
        Assert.False(MayMatch(Mail(Fields(recipients: false)), from: "erin"));

        // One thing that is certain to be no match settles it, whatever else was not read.
        Assert.False(MayMatch(Mail(Fields(recipients: false)), query: "offer", from: "erin", to: "erin"));

        // A sender known by name alone, as in Exchange where Outlook gives no SMTP address.
        ComSearchFields byName = new(
            new[] { "Bob" }, null, null, null, null, senderAddressesKnown: false, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true,
            othersComplete: true);
        ComMailBrief inside = Mail(byName, senderAddress: "/o=Example/cn=bob");
        foreach (string asked in new[] { "bob@example.com", "erin" })
        {
            Assert.True(MayMatch(inside, from: asked), asked);
            Assert.True(MayMatch(inside, query: asked), asked);
            Assert.False(MayMatch(inside, to: asked), asked);
            Assert.False(MayMatch(inside, query: asked, searchIn: SearchIn.SubjectOnly), asked);
        }

        Assert.False(FreshMerge.MatchesSender(inside, SearchWords.Parse("cn=bob", "from")));
    }

    /// <summary>Sender is From once more on most mails, and often under another name: one address then stands for both.</summary>
    [Fact]
    public void ASender_IsKnownByAnAddress_BesideTheNameOrBesideTheSameNameOrAsTheName()
    {
        const string InExchange = "/o=Example/cn=bob";
        Assert.True(Read(new FakeReport { PropertyAccessor = Having((From, "Bob"), (FromSmtp, "bob@example.com"), (Sender, "Bob")) }).SenderAddressesKnown);
        Assert.True(Read(new FakeReport { PropertyAccessor = Having((From, "The shop"), (FromAddress, "shop@example.com"), (Sender, "shop@example.com")) }).SenderAddressesKnown);
        Assert.True(Read(new FakeReport { PropertyAccessor = Having((From, "The shop"), (FromAddress, "shop@example.com"), (Sender, "Shop"), (SenderSmtp, "shop@example.com")) }).SenderAddressesKnown);
        Assert.True(Read(new FakeReport()).SenderAddressesKnown); // Nobody.
        Assert.False(Read(new FakeReport { PropertyAccessor = Having((From, "Bob"), (FromAddress, InExchange), (Sender, "Bob")) }).SenderAddressesKnown);
        Assert.False(Read(new FakeReport { PropertyAccessor = Having((From, "Office Desk"), (FromSmtp, "desk@example.com"), (Sender, "Carol Baker")) }).SenderAddressesKnown);
    }

    [Fact]
    public void ANewMailWhoseRecipientsWereNotAllRead_IsNotPassedOver()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        SearchWorld.Mail mail = world.Put(inbox, "Minutes", Noon, fields: Fields(recipients: false));
        SearchRequest request = new() { To = "erin", Top = 25 };
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service, request);
        Assert.Equal(("newMailNotRead", "Inbox"), (refused.Refusal.Reason, refused.Refusal.Folder));

        // A mail from before the period asked for is none of it, however little was read.
        Assert.Empty(service.Search(new SearchRequest { To = "erin", Top = 25, AfterUtc = Noon.AddMinutes(1) }).Hits);

        // Read as far as it goes and a match: a hit. This index gives every mail it holds to a search without words.
        Assert.Contains("Minutes", Subjects(service.Search(new SearchRequest { To = "dave", Top = 25 })));

        // Once the index holds it, the index has looked at everybody.
        world.Index(inbox, mail);
        using MailService later = world.Service();
        Assert.NotNull(later.Search(request));
    }

    [Fact]
    public void ANewMailOfWhichOnlyTheHeaderIsHere_WaitsForTheIndex_AndThenTheAnswerSaysThatItsTextWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        SearchWorld.Mail mail = world.Put(inbox, "Minutes", Noon, body: null) with { HeaderOnly = true };
        inbox.InOutlook[^1] = mail;
        using MailService service = world.Service();
        Assert.Equal("newMailNotRead", Refused(service).Refusal.Reason);

        world.Index(inbox, mail);
        using MailService later = world.Service();
        SearchOutcome answer = later.Search(Request());
        Assert.Empty(answer.Hits);
        Assert.Equal(SearchRefusalTexts.OnlyTheHeaderIsHere(1), Assert.Single(answer.Advice!));

        // The header has what these ask for.
        Assert.Null(later.Search(new SearchRequest { Query = "invoice", SearchIn = SearchIn.SubjectOnly, Top = 25 }).Advice);
        Assert.Null(later.Search(new SearchRequest { From = "bob", Top = 25 }).Advice);
    }

    /// <summary>
    /// The table of Drafts shows names alone, so a draft is opened where a word may stand in an address. What it says itself is
    /// certain, also of a name nobody was found for yet.
    /// </summary>
    [Theory]
    [InlineData("dave@example.com", 1)]
    [InlineData(null, 0)]
    public void ADraftIsOpened_WhereItsPeopleAreKnownByNameAlone(string? address, int hits)
    {
        static ComSearchFields To(string? address, bool known) => new(
            null, null, new[] { "Dave" }, address == null ? null : new[] { address }, null,
            senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: known, attachmentsComplete: true, othersComplete: true);
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Put(drafts, "Offer", fields: To(null, known: false), wholeFields: To(address, known: true));
        using MailService service = world.Service();

        Assert.Equal(hits, service.Search(new SearchRequest { To = "dave@example.com", FolderId = drafts.Id, Top = 25 }).Hits.Count);
        Assert.Equal(new[] { "Offer" }, world.Opened);
    }

    /// <summary>
    /// A draft to more people than are read stays in doubt after it was opened. It is not asked about for ever: once the index
    /// has had its time, the search goes by that for this draft, and for the others by what Outlook showed.
    /// </summary>
    [Fact]
    public void ADraftThatStaysInDoubt_GoesByTheIndexInTheEnd_AndItAlone()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        SearchWorld.Mail toMany = world.Put(drafts, "Minutes", Noon, fields: Fields(recipients: false), wholeFields: Fields(recipients: false));
        SearchWorld.Mail other = world.Put(drafts, "Offer", Noon.AddMinutes(-1), whole: "with the invoice");

        // The index has both from before their last change, and the word was written since.
        world.Index(drafts, toMany with { ReceivedUtc = Noon.AddHours(-1) });
        world.Index(drafts, other with { ReceivedUtc = Noon.AddHours(-1), Whole = "without it" });
        using MailService service = world.Service();
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("newMailNotRead", "Drafts"), (refusal.Reason, refusal.Folder));

        world.Now += DifferenceWatch.AnnouncementTime;
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "Offer" }, Subjects(answer));
        Assert.Equal(SearchRefusalTexts.SearchedAsTheyWere(1, "Drafts", "alice@example.com"), Assert.Single(answer.Advice!));
    }
}
