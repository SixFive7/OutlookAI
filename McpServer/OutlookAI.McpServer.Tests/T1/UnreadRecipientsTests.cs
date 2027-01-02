// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Reading a mail's recipients and its attachments, and whether that says when it is not all of them. A list that ends
/// at the first one Outlook refuses, without a sign of it, would show fewer people than the mail goes to. What
/// <c>send</c> does with it is in <see cref="SendWaysTests"/>.
/// </summary>
public sealed class UnreadRecipientsTests
{
    private static readonly FakeOutlookList Three = FakeOutlookList.Of(
        new FakeOutlookRecipient("Ann", "ann@example.com"),
        new FakeOutlookRecipient("Bob", "bob@example.com", type: 2),
        new FakeOutlookRecipient("Cor", "cor@example.com", type: 3));

    [Fact]
    public void RecipientsOutlookGives_AreAllOfThem_AndNoneIsAllOfThemToo()
    {
        List<ComRecipientInfo> recipients = MailRecipients.Read(new FakeOutlookItem { Recipients = Three }, out bool complete);

        Assert.True(complete);
        Assert.Equal(new[] { "to:ann@example.com", "cc:bob@example.com", "bcc:cor@example.com" }, recipients.Select(r => r.Kind + ":" + r.Address));

        Assert.Empty(MailRecipients.Read(new FakeOutlookItem(), out complete));
        Assert.True(complete);
    }

    [Theory]
    [InlineData(1, "bob@example.com cor@example.com")]
    [InlineData(2, "ann@example.com cor@example.com")]
    [InlineData(3, "ann@example.com bob@example.com")]
    [InlineData(0, "")]
    public void ARecipientOrTheCountRefused_IsSaid_AndTheOthersAreStillGiven(int refused, string given)
    {
        List<ComRecipientInfo> recipients =
            MailRecipients.Read(new FakeOutlookItem { Recipients = Three.Refusing(refused) }, out bool complete);

        Assert.False(complete);
        Assert.Equal(given, string.Join(" ", recipients.Select(r => r.Address)));
    }

    [Fact]
    public void ARecipientWithNeitherNameNorAddress_IsNotAllOfThem_AndOneOfTheTwoIsEnough()
    {
        _ = MailRecipients.Read(
            new FakeOutlookItem { Recipients = FakeOutlookList.Of(new FakeOutlookRecipient(null, null)) }, out bool complete);
        Assert.False(complete);

        _ = MailRecipients.Read(
            new FakeOutlookItem { Recipients = FakeOutlookList.Of(new FakeOutlookRecipient("Ann", null)) }, out complete);
        Assert.True(complete);
    }

    /// <summary>It can be a blind copy, which is then shown among those everybody sees.</summary>
    [Fact]
    public void ARecipientWhoseKindIsRefused_IsGiven_AndTheListIsNotComplete()
    {
        List<ComRecipientInfo> recipients = MailRecipients.Read(
            new FakeOutlookItem { Recipients = FakeOutlookList.Of(new FakeOutlookRecipient("Ann", "ann@example.com"), new FakeOutlookRecipient("Cor", "cor@example.com", type: 3) { RefusesType = true }) },
            out bool complete);

        Assert.False(complete);
        Assert.Equal(new[] { ("to", "ann@example.com"), ("unknown", "cor@example.com") }, recipients.Select(r => (r.Kind, r.Address!)));
    }

    [Fact]
    public void AnItemThatIsNoMail_AndHasNoLists_MissesNothing_ButAMailWithoutThemDoes()
    {
        Assert.Empty(MailRecipients.Read(new FakeOutlookNote(), out bool recipientsComplete));
        Assert.True(recipientsComplete);
        Assert.Empty(OutlookComSession.SnapshotAttachments(new FakeOutlookNote(), out bool attachmentsComplete));
        Assert.True(attachmentsComplete);

        // An object without a Class: what cannot be told is not called complete.
        Assert.Empty(MailRecipients.Read(new object(), out recipientsComplete));
        Assert.False(recipientsComplete);
        Assert.Empty(OutlookComSession.SnapshotAttachments(new object(), out attachmentsComplete));
        Assert.False(attachmentsComplete);
    }

    /// <summary>An appointment has both lists, and is no mail. "No people" would be untrue of one whose list Outlook refused.</summary>
    [Fact]
    public void AnItemThatIsNoMail_AndHasTheLists_SaysThatTheyCouldNotBeRead()
    {
        Assert.Empty(MailRecipients.Read(new RefusingAppointment(), out bool recipientsComplete));
        Assert.False(recipientsComplete);
        Assert.Empty(OutlookComSession.SnapshotAttachments(new RefusingAppointment(), out bool attachmentsComplete));
        Assert.False(attachmentsComplete);
    }

    /// <summary>An appointment whose two lists Outlook refuses. Public, because it is bound to late.</summary>
    public sealed class RefusingAppointment
    {
        public int Class => 26;

        public object Recipients => throw FakeOutlookItem.Refusal();

        public object Attachments => throw FakeOutlookItem.Refusal();
    }

    [Fact]
    public void AnAttachmentOrTheCountRefused_IsSaid_AndTheOthersKeepTheirIndex()
    {
        FakeOutlookList files = FakeOutlookList.Of(
            new FakeOutlookAttachment("a.pdf", new byte[1]), new FakeOutlookAttachment(null, new byte[2]), new FakeOutlookAttachment("c.pdf", new byte[3]));

        Assert.Equal(new[] { 1, 2, 3 }, Indexes(files, out bool complete));
        Assert.True(complete);

        Assert.Equal(new[] { 1, 3 }, Indexes(files.Refusing(2), out complete));
        Assert.False(complete);

        Assert.Empty(Indexes(files.Refusing(0), out complete));
        Assert.False(complete);
    }

    [Theory]
    [InlineData(true, null)]
    [InlineData(false, true)]
    public void Read_GivesWhatWasRead_AndFlagsAListThatIsNotAllOfIt(bool complete, bool? flag)
    {
        ComItemDetail detail = new ComItemDetail(
            entryId: "00000000AA", storeDisplayName: "Work", folderPath: "\\\\Work\\Inbox", itemClass: 43, subject: "Order 4711",
            senderName: null, senderAddress: null, receivedTime: null, sentTime: null,
            recipients: new[] { new ComRecipientInfo("to", "Ann", "ann@example.com") },
            body: "text", bodyOrigin: "text",
            attachments: new[] { new ComAttachmentInfo(1, "a.pdf", 1) },
            sizeBytes: null, isRead: true, conversationId: null, internetMessageId: null, headers: null,
            recipientsComplete: complete, attachmentsComplete: complete);
        using MailService service = new MailService(new DirectGateway(ForwardingSession.Create((method, args) =>
        {
            Assert.Equal(nameof(IOutlookSession.TryReadItem), method.Name);
            ProxyArgs.SetOut(method, args, "error", null);
            return detail;
        })));

        ReadOutcome read = service.Read(new string('A', 80));

        Assert.Equal("ann@example.com", Assert.Single(read.Recipients).Address);
        Assert.Equal(flag, read.RecipientsTruncated);
        Assert.Null(read.RecipientsTotal);
        Assert.Equal("a.pdf", Assert.Single(read.Attachments).FileName);
        Assert.Equal(flag, read.AttachmentsTruncated);
        Assert.Null(read.AttachmentsTotal);
    }

    /// <summary>A list of Outlook's that counts how often it was asked for its length, and how often one of its members was opened.</summary>
    public sealed class CountedList
    {
        private readonly int _count;
        private readonly Func<int, object> _member;

        public CountedList(int count, Func<int, object> member)
        {
            _count = count;
            _member = member;
        }

        public int Count
        {
            get
            {
                Counted++;
                return _count;
            }
        }

        internal int Counted { get; private set; }

        internal int Opened { get; private set; }

        public object this[int index]
        {
            get
            {
                Opened++;
                return _member(index);
            }
        }
    }

    /// <summary>A mail with lists of any length.</summary>
    public sealed class MailToMany
    {
        public string EntryID => "00000000AA";

        public int Class => 43;

        public CountedList Recipients { get; init; } = null!;

        public CountedList Attachments { get; init; } = null!;
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(500, 100, 500)]
    [InlineData(100, 100, null)]
    public void Read_OpensNoMoreThanItNames_AndGivesOutlooksOwnNumber(int there, int opened, int? total)
    {
        MailToMany mail = new()
        {
            Recipients = new CountedList(there, i => new FakeOutlookRecipient("P" + i, "p" + i + "@example.com")),
            Attachments = new CountedList(there, i => new FakeOutlookAttachment("f" + i + ".pdf", new byte[1])),
        };
        using MailService service = new MailService(new DirectGateway(ForwardingSession.Create(
            (_, _) => OutlookComSession.SnapshotDetail(mail, includeHeaders: false, includeBody: true), defaultsForTheRest: true)));

        ReadOutcome read = service.Read(new string('A', 80));

        Assert.Equal((opened, opened), (mail.Recipients.Opened, mail.Attachments.Opened));
        Assert.Equal((1, 1), (mail.Recipients.Counted, mail.Attachments.Counted));
        Assert.Equal((total, total), (read.RecipientsTotal, read.AttachmentsTotal));
        Assert.Equal(total != null, read.RecipientsTruncated ?? false);
        Assert.Equal(total != null, read.AttachmentsTruncated ?? false);
        Assert.Equal(Enumerable.Range(1, 100).Select(i => "p" + i + "@example.com"), read.Recipients.Select(r => r.Address));
        Assert.Equal(Enumerable.Range(1, 100), read.Attachments.Select(a => a.Index));
    }

    private static IEnumerable<int> Indexes(FakeOutlookList files, out bool complete)
    {
        return OutlookComSession.SnapshotAttachments(new FakeOutlookItem { Attachments = files }, out complete).Select(a => a.Index);
    }
}
