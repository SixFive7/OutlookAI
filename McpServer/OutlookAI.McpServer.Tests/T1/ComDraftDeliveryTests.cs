// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What is read of a draft beside its text and its recipients: in whose name it goes, where the answers go, when it is
/// delivered and what it asks for (<see cref="ComDraftDelivery"/>). Outlook gives the delivery time in the PC's zone, so the
/// tests name a zone of their own.
/// </summary>
public sealed class ComDraftDeliveryTests
{
    private const string FromAddress = OutlookComSession.FromAddressColumn;

    private readonly StandInMailItem _draft = new StandInOutlook().AddMailbox("me@example.com").Drafts.Put();

    [Fact]
    public void ADraftLikeAnyOther_SaysNothing()
    {
        ComDraftDelivery plain = Read(() => throw new InvalidOperationException("nobody is named, so nothing is looked up"));

        Assert.Equal((null, 0, null), (plain.OnBehalfOf, plain.ReplyTo.Count, plain.DeliverAfterUtc));
        Assert.Equal((false, false, 1), (plain.ReadReceiptRequested, plain.DeliveryReceiptRequested, plain.Importance));
        Assert.Empty(plain.Unread);
    }

    [Fact]
    public void WhatADraftAsksFor_IsRead()
    {
        _draft.SentOnBehalfOfName = " The board ";
        _draft.ReplyRecipients = FakeOutlookList.Of(
            new FakeOutlookRecipient("Bob", "bob@example.com"), new FakeOutlookRecipient("cor@example.com", "cor@example.com") { RefusesType = true },
            new FakeOutlookRecipient("Dan", null));
        _draft.DeferredDeliveryTime = new DateTime(2030, 5, 1, 9, 0, 0, DateTimeKind.Unspecified);
        _draft.ReadReceiptRequested = true;
        _draft.OriginatorDeliveryReportRequested = true;
        _draft.Importance = 2;

        ComDraftDelivery read = Read(() => ["me@example.com", "Me"]);

        Assert.Equal("The board", read.OnBehalfOf);
        Assert.Equal(["Bob <bob@example.com>", "cor@example.com", "Dan"], read.ReplyTo);
        Assert.Equal(new DateTime(2030, 5, 1, 1, 47, 0, DateTimeKind.Utc), read.DeliverAfterUtc);
        Assert.Equal((true, true, 2), (read.ReadReceiptRequested, read.DeliveryReceiptRequested, read.Importance));
        Assert.Empty(read.Unread);
    }

    /// <summary>
    /// On the PC's clock the hour in which summer time ends comes twice, and Outlook's own value does not say which of the two it is:
    /// the property behind it does.
    /// </summary>
    [Fact]
    public void ADeliveryTime_IsTheMomentItself_WhereTheClockGivesItTwice()
    {
        _draft.DeferredDeliveryTime = new DateTime(2030, 10, 1, 2, 30, 0, DateTimeKind.Unspecified);
        _draft.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x000F0040"] = new DateTime(2030, 9, 30, 18, 17, 0, DateTimeKind.Unspecified);

        ComDraftDelivery read = ComDraftDelivery.Read(_draft, () => [], ComDateValueTests.OddDaylightZone);

        Assert.Equal(new DateTime(2030, 9, 30, 18, 17, 0, DateTimeKind.Utc), read.DeliverAfterUtc);
        Assert.Empty(read.Unread);
    }

    /// <summary>Outlook can write the sender's own name or address in From, and that is nobody else.</summary>
    [Theory]
    [InlineData("me@example.com", null)]
    [InlineData("ME", null)]
    [InlineData("My own name in the address book", "me@example.com")]
    public void ANameInFromThatIsTheSendersOwn_IsNobodyElses(string inFrom, string? address)
    {
        _draft.SentOnBehalfOfName = inFrom;
        if (address != null)
        {
            _draft.PropertyAccessor.All[FromAddress] = address;
        }

        Assert.Null(Read(() => ["me@example.com", "Me"]).OnBehalfOf);
    }

    /// <summary>
    /// Two mailboxes can have one name, and the sender's own can be that name too. The address tells them apart, so it stands beside
    /// the name.
    /// </summary>
    [Theory]
    [InlineData("Support", "Support <desk@example.com>")]
    [InlineData("Me", "Me <desk@example.com>")]
    [InlineData("desk@example.com", "desk@example.com")]
    public void ANameInFromWithAnotherAddress_IsSomebodyElse_AndIsNamedWithIt(string inFrom, string read)
    {
        _draft.SentOnBehalfOfName = inFrom;
        _draft.PropertyAccessor.All[FromAddress] = "desk@example.com";

        Assert.Equal(read, Read(() => ["me@example.com", "Me"]).OnBehalfOf);
    }

    [Fact]
    public void WhatOutlookDoesNotGive_IsNamed_AndTheRestIsRead()
    {
        _draft.ReadReceiptRequested = true;
        _draft.ReplyRecipients = FakeOutlookList.Of(new FakeOutlookRecipient("Bob", "bob@example.com"), new FakeOutlookRecipient("Cor", "cor@example.com")).Refusing(2);

        ComDraftDelivery read = Read(() => []);

        Assert.Equal(["where the answers go"], read.Unread);
        Assert.Equal(["Bob <bob@example.com>"], read.ReplyTo);
        Assert.True(read.ReadReceiptRequested);
        Assert.Equal(
            ["the name in From", "where the answers go", "its delivery time", "whether it asks for a read receipt", "whether it asks for a delivery receipt", "its importance"],
            ComDraftDelivery.Read(new object(), () => [], ComDateValueTests.OddFixedZone).Unread);
    }

    private ComDraftDelivery Read(Func<IReadOnlyCollection<string>> ownNames) => ComDraftDelivery.Read(_draft, ownNames, ComDateValueTests.OddFixedZone);
}
