// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Who a mail is from is its From, in <c>read</c> and in the check of new mail as in the index. A mail that somebody sent for
/// another has the one who sent it in Sender, and a false mail can have a known name there: given as who it is from, an AI
/// would tell the user that this person wrote it.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FromAndSenderTests
{
    private const string FromName = "0x0042001F";
    private const string FromAddress = "0x0065001F";
    private const string FromSmtp = "0x5D02001F";
    private const string SenderName = "0x0C1A001F";
    private const string SenderAddress = "0x0C1F001F";
    private const string SenderSmtp = "0x5D01001F";
    private const string InExchange = "/o=Example/ou=Group/cn=Recipients/cn=ann";

    /// <summary>A mail whose Sender is Ann.</summary>
    public sealed class MailOfTwo
    {
        public string EntryID => "00C3";

        public int Class => 43;

        public string SenderName => "Ann";

        public string SenderEmailAddress => "ann@example.com";

        public FakePropertyAccessor PropertyAccessor { get; init; } = new();
    }

    private static MailOfTwo Having(params (string Property, string Value)[] values) => new()
    {
        PropertyAccessor = new FakePropertyAccessor { Values = values.ToDictionary(v => v.Property, v => (object?)v.Value) },
    };

    private static (string? Name, string? Address, string? SentBy) Read(MailOfTwo mail)
    {
        using MailService service = new(new DirectGateway(ForwardingSession.Create(
            (method, _) => method.Name == nameof(IOutlookSession.TryReadItem) ? OutlookComSession.SnapshotDetail(mail, includeHeaders: false, includeBody: true) : null,
            defaultsForTheRest: true)));
        ReadOutcome read = service.Read(new string('A', 48));
        return (read.FromName, read.FromAddress, read.SentBy);
    }

    private static (string? Name, string? Address) NewMail(MailOfTwo mail)
    {
        ComMailBrief brief = OutlookComSession.SnapshotBrief(new object(), mail, null, null, includeBody: false);
        return (brief.SenderName, brief.SenderAddress);
    }

    [Fact]
    public void AMailThatSomebodySentForAnother_IsFromTheOther_AndSaysWhoSentIt()
    {
        MailOfTwo mail = Having((FromName, "Office Desk"), (FromSmtp, "desk@example.com"), (SenderName, "Ann"), (SenderSmtp, "ann@example.com"));
        Assert.Equal(("Office Desk", "desk@example.com", "Ann <ann@example.com>"), Read(mail));
        Assert.Equal(("Office Desk", "desk@example.com"), NewMail(mail));

        // Of somebody in Exchange there can be no mail address, and then the names tell them apart.
        mail = Having((FromName, "Office Desk"), (FromAddress, InExchange), (SenderName, "Ann"), (SenderSmtp, "ann@example.com"));
        Assert.Equal(("Office Desk", InExchange, "Ann <ann@example.com>"), Read(mail));
    }

    [Fact]
    public void AMailOfOnePerson_IsFromThatPerson_AndSaysNoMore()
    {
        foreach (MailOfTwo mail in new[]
                 {
                     Having((FromName, "Ann"), (FromAddress, "ann@example.com"), (SenderName, "Ann"), (SenderAddress, "ann@example.com")),
                     Having((FromName, "Ann"), (FromSmtp, "ann@example.com"), (FromAddress, InExchange), (SenderName, "Ann A."), (SenderSmtp, "ANN@example.com")),
                     Having((FromName, "Ann"), (FromAddress, InExchange), (SenderName, "ann"), (SenderSmtp, "ann@example.com")),
                     Having((FromName, "Ann"), (SenderName, "Ann"), (SenderSmtp, "ann@example.com")),
                     Having((SenderName, "Ann"), (SenderSmtp, "ann@example.com")),
                     Having(),
                     new MailOfTwo { PropertyAccessor = new FakePropertyAccessor { Refuses = true } },
                 })
        {
            Assert.Equal(("Ann", "ann@example.com", null), Read(mail));
            Assert.Equal(("Ann", "ann@example.com"), NewMail(mail));
        }
    }
}
