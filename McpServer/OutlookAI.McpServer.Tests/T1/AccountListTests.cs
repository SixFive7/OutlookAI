// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>One account that Outlook refuses to give costs none of the others.</summary>
public sealed class AccountListTests
{
    private static AccountList Accounts(params string?[] all) => new(new StandInContacts.ListOf<string>(all));

    [Fact]
    public void AnAccountThatDoesNotOpen_IsPassedOver_AndTheOnesAfterItAreGiven()
    {
        AccountList accounts = Accounts("first", null, "third");

        Assert.Equal(3, accounts.Count);
        Assert.Equal(new object?[] { "first", null, "third" }, Enumerable.Range(1, 3).Select(place => accounts[place]));
        Assert.Equal("COMException 0x80004005", accounts.Refusal);
    }

    [Fact]
    public void ASearchThatFoundNone_FailsAsOutlookDid_WhenTheOneThatWasMeantMayBeTheOneThatDidNotOpen()
    {
        AccountList accounts = Accounts("first", null);
        accounts.ThrowIfOneWasRefused();
        _ = accounts[1];
        accounts.ThrowIfOneWasRefused();
        Assert.Null(accounts.Refusal);

        Assert.Null(accounts[2]);
        Assert.Throws<COMException>(accounts.ThrowIfOneWasRefused);
    }

    [Fact]
    public void AnOutlookThatIsGone_IsNoRefusedAccount()
    {
        AccountList accounts = new(new GoneAccounts());

        Assert.Equal(StandInContacts.NoOutlook().HResult, Assert.Throws<COMException>(() => accounts[1]).HResult);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ListAccounts_NamesWhatItDoesNotKnow_BesideTheOtherAccounts()
    {
        IOutlookSession session = StandInSession.Create(
            new[] { new ComStoreDetail("Work", "AA40", 0, true) },
            s => s.Answering(nameof(IOutlookSession.GetAccounts), _ => (IReadOnlyList<ComAccountInfo>)new[]
            {
                new ComAccountInfo("ana@example.com", "Ana", "Work", "AA40"),
                new ComAccountInfo(null, null, null, deliveryStoreOpenFailure: "COMException 0x80004005"),
            }));
        using MailService service = new(new DirectGateway(session), null, new StubIndexClient(Array.Empty<string>(), DateTime.UnixEpoch));

        IReadOnlyList<AccountView> accounts = service.ListAccounts().Accounts;

        Assert.Equal(new[] { "ana@example.com", null }, accounts.Select(a => a.SmtpAddress));
        Assert.Null(accounts[0].OpenFailure);
        Assert.Equal("Outlook did not open this account (COMException 0x80004005)", accounts[1].OpenFailure);
    }

    /// <summary>
    /// Outlook does not end while somebody holds an object of it, so a search that breaks off gives back what it took. A
    /// dictionary of Windows stands in for the account, because only a real COM object can be given back.
    /// </summary>
    [Fact]
    public void AnAccountTaken_IsGivenBack_AlsoWhenTheSearchBreaksOff()
    {
        object account = ComObject();
        AccountList accounts = new(new StandInContacts.ListOf<object>(account));
        _ = Assert.Throws<COMException>(() => OutlookComSession.FindIn(accounts, _ => throw StandInContacts.NoOutlook()));
        Assert.True(IsGivenBack(account));

        account = ComObject();
        accounts = new AccountList(new GoneAfterTheFirst(account));
        _ = Assert.Throws<COMException>(() => OutlookComSession.FindDelivering(accounts, "AA40", "Work", _ => true));
        Assert.True(IsGivenBack(account));

        account = ComObject();
        accounts = new AccountList(new StandInContacts.ListOf<object>(ComObject(), account));
        Assert.Same(account, OutlookComSession.FindIn(accounts, each => each == account));
        Assert.False(IsGivenBack(account));
        ComObjects.Release(account);
    }

    private static object ComObject() => Activator.CreateInstance(Type.GetTypeFromProgID("Scripting.Dictionary", throwOnError: true)!)!;

    private static bool IsGivenBack(object comObject)
    {
        try
        {
            _ = Marshal.Release(Marshal.GetIUnknownForObject(comObject));
            return false;
        }
        catch (InvalidComObjectException)
        {
            return true;
        }
    }

    /// <summary>Two accounts of an Outlook that ends after the first was read.</summary>
    public sealed class GoneAfterTheFirst(object first)
    {
        public int Count => 2;

        public object this[int place] => place == 1 ? first : throw StandInContacts.NoOutlook();
    }

    /// <summary>Accounts of an Outlook that has ended.</summary>
    public sealed class GoneAccounts
    {
        public int Count => 1;

        public object this[int place] => throw StandInContacts.NoOutlook();
    }
}
