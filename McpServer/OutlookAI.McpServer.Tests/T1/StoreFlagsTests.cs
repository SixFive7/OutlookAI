// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What <c>list_accounts</c> says of a store the index holds nothing of: read from its server, or on this PC and simply
/// not in the index. Until 2026-12-28 every one of them was called online only, a data file of contacts included.
/// </summary>
public sealed class StoreFlagsTests
{
    [Theory]
    [InlineData(3, false, false, false)] // a data file, whatever the index knows of it
    [InlineData(3, null, null, false)]
    [InlineData(0, true, false, false)] // a new account Windows Search has yet to take in
    [InlineData(4, true, null, false)]
    [InlineData(0, false, false, true)] // read from its server
    [InlineData(0, false, null, true)]
    [InlineData(1, false, true, false)] // a shared mailbox: cached and indexed, and it says it is not cached
    [InlineData(1, false, false, true)] // an Online Archive
    [InlineData(1, false, null, false)] // which of the two, while the index does not answer, is not known
    [InlineData(null, null, false, true)]
    public void OnlineOnly_IsAStoreReadFromItsServer(int? exchangeStoreType, bool? isCachedExchange, bool? inLocalIndex, bool expected)
        => Assert.Equal(expected, MailService.IsOnlineOnly(exchangeStoreType, isCachedExchange, inLocalIndex));

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASharedMailboxOfTheNameOfAnAccountsOwn_IsStillADelegate()
    {
        ComStoreDetail[] stores =
        {
            new("Sales", "AA40", 0, true), new("Sales", "AA50", 1, false, rootFolderEntryId: TestFolders.RootEntryId("the shared one")),
        };
        IOutlookSession session = StandInSession.Create(
            stores, s => s.Answering(nameof(IOutlookSession.GetAccounts), _ => (IReadOnlyList<ComAccountInfo>)new[] { new ComAccountInfo("sales@example.com", "Sales", "Sales", "AA40") }));
        using MailService service = new(new DirectGateway(session), null, new StubIndexClient(Array.Empty<string>(), DateTime.UnixEpoch));

        Assert.Equal(new[] { false, true }, service.ListAccounts().Stores.Select(s => s.IsDelegate));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AStoreOnThisPcThatTheIndexDoesNotHold_IsNotOnlineOnly_AndStillNotSearchable()
    {
        ComStoreDetail[] stores =
        {
            new("Contacts", Convert.ToHexString(TestFolders.PstStoreEntryId(@"C:\Data\Contacts.pst")), 3, false, ownName: "Contacts"),
            new("carol@example.com", "AA50", 0, true), new("bob@example.com", "AA40", 0, false),
        };
        IOutlookSession session = StandInSession.Create(
            stores, s => s.Answering(nameof(IOutlookSession.GetAccounts), _ => (IReadOnlyList<ComAccountInfo>)Array.Empty<ComAccountInfo>()));
        using MailService service = new(new DirectGateway(session), null, new StubIndexClient(Array.Empty<string>(), DateTime.UnixEpoch));

        IReadOnlyList<StoreView> listed = service.ListAccounts().Stores;
        Assert.Equal(new[] { false, false, true }, listed.Select(s => s.OnlineOnly));
        Assert.All(listed, s => Assert.Equal((false, (bool?)false), (s.LocallySearchable, s.InLocalIndex)));
    }
}
