using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Question 243 (b), decided 2026-11-30: one walk over Outlook's store list for every walk, which passes over a store
/// Outlook cannot open and goes on. Reported against 3.1.0.325 on 2026-11-23: one store whose <c>Stores.Item(i)</c>
/// answered <c>COMException 0x80040111</c> (MAPI_E_LOGON_FAILED, "logon failed") failed every unscoped search, the
/// health check and every read of an index hit, because the walks fetched each store unguarded.
/// <para>
/// No Outlook and no mailbox: the walker reads an <see cref="IStoreList"/>, and these tests hand it lists whose store
/// at one position throws what a real one did - which no test machine's Outlook has. The controls are the point as
/// much as the failure: Outlook going away must still leave the walk, or the gateway's one rebuild of the session
/// would see "a store would not open" instead of a disconnect.
/// </para>
/// </summary>
public sealed class StoreWalkerTests
{
    private const int LogonFailed = unchecked((int)0x80040111);

    // ============================================================== the walk

    [Fact]
    public void AStoreThatWillNotOpen_IsPassedOverWithWhatItAnswered_AndTheWalkGoesOn()
    {
        FakeStores stores = new FakeStores(4, failAt: 2, failWith: new COMException("logon failed", LogonFailed));

        List<StoreSlot> slots = StoreWalker.Walk(stores).ToList();

        Assert.Equal(new[] { 1, 2, 3, 4 }, slots.Select(s => s.Position));
        Assert.Equal(new[] { true, false, true, true }, slots.Select(s => s.Opened));
        Assert.Equal("COMException 0x80040111", slots[1].OpenFailure);
        Assert.Null(slots[1].Store);
        Assert.All(new[] { slots[0], slots[2], slots[3] }, s => Assert.Null(s.OpenFailure));
        Assert.Equal(4, stores.ItemCalls);
    }

    [Theory]
    [InlineData(unchecked((int)0x8004011D))] // MAPI_E_FAILONEPROVIDER
    [InlineData(unchecked((int)0x80040115))] // MAPI_E_NETWORK_ERROR
    [InlineData(unchecked((int)0x8004010F))] // MAPI_E_NOT_FOUND
    public void EveryStoreErrorOutlookGives_IsPassedOver(int hresult)
    {
        FakeStores stores = new FakeStores(3, failAt: 1, failWith: new COMException("store error", hresult));

        List<StoreSlot> slots = StoreWalker.Walk(stores).ToList();

        Assert.Equal(3, slots.Count);
        Assert.False(slots[0].Opened);
        Assert.Equal(hresult, ComObjects.HResultOf(slots[0].OpenFailure));
        Assert.True(slots[1].Opened);
        Assert.True(slots[2].Opened);
    }

    [Theory]
    [InlineData(unchecked((int)0x80010108))] // RPC_E_DISCONNECTED
    [InlineData(unchecked((int)0x800706BA))] // RPC_S_SERVER_UNAVAILABLE
    [InlineData(unchecked((int)0x800706BE))] // RPC_S_CALL_FAILED
    public void ADisconnect_LeavesTheWalk_SoTheGatewayCanRebuildTheSession(int hresult)
    {
        // The control. Outlook going away is not one store's failure: a walk that labelled it "would not open"
        // and went on would answer "N stores would not open" from a dead session, and the gateway's rebuild,
        // which keys on these HRESULTs, would never run.
        FakeStores stores = new FakeStores(3, failAt: 2, failWith: new COMException("gone", hresult));

        COMException thrown = Assert.Throws<COMException>(() => StoreWalker.Walk(stores).ToList());

        Assert.Equal(hresult, thrown.HResult);
    }

    [Fact]
    public void AReleasedReference_AndTheBindersDeadProxyShape_LeaveTheWalkToo()
    {
        Assert.Throws<InvalidComObjectException>(() =>
            StoreWalker.Walk(new FakeStores(2, failAt: 1, failWith: new InvalidComObjectException("released"))).ToList());
        Assert.Throws<MissingMemberException>(() =>
            StoreWalker.Walk(new FakeStores(2, failAt: 1, failWith: new MissingMemberException("Could not get dispatch ID"))).ToList());
    }

    [Fact]
    public void AListThatWillNotSayHowManyStoresItHolds_FailsTheWalk_ForNoStoreCanBeBlamed()
    {
        FakeStores stores = new FakeStores(3) { CountFailure = new COMException("no count", LogonFailed) };

        Assert.Throws<COMException>(() => StoreWalker.Walk(stores).ToList());
    }

    [Fact]
    public void AStoreThatAnswersWithNoObject_IsRecordedAsNotOpened()
    {
        FakeStores stores = new FakeStores(2) { NullAt = 1 };

        List<StoreSlot> slots = StoreWalker.Walk(stores).ToList();

        Assert.False(slots[0].Opened);
        Assert.Equal(StoreWalker.NoStoreObject, slots[0].OpenFailure);
        Assert.True(slots[1].Opened);
    }

    [Fact]
    public void TheWalkIsLazy_ACallerThatStopsEarly_FetchesNoStoreAfterIt()
    {
        // Find-by-name, the folder-by-id walk and the sweep's deadline all stop early: no store after the stop may
        // be fetched, for each fetch is one more call into a store that may not open.
        FakeStores stores = new FakeStores(5);

        foreach (StoreSlot slot in StoreWalker.Walk(stores))
        {
            if (slot.Position == 2)
            {
                break;
            }
        }

        Assert.Equal(2, stores.ItemCalls);

        // And a walk asked for but not enumerated fetches nothing at all.
        _ = StoreWalker.Walk(stores);
        Assert.Equal(2, stores.ItemCalls);
    }

    [Fact]
    public void ATakenStore_IsTheCallers_AndCannotBeTakenTwice()
    {
        FakeStores stores = new FakeStores(2);
        object? taken = null;
        foreach (StoreSlot slot in StoreWalker.Walk(stores))
        {
            if (slot.Position == 1)
            {
                taken = slot.Take();
                Assert.Null(slot.Store);
                Assert.Throws<InvalidOperationException>(() => slot.Take());
            }
        }

        Assert.Equal("store 1", Assert.IsType<FakeStore>(taken).Name);
    }

    [Fact]
    public void AStoreThatDidNotOpen_HasNothingToTake()
    {
        StoreSlot slot = StoreWalker.Walk(new FakeStores(1, failAt: 1, failWith: new COMException("x", LogonFailed))).Single();

        Assert.Throws<InvalidOperationException>(() => slot.Take());
    }

    // ============================================================== naming and decoding

    [Fact]
    public void AStoreThatWillNotOpen_IsLabelledByItsPosition_NotByAGuess()
    {
        Assert.Equal("(store 3, would not open)", StoreNaming.LabelForUnopenedStore(3));
        Assert.StartsWith(StoreNaming.UnopenedStorePrefix, StoreNaming.LabelForUnopenedStore(17), StringComparison.Ordinal);
        Assert.Throws<ArgumentOutOfRangeException>(() => StoreNaming.LabelForUnopenedStore(0));

        ComStoreDetail entry = OutlookComSession.UnopenedStoreDetail(3, "COMException 0x80040111");
        Assert.Equal("(store 3, would not open)", entry.DisplayName);
        Assert.True(entry.NameUnreadable);
        Assert.Equal(string.Empty, entry.StoreId);
        Assert.Null(entry.RootFolderEntryId);
        Assert.Equal(3, entry.ProfilePosition);
        Assert.Equal("COMException 0x80040111", entry.OpenFailure);
    }

    [Theory]
    [InlineData("COMException 0x80040111", "MAPI_E_LOGON_FAILED, 0x80040111")]
    [InlineData("COMException 0x8004011D", "MAPI_E_FAILONEPROVIDER, 0x8004011D")]
    [InlineData("COMException 0x80040115", "MAPI_E_NETWORK_ERROR, 0x80040115")]
    [InlineData("COMException 0x8004010F", "MAPI_E_NOT_FOUND, 0x8004010F")]
    public void TheStoreErrors_AreSaidInWords_WithTheirNameAndCode(string failure, string expected)
    {
        Assert.Contains(expected, StoreOpenFailures.Describe(failure), StringComparison.Ordinal);
    }

    [Fact]
    public void AnyOtherFailure_IsSaidAsItWasRecorded()
    {
        Assert.Equal("it answered COMException 0x800401E3", StoreOpenFailures.Describe("COMException 0x800401E3"));
        Assert.Equal("it answered ArgumentException", StoreOpenFailures.Describe("ArgumentException"));
        Assert.Null(ComObjects.HResultOf("ArgumentException"));
        Assert.Null(ComObjects.HResultOf("COMException 0x8004"));
        Assert.Null(ComObjects.HResultOf(null));
        Assert.Equal(LogonFailed, ComObjects.HResultOf("COMException 0x80040111"));

        // The one reader of the token: the draft tools find it inside a longer failure, so it is read there too,
        // and never from fewer than eight digits or from digits that are not hexadecimal.
        Assert.Equal(unchecked((int)0x800706BA), ComObjects.HResultOf("DraftNotStarted: COMException 0x800706BA"));
        Assert.Null(ComObjects.HResultOf("COMException 0x8004011G"));
        Assert.Null(ComObjects.HResultOf("COMException 0x 8004011"));
        Assert.Equal(LogonFailed, ComObjects.HResultOf(ComObjects.DescribeFailure(new COMException("x", LogonFailed))));
    }

    // ============================================================== whose mailbox

    [Fact]
    public void OneStoreAndOneAccountsMailbox_ThatWouldNotOpen_AreNamedAsOne()
    {
        IReadOnlyList<ComStoreDetail> stores = Listing(unopenedAt: 3);
        IReadOnlyList<ComAccountInfo> accounts = new[]
        {
            Account("alice@example.com", opened: true),
            Account("shared@example.com", opened: false),
        };

        Assert.Equal("shared@example.com", StoreOpenFailures.AccountOfUnopenedStore(stores, accounts));

        string line = Assert.Single(StoreOpenFailures.DescribeUnopened(stores, accounts));
        Assert.Contains("Store 3 (of 4) of the profile would not open", line, StringComparison.Ordinal);
        Assert.Contains("MAPI_E_LOGON_FAILED", line, StringComparison.Ordinal);
        Assert.Contains("the mailbox of the account 'shared@example.com'", line, StringComparison.Ordinal);
    }

    [Fact]
    public void TwoAccountsMailboxes_ThatWouldNotOpen_AreListed_NeverPickedBetween()
    {
        IReadOnlyList<ComStoreDetail> stores = Listing(unopenedAt: 2);
        IReadOnlyList<ComAccountInfo> accounts = new[]
        {
            Account("one@example.com", opened: false),
            Account("two@example.com", opened: false),
        };

        Assert.Null(StoreOpenFailures.AccountOfUnopenedStore(stores, accounts));
        IReadOnlyList<string> lines = StoreOpenFailures.DescribeUnopened(stores, accounts);
        Assert.Equal(2, lines.Count);
        Assert.DoesNotContain("It is the mailbox", lines[0], StringComparison.Ordinal);
        Assert.Contains("'one@example.com', 'two@example.com'", lines[1], StringComparison.Ordinal);
        Assert.Contains("does not tell which store above, if any, is whose", lines[1], StringComparison.Ordinal);
    }

    [Fact]
    public void OneStoreAndOneAccountsMailbox_ThatFailedDifferently_AreNotPaired()
    {
        // Store 3 answers MAPI_E_LOGON_FAILED; the one account whose mailbox would not open answered
        // MAPI_E_NETWORK_ERROR. Two different failures are as likely two different stores' as one's.
        IReadOnlyList<ComStoreDetail> stores = Listing(unopenedAt: 3);
        IReadOnlyList<ComAccountInfo> accounts = new[]
        {
            Account("alice@example.com", opened: true),
            new ComAccountInfo("shared@example.com", "Shared", null, null, deliveryStoreOpenFailure: "COMException 0x80040115"),
        };

        Assert.Null(StoreOpenFailures.AccountOfUnopenedStore(stores, accounts));
        IReadOnlyList<string> lines = StoreOpenFailures.DescribeUnopened(stores, accounts);
        Assert.Equal(2, lines.Count);
        Assert.DoesNotContain("It is the mailbox", lines[0], StringComparison.Ordinal);
        Assert.Contains("'shared@example.com'", lines[1], StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreThatWouldNotOpen_IsSaidToKeepOnlyItsOwnMailFromBeingOpened()
    {
        // The store that would not open may be the second entry of a mailbox whose first opened - an Exchange
        // mailbox's online entry beside its cached one - so what is lost is what only it holds, not "its mail". And
        // an unscoped search still lists what the index holds of it, so it is not "left out of every answer": what
        // holds either way is that none of it can be opened, and nothing newer than the index is found.
        string line = Assert.Single(StoreOpenFailures.DescribeUnopened(Listing(unopenedAt: 2), null));

        Assert.EndsWith(
            "Until Outlook can open it again, mail only that store holds cannot be opened, and none of it newer than the search index is found.",
            line,
            StringComparison.Ordinal);
        Assert.Equal(
            "(store 2, would not open): " + StoreOpenFailures.Describe("COMException 0x80040111"),
            StoreOpenFailures.Line("(store 2, would not open)", "COMException 0x80040111"));
    }

    [Fact]
    public void TwoStoresThatWouldNotOpen_AreNotPairedWithTheOneAccount()
    {
        List<ComStoreDetail> stores = Listing(unopenedAt: 2).ToList();
        stores.Add(OutlookComSession.UnopenedStoreDetail(5, "COMException 0x80040115"));
        IReadOnlyList<ComAccountInfo> accounts = new[] { Account("one@example.com", opened: false) };

        Assert.Null(StoreOpenFailures.AccountOfUnopenedStore(stores, accounts));
        IReadOnlyList<string> lines = StoreOpenFailures.DescribeUnopened(stores, accounts);
        Assert.Equal(3, lines.Count);
        Assert.Contains("MAPI_E_NETWORK_ERROR", lines[1], StringComparison.Ordinal);
    }

    [Fact]
    public void NoAccountsOrEveryMailboxOpened_NamesNoAccount()
    {
        IReadOnlyList<ComStoreDetail> stores = Listing(unopenedAt: 1);

        Assert.Null(StoreOpenFailures.AccountOfUnopenedStore(stores, null));
        Assert.Null(StoreOpenFailures.AccountOfUnopenedStore(stores, new[] { Account("a@example.com", opened: true) }));
        Assert.Single(StoreOpenFailures.DescribeUnopened(stores, new[] { Account("a@example.com", opened: true) }));
        Assert.Empty(StoreOpenFailures.DescribeUnopened(Listing(unopenedAt: null), null));
    }

    // ============================================================== helpers

    private static IReadOnlyList<ComStoreDetail> Listing(int? unopenedAt)
    {
        List<ComStoreDetail> stores = new List<ComStoreDetail>();
        for (int position = 1; position <= 4; position++)
        {
            stores.Add(position == unopenedAt
                ? OutlookComSession.UnopenedStoreDetail(position, "COMException 0x80040111")
                : new ComStoreDetail("store-" + position, "id-" + position, 0, true, profilePosition: position));
        }

        return stores;
    }

    private static ComAccountInfo Account(string address, bool opened)
    {
        return new ComAccountInfo(
            address, address, opened ? address : null, opened ? "id-" + address : null,
            deliveryStoreOpenFailure: opened ? null : "COMException 0x80040111");
    }

    /// <summary>A store list whose store at <c>failAt</c> throws <c>failWith</c> when it is fetched.</summary>
    private sealed class FakeStores : IStoreList
    {
        private readonly int _count;
        private readonly int? _failAt;
        private readonly Exception? _failWith;

        internal FakeStores(int count, int? failAt = null, Exception? failWith = null)
        {
            _count = count;
            _failAt = failAt;
            _failWith = failWith;
        }

        internal int ItemCalls { get; private set; }

        internal Exception? CountFailure { get; init; }

        internal int? NullAt { get; init; }

        public int Count => CountFailure != null ? throw CountFailure : _count;

        public object Item(int position)
        {
            ItemCalls++;
            if (position == _failAt)
            {
                throw _failWith!;
            }

            return position == NullAt ? null! : new FakeStore("store " + position);
        }
    }

    /// <summary>A store object: not a COM object, so the walker's release leaves it alone.</summary>
    private sealed class FakeStore
    {
        internal FakeStore(string name)
        {
            Name = name;
        }

        internal string Name { get; }
    }
}
