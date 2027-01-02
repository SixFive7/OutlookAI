// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The look at each item of a run by its EntryID after the sweep (<see cref="LiveOutlookTestMailer.SweepLedgerChunk"/>), over a
/// made-up mailbox. An item is gone only when Outlook says that it has none with that id. Any other answer proves nothing, and
/// the run fails.
/// </summary>
public sealed class LedgerItemLookupTests
{
    private const string Hub = "hub@example.test";
    private const string Marker = "oair20261228090000";
    private const string Tagged = LiveOutlookTestMailer.SubjectTag + " " + Marker;

    private readonly StandInStore _store = new(Hub);

    private LedgerSweepTally Sweep(params string[] ids)
    {
        LedgerSweepTally tally = new(Hub, mayDelete: true, LedgerSweepTally.AfterTheFolders);
        LedgerEntry[] entries = ids.Select(id => new LedgerEntry(Hub, id, new[] { Marker }, "a test")).ToArray();
        LiveOutlookTestMailer.SweepLedgerChunk(_store.Session, _store, entries, mayDelete: true, _ => true, tally);
        return tally;
    }

    [Fact]
    public void AnIdTheStoreSaysItDoesNotHave_IsGone()
    {
        LedgerSweepTally tally = Sweep(_store.NextId());

        Assert.Equal((1, 0, 0), (tally.LookedUp, tally.Found, tally.NotKnown));
        Assert.Null(tally.Refusal());
    }

    [Fact]
    public void AnItemThatOutlookNeitherOpensNorDenies_IsNotGone_AndTheRunFails()
    {
        string id = _store.Inbox.Put(Tagged, "IPM.Note").EntryID;
        _store.Session.Breaks = true;

        LedgerSweepTally tally = Sweep(id);

        Assert.Equal((1, 0, 1), (tally.LookedUp, tally.Found, tally.NotKnown));
        Assert.Contains("NOT KNOWN", tally.Line(), StringComparison.Ordinal);
        Assert.Contains("0x80004005", tally.Line(), StringComparison.Ordinal);
        Assert.NotNull(tally.Refusal());
    }

    [Fact]
    public void AnItemThatIsThere_IsDeletedForGood_AndOneWithoutTheTagStays()
    {
        StandInItem own = _store.Inbox.Put(Tagged, "IPM.Note");
        StandInItem theirs = _store.Inbox.Put("Lunch", "IPM.Note");

        LedgerSweepTally tally = Sweep(own.EntryID, theirs.EntryID);

        Assert.Equal((2, 1, 1, 1), (tally.Found, tally.Removed, tally.Refused, tally.Still));
        Assert.Null(own.Folder);
        Assert.Same(_store.Inbox, theirs.Folder);
    }
}
