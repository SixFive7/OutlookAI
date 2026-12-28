using System;
using System.Collections.Generic;
using System.Threading;

using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The sweep cache was unreachable for every UNSCOPED search, and the reason was that one
/// value was doing two jobs.
/// <para>
/// THE SHAPE. <c>MailService.ResolveSweepWindows</c> gives an unscoped search a FALLBACK
/// window of <c>UtcNow - EmptyIndexSweepWindow</c> - the widest window, for the store whose
/// own frontier could not be measured - and that same value was handed to the cache as the
/// key (<c>SweepCache.TryGetUsable</c> compares it for exact equality). A wall-clock value
/// differs on every call, so no two unscoped searches ever shared a key and none of them
/// could hit: every unscoped search paid a full COM sweep, the most expensive thing on the
/// search path. Before <c>c515565</c> the key was the profile frontier and it hit.
/// </para>
/// <para>
/// IT WAS COST, NOT CORRECTNESS, AND THE FIX MUST KEEP IT THAT WAY: a frontier advance still
/// throws the entry away, and a profile whose index knows nothing still sweeps live every
/// time. What came in since an entry was made shows in the numbers of mails, and the search
/// then reads Outlook anew (<see cref="SearchAnswerOrRefusalTests"/>).
/// </para>
/// <para>
/// The two roles are now two fields, and both halves are pinned here: the cache is keyed on
/// the profile FRONTIER (stable while the index is stable, invalidated the moment it
/// ingests), while the fallback WINDOW handed to Outlook is still read off the WALL CLOCK -
/// keying that on the frontier would hand the one store whose window cannot be measured the
/// narrowest window on the profile, which is the defect the wall-clock fallback was
/// introduced to fix.
/// </para>
/// <para>
/// Driven through the real <see cref="MailService"/> over a <see cref="SearchWorld"/>.
/// </para>
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SweepCacheKeyTests
{
    /// <summary><c>MailService.SweepSafetyMargin</c>, which is private and subtracted from every window.</summary>
    private static readonly TimeSpan SafetyMargin = TimeSpan.FromMinutes(10);

    // ============================================================ the cache is reachable

    [Fact]
    public void ThreeUnscopedSearchesInsideTheTtl_PayForOneSweep_AndAnswerTheSame()
    {
        // The defect, end to end: before the fix this recorded three COM sweeps, because each call keyed on its own reading of
        // the wall clock. The searches are separated by a real clock TICK on purpose - DateTime.UtcNow moves in ~15.6 ms steps
        // on Windows, so calls close enough together could share a key by accident, and a test that passed for that reason
        // would prove nothing.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of today");
        using MailService service = world.Service();

        for (int i = 0; i < 3; i++)
        {
            SearchOutcome outcome = service.Search(Request());

            Assert.Equal(i == 0 ? (bool?)null : true, outcome.Sweep!.Cached);
            Assert.Equal(1, outcome.Sweep.FoldersSwept);
            Assert.Equal(new[] { "invoice of today" }, Subjects(outcome));
            WaitForTheWallClockToTick();
        }

        Assert.Equal(1, world.Times("sweep"));
    }

    [Fact]
    public void AnUnscopedSweep_StillServesAFollowUpSearchOfONEStore_AndOneWithAPeriod()
    {
        // Sound because every store gets the identical folder set, and because a period narrows no check of new mail: it used
        // to, and such a search paid for a sweep of its own.
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = world.Service();
        service.Search(Request());
        WaitForTheWallClockToTick();

        Assert.True(service.Search(Request(inbox.Mailbox.Id)).Sweep!.Cached);
        SearchRequest sinceYesterday = Request();
        sinceYesterday.AfterUtc = Noon.AddDays(-1);
        Assert.True(service.Search(sinceYesterday).Sweep!.Cached);
        Assert.Equal(1, world.Times("sweep"));
    }

    // ====================================================== the window is still wall clock

    [Fact]
    public void AStoreTheIndexKnows_IsReadFromItsOwnFrontier_AndAnyOtherFromTheWallClock()
    {
        // The fallback is the window for a store whose frontier could not be measured, so it is the WIDEST window on the
        // profile; keying the cache on the frontier must not drag the window along with it, or the one store that needs seven
        // days would get the profile's newest instant instead.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "the newest one", Noon.AddHours(-2));
        world.DataFile("New and empty", indexed: false).Holding(world, "Inbox", 0);
        using MailService service = world.Service();

        DateTime before = DateTime.UtcNow;
        service.Search(Request());
        DateTime after = DateTime.UtcNow;

        (DateTime since, IReadOnlyDictionary<string, DateTime>? perMailbox) = Assert.Single(world.Swept);
        Assert.InRange(
            since, before - MailService.EmptyIndexSweepWindow - SafetyMargin, after - MailService.EmptyIndexSweepWindow - SafetyMargin);
        Assert.Equal(new[] { KeyValuePair.Create(inbox.Mailbox.Name, Noon.AddHours(-2) - SafetyMargin) }, perMailbox);
    }

    // ================================================ the reuse rule is still conservative

    [Fact]
    public void AFrontierAdvance_ThrowsTheUnscopedEntryAway()
    {
        // The property that makes the key safe to reuse at all: the entry is keyed on what the index has ingested, so the
        // moment it ingests anything the entry stops matching and the next search sweeps live.
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = world.Service();

        service.Search(Request());
        world.PutIndexed(inbox, "one more", Noon);
        service.Search(Request());

        Assert.Equal(2, world.Times("sweep"));
    }

    [Fact]
    public void AProfileWithNoIndexedMailAtAll_StillSweepsLiveEveryTime()
    {
        // No frontier means nothing whose advance could invalidate an entry, so the key falls back to the wall clock and every
        // search pays a live sweep. Only a profile without any mail is answered so; any other refuses.
        SearchWorld world = new();
        world.DataFile("New and empty", indexed: false).Holding(world, "Inbox", 0);
        using MailService service = world.Service();

        for (int i = 0; i < 3; i++)
        {
            Assert.Empty(service.Search(Request()).Hits);
            WaitForTheWallClockToTick();
        }

        Assert.Equal(3, world.Times("sweep"));
    }

    // ======================================================================== fixtures

    /// <summary>
    /// Blocks until <see cref="DateTime.UtcNow"/> reports a different value. The system clock
    /// advances in ~15.6 ms steps on Windows while <c>MonotonicClock</c> (which ages the cache
    /// entry) is stopwatch-backed and always moves, so without this two searches could share a
    /// wall-clock reading and the cache-hit assertions would pass for the wrong reason.
    /// </summary>
    private static void WaitForTheWallClockToTick()
    {
        DateTime start = DateTime.UtcNow;
        while (DateTime.UtcNow == start)
        {
            Thread.Sleep(1);
        }
    }
}
