using System;
using System.Collections.Generic;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How far back a search over everything reads new mail from Outlook. Each store goes by its own newest indexed mail, less a
/// margin. A store the index has never heard of gets the widest window, read off the wall clock: by the newest mail of the
/// profile, the one store whose window cannot be measured would get the narrowest one of all.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SweepWindowTests
{
    /// <summary><c>MailService.SweepSafetyMargin</c>, which is private and subtracted from every window.</summary>
    private static readonly TimeSpan SafetyMargin = TimeSpan.FromMinutes(10);

    [Fact]
    public void AStoreTheIndexDoesNotKnow_IsReadBackFromTheWallClock_AndTheOtherFromItsNewestIndexedMail()
    {
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        world.DataFile("Archive", indexed: false).Holding(world, "Inbox", 1);
        using MailService service = world.Service();

        // The mail is read before the search looks whether it can answer, which it cannot with a mailbox the index does not hold.
        DateTime before = DateTime.UtcNow;
        Assert.Equal("notInTheIndex", SearchWorld.Refused(service).Refusal.Reason);
        DateTime after = DateTime.UtcNow;

        (string? onlyStore, DateTime since, IReadOnlyDictionary<string, DateTime>? perStore) = Assert.Single(world.Swept);
        Assert.Null(onlyStore);
        Assert.InRange(
            since,
            before - MailService.EmptyIndexSweepWindow - SafetyMargin,
            after - MailService.EmptyIndexSweepWindow - SafetyMargin);
        KeyValuePair<string, DateTime> own = Assert.Single(perStore!);
        Assert.Equal((inbox.Mailbox.StoreEntryId, SearchWorld.Noon.AddDays(-1) - SafetyMargin), (own.Key, own.Value));
    }
}
