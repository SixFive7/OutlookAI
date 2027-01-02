// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How far back a search over everything reads new mail from Outlook. Each store goes by the newest mail at its own
/// place in the index, less a margin. A store without a place there gets the widest window, counted from now: by the
/// newest mail of the profile, the one store about which the index says nothing would get the narrowest window.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SweepWindowTests
{
    /// <summary><c>MailService.SweepSafetyMargin</c>, which is private and taken off every window.</summary>
    private static readonly TimeSpan SafetyMargin = TimeSpan.FromMinutes(10);

    [Fact]
    public void AStoreWithoutAPlaceInTheIndex_IsReadBackFromTheWallClock_AndTheOtherFromItsNewestIndexedMail()
    {
        // A place that only has the other store's name belongs to another store, and its newest mail says nothing about
        // this one.
        SearchWorld world = new();
        SearchWorld.Mailbox alice = world.DataFile("alice@example.com"), archive = world.DataFile("Archive", indexed: false);
        world.PutIndexed(alice.Holding(world, "Inbox", 3), "the newest here", SearchWorld.Noon.AddHours(-1));
        archive.Holding(world, "Inbox", 1);
        world.PutIndexed(world.OldCopy(archive, "abc1").Holding(world, "Inbox", 3), "the newest there", SearchWorld.Noon);
        using MailService service = world.Service();

        // The mail is read before the search finds that it cannot answer for the mailbox without a place.
        DateTime before = DateTime.UtcNow;
        Assert.Equal("indexedAtAnotherPlace", SearchWorld.Refused(service).Refusal.Reason);
        DateTime after = DateTime.UtcNow;

        (string? onlyStore, DateTime since, IReadOnlyDictionary<string, DateTime>? perStore) = Assert.Single(world.Swept);
        Assert.Null(onlyStore);
        Assert.InRange(
            since,
            before - MailService.EmptyIndexSweepWindow - SafetyMargin,
            after - MailService.EmptyIndexSweepWindow - SafetyMargin);
        KeyValuePair<string, DateTime> only = Assert.Single(perStore!);
        Assert.Equal((alice.StoreEntryId, SearchWorld.Noon.AddHours(-1) - SafetyMargin), (only.Key, only.Value));
    }

    /// <summary>
    /// The index has a shared mailbox below the account that opened it. Read seven days back, every search over everything would
    /// open hundreds of mails of a busy one. With the newest mail of the older place, where two accounts opened it, neither hides
    /// what the other lacks.
    /// </summary>
    [Theory]
    [InlineData(false, -1)]
    [InlineData(true, -3)]
    public void ASharedMailbox_IsReadFromItsOwnNewestIndexedMailOn(bool openedByTwo, int hours)
    {
        SearchWorld world = new();
        SearchWorld.Mailbox alice = world.Account("alice@example.com", "AA10", "1a2b"), bob = world.Account("bob@example.com", "AA11", "1a2c");
        world.PutIndexed(alice.Holding(world, "Inbox", 1), "the newest of the account", SearchWorld.Noon);
        bob.Holding(world, "Inbox", 1);
        SearchWorld.Mailbox sales = world.Shared("Sales", "AA20", alice);
        world.PutIndexed(sales.Holding(world, "Inbox", 2), "the newest of the shared one", SearchWorld.Noon.AddHours(-1));
        if (openedByTwo)
        {
            world.PutIndexed(world.AlsoBelow(bob, sales).Holding(world, "Inbox", 0), "the newest there", SearchWorld.Noon.AddHours(-3));
        }

        using MailService service = world.Service();

        // The mail is read before the search says whether it can answer, which it cannot where the two places hold different mail.
        Record.Exception(() => service.Search(SearchWorld.Request()));
        Assert.Equal(SearchWorld.Noon.AddHours(hours) - SafetyMargin, world.Swept[0].PerStore!["AA20"]);
    }
}
