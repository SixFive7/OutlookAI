// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The list of mailboxes left out of searches, which every mail server and OutlookAI Settings read and write: what is kept of
/// a mailbox, that only one hears that it took it back when several do so at the same moment, and that nothing that stands
/// there can stop a search. Over a registry in memory; WindowsRegistryTests holds what the real one does with two deletes.
/// </summary>
public sealed class LeftOutMailboxesTests
{
    private static readonly DateTime Since = new(2026, 6, 28, 22, 30, 0, DateTimeKind.Utc);
    private static readonly string Id = Convert.ToHexString(TestFolders.PstStoreEntryId(@"C:\Data\Archive.pst"));

    private static LeftOutMailbox Mark(string? id = null, string name = "Archive") => new()
    {
        StoreEntryId = id ?? Id, Name = name, Reason = "notInTheIndex", SinceUtc = Since,
    };

    private const string List = AddInServerContract.LeftOutKeyPath;

    private static string[] OnlyMark(FakeRegistry registry) => (string[])registry.Get(List, Assert.Single(registry.ValueNames(List)))!;

    [Fact]
    public void WhatIsKeptOfAMailbox_ComesBackAsItWas()
    {
        FakeRegistry registry = new();
        LeftOutMailbox given = Mark(Id.ToLowerInvariant(), "Archive = \"old\" & more");
        new LeftOutMailboxesRegistry(registry).LeaveOut(given);

        // Another process reads the same list.
        LeftOutMailbox read = Assert.Single(new LeftOutMailboxesRegistry(registry).Read());
        Assert.Equal((Id, given.Name, given.Reason), (read.StoreEntryId, read.Name, read.Reason));
        Assert.Equal((Since, DateTimeKind.Utc), (read.SinceUtc, read.SinceUtc.Kind));

        // One value per mailbox, named by the store id.
        Assert.Equal(Id, Assert.Single(registry.ValueNames(List)));
    }

    private static IReadOnlyList<LeftOutMailbox> ReadOne(LeftOutMailbox mailbox)
    {
        LeftOutMailboxesRegistry list = new(new FakeRegistry());
        list.LeaveOut(mailbox);
        return list.Read();
    }

    [Fact]
    public void AMailboxOutlookDoesNotOpen_IsKeptByItsPlaceAndItsError()
    {
        string id = UnopenedMailbox.IdOf(3, unchecked((int)0x80040111));
        Assert.Equal(("UNOPENED:3:80040111", 3), (id, UnopenedMailbox.PlaceOf(id)));
        Assert.Equal("UNOPENED:12:00000000", UnopenedMailbox.IdOf(12, null));
        LeftOutMailbox read = Assert.Single(ReadOne(Mark(id, UnopenedMailbox.NameOf(3))));
        Assert.Equal((id, "a mailbox that Outlook does not open (3 in its list)"), (read.StoreEntryId, read.Name));
        Assert.True(UnopenedMailbox.IsName(read.Name));

        foreach (string other in new[] { Id, "UNOPENED:0:80040111", "UNOPENED:-1:80040111", "UNOPENED:3", "UNOPENED:3:4", "UNOPENED:3:8004011G", "UNOPENED:3:80040111:1" })
        {
            Assert.Null(UnopenedMailbox.PlaceOf(other));
        }

        Assert.Throws<ArgumentException>(() => ReadOne(Mark("UNOPENED:0:80040111")));
    }

    [Fact]
    public void ANulInAName_CutsNothingOff()
    {
        // Windows ends each line of such a value at a NUL.
        FakeRegistry registry = new();
        new LeftOutMailboxesRegistry(registry).LeaveOut(Mark(name: "Arch\0ive"));
        Assert.All(OnlyMark(registry), line => Assert.DoesNotContain('\0', line));
        Assert.Equal("Arch ive", Assert.Single(new LeftOutMailboxesRegistry(registry).Read()).Name);
    }

    [Fact]
    public void OneLeftOutAgain_KeepsItsDate_AndTakesTheRestAsItIsNow()
    {
        LeftOutMailboxesRegistry list = new(new FakeRegistry());
        list.LeaveOut(Mark());
        list.LeaveOut(new LeftOutMailbox { StoreEntryId = Id.ToLowerInvariant(), Name = "Archive 2026", Reason = "notOpened", SinceUtc = Since.AddDays(5) });

        LeftOutMailbox read = Assert.Single(list.Read());
        Assert.Equal(("Archive 2026", "notOpened", Since), (read.Name, read.Reason, read.SinceUtc));
    }

    [Fact]
    public void OfTwoThatTakeOneBackAtTheSameMoment_OneHearsThatItDid()
    {
        FakeRegistry registry = new();
        LeftOutMailboxesRegistry one = new(registry), other = new(registry);
        one.LeaveOut(Mark());
        one.LeaveOut(Mark("BB20", "Projects"));

        // The other one comes in between: after this one set out to take the mark away, and before it does.
        bool otherTookIt = false;
        registry.BeforeWrite = () =>
        {
            registry.BeforeWrite = null;
            otherTookIt = other.TakeBack(Id);
        };
        bool tookIt = one.TakeBack(Id);
        Assert.Equal((true, false), (otherTookIt, tookIt));

        // By whatever case the id came in, and the other mailbox stays out.
        Assert.Equal("Projects", Assert.Single(one.Read()).Name);
        Assert.True(one.TakeBack("bb20"));
        Assert.Empty(one.Read());
        Assert.False(one.TakeBack("bb20"));
    }

    [Fact]
    public void ManyAtOnce_StillGiveOne()
    {
        FakeRegistry registry = new();
        new LeftOutMailboxesRegistry(registry).LeaveOut(Mark());
        using Barrier together = new(8);
        int took = 0;
        Thread[] servers = Enumerable.Range(0, 8).Select(_ => new Thread(() =>
        {
            LeftOutMailboxesRegistry list = new(registry);
            together.SignalAndWait();
            if (list.TakeBack(Id))
            {
                Interlocked.Increment(ref took);
            }
        })).ToArray();
        Array.ForEach(servers, s => s.Start());
        Array.ForEach(servers, s => s.Join());
        Assert.Equal(1, took);
    }

    [Fact]
    public void WhatDoesNotReadAsAMark_IsSkipped_AndTheOthersAreRead()
    {
        FakeRegistry registry = new();
        LeftOutMailboxesRegistry list = new(registry);
        list.LeaveOut(Mark(name: "Archive"));
        string[] whole = OnlyMark(registry);
        registry.Set(List, "not a store id", whole);
        registry.Set(List, string.Empty, whole);
        registry.Set(List, "CC01", Array.Empty<string>());
        registry.Set(List, "CC02", new[] { "one line of something else" });
        for (int missing = 0; missing < whole.Length; missing++)
        {
            registry.Set(List, "DD0" + missing, whole.Where((_, i) => i != missing).ToArray());
        }

        registry.Set(List, "EE01", whole.Select(l => l.StartsWith(AddInServerContract.LeftOutSinceField, StringComparison.Ordinal) ? "SinceUtc=last Tuesday" : l).ToArray());
        registry.Set(List, "EE02", whole.Select(l => l.StartsWith(AddInServerContract.LeftOutNameField, StringComparison.Ordinal) ? "Name=" : l).ToArray());
        Assert.Equal("Archive", Assert.Single(list.Read()).Name);

        // A mark somebody spoiled can still be taken away.
        Assert.True(list.TakeBack("EE01"));
    }

    [Fact]
    public void WhereWindowsRefuses_LeavingOutSaysSo_AndTakingBackIsNotClaimed()
    {
        FakeRegistry registry = new();
        LeftOutMailboxesRegistry list = new(registry);
        list.LeaveOut(Mark());
        registry.RefusesWrite = (_, _) => new UnauthorizedAccessException("Access is denied.");

        Assert.Throws<UnauthorizedAccessException>(() => list.LeaveOut(Mark("BB20")));
        Assert.False(list.TakeBack(Id));
        Assert.False(list.TakeBackNow(Id));
        Assert.Single(list.Read());
    }

    [Fact]
    public void APersonWhoTakesOneBack_IsToldYes_AlsoWhenASearchWasFirst()
    {
        FakeRegistry registry = new();
        LeftOutMailboxesRegistry list = new(registry);
        list.LeaveOut(Mark());
        registry.BeforeWrite = () => registry.Unset(List, Id);
        Assert.True(list.TakeBackNow(Id));

        registry.BeforeWrite = null;
        list.LeaveOut(Mark());
        Assert.True(list.TakeBackNow(Id.ToLowerInvariant()));
        Assert.Empty(list.Read());
    }

    [Theory]
    [InlineData("")]
    [InlineData("not hex")]
    [InlineData("ABC")]
    public void OnlyAStoreIdIsTakenForOne(string id)
    {
        FakeRegistry registry = new();
        LeftOutMailboxesRegistry list = new(registry);
        Assert.Throws<ArgumentException>(() => list.LeaveOut(Mark(id)));
        registry.Set(List, id, new[] { "Name=x" });
        Assert.False(list.TakeBack(id));
        Assert.Single(registry.ValueNames(List));
    }

    [Fact]
    public void TheListIsInOrderOfName()
    {
        LeftOutMailboxesRegistry list = new(new FakeRegistry());
        foreach ((string id, string name) in new[] { ("AA01", "projects"), ("AA02", "Archive"), ("AA03", "Sales") })
        {
            list.LeaveOut(Mark(id, name));
        }

        Assert.Equal(new[] { "Archive", "projects", "Sales" }, list.Read().Select(m => m.Name));
        Assert.Equal("Sales", list.Read().Of("aa03")!.Name);
        Assert.Null(list.Read().Of("AA04"));
    }

    // ================================================================ what a person reads

    [Fact]
    public void ALineInSettings_HasTheName_WhyInWords_AndTheDayOfThePersonsOwnZone()
    {
        // 22:30 in UTC is the next morning in this zone.
        CultureInfo dutch = CultureInfo.GetCultureInfo("nl-NL"), american = CultureInfo.GetCultureInfo("en-US");
        string day = new DateTime(2026, 6, 29).ToString("d", dutch);
        Assert.Equal(
            "Archive: the index lacks most or all of its mail. Left out since " + day + ".", LeftOutTexts.Line(Mark(), ComDateValueTests.OddFixedZone, dutch));
        Assert.EndsWith(" since 6/29/2026.", LeftOutTexts.Line(Mark(), ComDateValueTests.OddFixedZone, american), StringComparison.Ordinal);
        Assert.EndsWith(" since 6/28/2026.", LeftOutTexts.Line(Mark(), TimeZoneInfo.Utc, american), StringComparison.Ordinal);

        // However the date came in, it is UTC.
        LeftOutMailbox unspecified = Mark();
        unspecified.SinceUtc = DateTime.SpecifyKind(Since, DateTimeKind.Unspecified);
        Assert.Equal(LeftOutTexts.Line(Mark(), ComDateValueTests.OddFixedZone, dutch), LeftOutTexts.Line(unspecified, ComDateValueTests.OddFixedZone, dutch));
    }
}
