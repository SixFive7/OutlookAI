// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Naming a folder's missing mails: pairing Outlook's own rows with the index's.</summary>
public sealed class MissingMailsTests
{
    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    private static ComFolderRow Mail(string id, string? subject, long? size, DateTime? received, DateTime? modified = null)
        => new(id, subject, "IPM.Note", size, received, modified);

    private static IndexFolderRow Entry(string? subject, long? size, DateTime? received, DateTime? modified = null) => new(subject, size, received, modified);

    private static string[] Ids(IEnumerable<ComFolderRow> mails) => mails.Select(m => m.EntryId).ToArray();

    [Fact]
    public void AMailWithoutAnEntry_IsNamed_AndTheOthersAreNot()
    {
        MissingMailsResult found = MissingMails.Pair(
            new[] { Mail("a", "Offer", 100, Noon), Mail("b", "Offer", 200, Noon), Mail("c", "Minutes", 100, Noon.AddDays(1)) },
            new[] { Entry("Offer", 100, Noon), Entry("Minutes", 100, Noon.AddDays(1)) });
        Assert.Equal(new[] { "b" }, Ids(found.Missing));
        Assert.Empty(found.IndexedAsItWas);
        Assert.Equal(0, found.Leftovers);
    }

    [Fact]
    public void ALeftoverDoesNotHideAMissingMail()
    {
        // One mail missing and one entry left over: the counts are equal, and the names are not.
        MissingMailsResult found = MissingMails.Pair(
            new[] { Mail("a", "Offer", 100, Noon), Mail("b", "Damaged", 300, Noon) },
            new[] { Entry("Offer", 100, Noon), Entry("Deleted long ago", 50, Noon) });
        Assert.Equal(new[] { "b" }, Ids(found.Missing));
        Assert.Equal(1, found.Leftovers);
    }

    [Fact]
    public void TwoEqualMails_NeedTwoEntries_AndTheLastChangeSaysWhichOneIsMissing()
    {
        ComFolderRow first = Mail("a", "Report", 100, Noon, Noon.AddHours(1)), second = Mail("b", "Report", 100, Noon, Noon.AddHours(2));
        Assert.Single(MissingMails.Pair(new[] { first, second }, new[] { Entry("Report", 100, Noon) }).Missing);
        Assert.Empty(MissingMails.Pair(new[] { first, second }, new[] { Entry("Report", 100, Noon), Entry("Report", 100, Noon) }).Missing);

        // One entry for the two: it is the second mail's by its last change, so the first is the missing one.
        Assert.Equal(new[] { "a" }, Ids(MissingMails.Pair(new[] { first, second }, new[] { Entry("Report", 100, Noon, Noon.AddHours(2)) }).Missing));
    }

    /// <summary>An entry with the address it is known by.</summary>
    private static IndexFolderRow At(string url, string subject, DateTime? received = null) => new(subject, 100, received ?? Noon, Noon, url);

    [Fact]
    public void WhatChangedWhileAFolderWasRead_IsNeitherMissingNorLeftOver()
    {
        ComFolderRow[] read = { Mail("a", "Stays", 100, Noon, Noon), Mail("b", "Went after it was read", 100, Noon, Noon), Mail("c", "Damaged", 100, Noon, Noon) };
        IndexFolderRow stays = At("1", "Stays"), old = At("2", "Deleted long ago");
        MissingMailsResult found = MissingMails.Pair(
            read,
            new[] { stays, old, At("3", "Went after it was read"), At("4", "Went before it was read") },
            _ => new[] { old, stays, At("5", "Came after it was read") });
        Assert.Equal(new[] { "c" }, Ids(found.Missing));
        Assert.Equal(new[] { "2" }, found.LeftoverEntries.Select(e => e.ItemUrl));
    }

    [Fact]
    public void OfEntriesThatAreAlike_TheSameOneIsLeftOver_InWhateverOrderTheIndexGivesThem()
    {
        IndexFolderRow first = At("1", "Offer"), second = At("2", "Offer");
        MissingMailsResult found = MissingMails.Pair(new[] { Mail("a", "Offer", 100, Noon, Noon) }, new[] { first, second }, _ => new[] { second, first });
        Assert.Empty(found.Missing);
        Assert.Single(found.LeftoverEntries);
    }

    [Fact]
    public void WhereEveryMailHasItsEntry_TheIndexIsNotAskedAgain()
    {
        MissingMailsResult found = MissingMails.Pair(
            new[] { Mail("a", "Offer", 100, Noon, Noon) }, new[] { At("1", "Offer") }, _ => throw new InvalidOperationException("asked again"));
        Assert.Equal((0, 0, 1), (found.Missing.Count, found.Leftovers, found.Entries.Count));
    }

    [Fact]
    public void TheIndexIsAskedAgain_OnlyAboutTheTimesThatAreOpen()
    {
        Arrivals? asked = null;
        MissingMails.Pair(
            new[] { Mail("a", "Damaged", 100, Noon), Mail("b", "Two seconds later", 100, Noon.AddSeconds(2)), Mail("c", "Three more", 100, Noon.AddSeconds(5)) },
            new[] { At("2", "Two seconds later", Noon.AddSeconds(2)), At("3", "Three more", Noon.AddSeconds(5)) },
            around =>
            {
                asked = around;
                return Array.Empty<IndexFolderRow>();
            });
        Assert.Equal((Noon.AddSeconds(-1), Noon.AddSeconds(4)), (Assert.Single(asked!.Periods).FromUtc, asked.Periods[0].BeforeUtc));
        Assert.False(asked.Undated);
    }

    /// <summary>
    /// The index is asked a second time only about the few times that are still open, and that has to find the same
    /// missing mails and the same left-over entries as its whole list would. The folders are made up with few subjects
    /// and few seconds, so that mails are alike, stand side by side and take each other's entries, while the index
    /// takes in, drops and reads again between the two questions.
    /// </summary>
    [Fact]
    [SuppressMessage("Security", "CA5394:Do not use insecure randomness", Justification = "The numbers make up folders to compare two ways with, the same ones in every run.")]
    public void AskingAgainOnlyAboutWhatIsOpen_FindsWhatTheWholeListFinds()
    {
        int differences = 0, narrower = 0;
        for (int seed = 0; seed < 4_000; seed++)
        {
            Random random = new(seed);
            int seconds = random.Next(5, 400);
            DateTime? Time() => random.Next(12) == 0 ? null : Noon.AddMilliseconds(random.Next(seconds * 1_000));
            string Subject() => "Subject " + random.Next(3);
            List<ComFolderRow> mails = Enumerable.Range(0, random.Next(1, 60)).Select(i => Mail("m" + i, Subject(), random.Next(3), Time(), Noon.AddDays(random.Next(3)))).ToList();
            int urls = 0;
            IndexFolderRow Of(ComFolderRow mail) => new(
                mail.Subject, random.Next(8) == 0 ? 99 : mail.Size, mail.ReceivedUtc?.AddMilliseconds(random.Next(-900, 900)), mail.ModifiedUtc, "u" + (++urls).ToString("D4"));
            IndexFolderRow Another() => new(Subject(), random.Next(3), Time(), Noon.AddDays(random.Next(3)), "u" + (++urls).ToString("D4"));
            List<IndexFolderRow> before = mails.Where(_ => random.Next(10) > 0).Select(Of).Concat(Enumerable.Range(0, random.Next(4)).Select(_ => Another())).ToList();
            List<IndexFolderRow> after = before.Where(_ => random.Next(20) > 0).Concat(mails.Where(_ => random.Next(20) == 0).Select(Of))
                .Concat(Enumerable.Range(0, random.Next(3)).Select(_ => Another())).OrderBy(_ => random.Next()).ToList();

            MissingMailsResult first = MissingMails.Pair(mails, InOrder(before)), last = MissingMails.Pair(mails, InOrder(after));
            string whole = string.Join(' ', last.Missing.Intersect(first.Missing).Select(m => m.EntryId)) + "|"
                + string.Join(' ', last.LeftoverEntries.Select(e => e.ItemUrl).Intersect(first.LeftoverEntries.Select(e => e.ItemUrl)));
            MissingMailsResult open = MissingMails.Pair(mails, before, around =>
            {
                List<IndexFolderRow> some = after.Where(e => around.Cover(e.ReceivedUtc)).ToList();
                narrower += some.Count < after.Count ? 1 : 0;
                return some;
            });
            differences += whole == string.Join(' ', open.Missing.Select(m => m.EntryId)) + "|" + string.Join(' ', open.LeftoverEntries.Select(e => e.ItemUrl)) ? 0 : 1;
        }

        Assert.Equal(0, differences);
        Assert.True(narrower > 1_000, $"only {narrower} of the folders were asked about in part");
    }

    private static List<IndexFolderRow> InOrder(IEnumerable<IndexFolderRow> index) => index.OrderBy(e => e.ItemUrl, StringComparer.Ordinal).ToList();

    [Theory]
    [InlineData(0.4)]
    [InlineData(-0.4)]
    [InlineData(0.9)]
    public void AFractionOfASecond_DoesNotPartAMailFromItsEntry(double seconds)
    {
        Assert.Empty(MissingMails.Pair(new[] { Mail("a", "Offer", 100, Noon) }, new[] { Entry("Offer", 100, Noon.AddSeconds(seconds)) }).Missing);
    }

    [Fact]
    public void AnotherArrivalTime_IsAnotherMail()
    {
        Assert.Single(MissingMails.Pair(new[] { Mail("a", "Offer", 100, Noon) }, new[] { Entry("Offer", 100, Noon.AddMinutes(1)) }).Missing);
        Assert.Single(MissingMails.Pair(new[] { Mail("a", "Offer", 100, null) }, new[] { Entry("Offer", 100, Noon) }).Missing);
        Assert.Empty(MissingMails.Pair(new[] { Mail("a", "Draft", 100, null) }, new[] { Entry("Draft", 100, null) }).Missing);
    }

    [Fact]
    public void AMailChangedSinceItWasIndexed_IsSaidToBeIndexedAsItWas()
    {
        MissingMailsResult found = MissingMails.Pair(new[] { Mail("a", "Offer", 150, Noon) }, new[] { Entry("Offer", 100, Noon) });
        Assert.Empty(found.Missing);
        Assert.Equal(new[] { "a" }, Ids(found.IndexedAsItWas));
        Assert.Equal(0, found.Leftovers);
    }

    /// <summary>The mails held as they are, with the addresses of their entries. The entries' addresses are 0, 1, 2 in their order.</summary>
    private static (string, string)[] Unchanged(ComFolderRow[] mails, params (string Subject, long Size, DateTime? Changed)[] entries) => MissingMails
        .Unchanged(mails, entries.Select((e, i) => new IndexFolderRow(e.Subject, e.Size, null, e.Changed, i.ToString())).ToList())
        .Select(held => (held.Key, held.Value)).OrderBy(held => held.Key).ToArray();

    [Fact]
    public void AMailTheIndexHoldsAsItIs_HasTheSameSubjectSizeAndLastChange()
    {
        ComFolderRow[] draft = { Mail("a", "Offer", 100, null, Noon) };
        Assert.Equal(new[] { ("a", "1") }, Unchanged(draft, ("Minutes", 100, Noon), ("Offer", 100, Noon)));
        Assert.Equal(new[] { ("a", "0") }, Unchanged(draft, ("Offer", 100, Noon.AddSeconds(-0.4))));
        Assert.Empty(Unchanged(draft, ("Offer", 100, Noon.AddSeconds(-2)), ("Offer", 101, Noon), ("Offers", 100, Noon), ("Offer", 100, null)));
        Assert.Empty(Unchanged(new[] { Mail("a", "Offer", 100, null, null) }, ("Offer", 100, Noon), ("Offer", 100, null)));
    }

    [Fact]
    public void OfMailsThatAreAlike_NoneCountsAsHeld_UnlessAllOfThemAre()
    {
        ComFolderRow[] two = { Mail("a", "Offer", 100, null, Noon), Mail("b", "Offer", 100, null, Noon) };
        Assert.Empty(Unchanged(two, ("Offer", 100, Noon)));
        Assert.Equal(new[] { ("a", "0"), ("b", "1") }, Unchanged(two, ("Offer", 100, Noon), ("Offer", 100, Noon)));

        // One entry too many is of a mail that is gone, and which of the three that is cannot be told either.
        Assert.Empty(Unchanged(two, ("Offer", 100, Noon), ("Offer", 100, Noon), ("Offer", 100, Noon)));
    }

    [Fact]
    public void ALongSubject_PairsThoughOutlookCutsItOff_AndAnEmptyOnePairsWithNone()
    {
        string subject = new('x', 400);
        Assert.Empty(MissingMails.Pair(
            new[] { Mail("a", subject.Substring(0, OutlookComSession.TableTextLimit), 100, Noon), Mail("b", string.Empty, 1, Noon) },
            new[] { Entry(subject, 100, Noon), Entry(null, 1, Noon) }).Missing);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void APageOfTheFolderTable_IsReadInUtc_AndAMissingValueStaysEmpty()
    {
        // As Outlook hands it over: rows by columns, a date by its MAPI tag in UTC without saying so.
        object?[,] page =
        {
            { "AA01", "Offer", "IPM.Note", 2048, new DateTime(2026, 7, 1, 12, 0, 0, DateTimeKind.Unspecified), new DateTime(2026, 7, 2, 0, 0, 0, DateTimeKind.Unspecified) },
            { "AA02", null, "IPM.Note", null, null, null },
        };

        List<ComFolderRow> rows = OutlookComSession.FolderRowsOf(page);

        Assert.Equal(new[] { "AA01", "AA02" }, Ids(rows));
        Assert.Equal((2048L, Noon), (rows[0].Size!.Value, rows[0].ReceivedUtc!.Value));
        Assert.Equal(DateTimeKind.Utc, rows[0].ReceivedUtc!.Value.Kind);
        Assert.Equal((null, null, null, null), (rows[1].Subject, rows[1].Size, rows[1].ReceivedUtc, rows[1].ModifiedUtc));
    }
}
