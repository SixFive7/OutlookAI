using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The exhaustive scan's date rung at whole seconds (Q229 (a), decided on the maintainer's behalf 2026-11-30): a page hands over
/// the second of the last mail it returned, the next page admits that whole second, and every mail already returned
/// within it is carried forward, so none comes twice and none is skipped. The two bugs it ends were seen on the Exchange
/// test machine on 2026-11-18 (stream K2): the skip - a cursor at 10:59:35.865 became a bound of 10:59:35.000, so the
/// third of five mails was never returned - and the loop - five Sent Items copies filed at one whole minute, pages of
/// two, and each page suppressing only the last page's share, so the chain went round between the same four for good.
/// The paging below is the scan's own row loop in miniature: the restriction, the tie set as the suppression, and the
/// cursor - every one of them the production code's.
/// </summary>
public sealed class ScanDateCursorTests
{
    private static readonly DateTime Minute = new DateTime(2026, 11, 18, 10, 59, 0, DateTimeKind.Utc);

    [Fact]
    public void ACursorHandsOverItsWholeSecond_AndTheNextPageAdmitsAllOfIt()
    {
        ScanDateCursor cursor = new ScanDateCursor(10);
        cursor.Admit("INBOX4", Minute.AddMilliseconds(35_887));
        cursor.Admit("INBOX5", Minute.AddMilliseconds(35_865));

        Assert.Equal(Minute.AddSeconds(35), cursor.SecondUtc);
        Assert.Equal(new[] { "INBOX4", "INBOX5" }, cursor.ReturnedInSecond);

        // The skip: the next page has to admit the third mail, received in the same second before the cursor's mail.
        DateTime bound = ScanDateCursor.BoundBefore(Minute.AddMilliseconds(35_865));
        Assert.Equal(Minute.AddSeconds(36), bound);
        Assert.True(Minute.AddMilliseconds(35_400) < bound);
        Assert.False(Minute.AddSeconds(36) < bound);

        // The restriction ExhaustiveDaslFilter writes from it is pinned in ResumableScanTests, which reads the machine's
        // zone through the literal's formatter; nothing here does.
    }

    [Fact]
    public void TheMailOfOneSecond_IsCarriedAcrossPages_UntilTheCursorLeavesIt()
    {
        // The loop: a page resumed in the second where the last page stood carries the last pages' share with its own.
        ScanDateCursor cursor = ScanDateCursor.Resume(Minute, new[] { "SENT1", "SENT2" }, cap: 10);
        cursor.Admit("SENT3", Minute);
        cursor.Admit("SENT4", Minute.AddMilliseconds(400));

        Assert.Equal(Minute, cursor.SecondUtc);
        Assert.Equal(new[] { "SENT1", "SENT2", "SENT3", "SENT4" }, cursor.ReturnedInSecond);

        // An earlier second moves the cursor there, and its share starts anew: the next bound lies below the old second.
        cursor.Admit("OLDER", Minute.AddMilliseconds(-300));
        Assert.Equal(Minute.AddSeconds(-1), cursor.SecondUtc);
        Assert.Equal(new[] { "OLDER" }, cursor.ReturnedInSecond);
    }

    [Fact]
    public void PagingThroughTheMailOfTheExchangeRun_ReturnsEachOnce_AndEnds()
    {
        // The ten mails of 2026-11-18: five in the Inbox - the third's time inferred, between the second and the fourth
        // - and their five copies in Sent Items, every one filed at the whole minute.
        (string Key, DateTime Utc)[] folder =
        {
            ("INBOX1", Minute.AddMilliseconds(34_870)),
            ("INBOX2", Minute.AddMilliseconds(34_916)),
            ("INBOX3", Minute.AddMilliseconds(35_400)),
            ("INBOX4", Minute.AddMilliseconds(35_887)),
            ("INBOX5", Minute.AddMilliseconds(35_865)),
            ("SENT1", Minute), ("SENT2", Minute), ("SENT3", Minute), ("SENT4", Minute), ("SENT5", Minute),
        };

        foreach (int top in new[] { 1, 2, 3, 10 })
        {
            List<List<string>> pages = PageThrough(folder, top);
            AssertEachOnce(folder, pages, "top " + top);
        }
    }

    [Theory]
    [InlineData(23, 2)]
    [InlineData(23, 5)]
    [InlineData(7, 7)]
    [InlineData(7, 3)]
    public void ASecondSharedByMoreMailThanAPageHolds_IsReadToItsEnd_InAnyOrderOutlookGivesIt(int shared, int top)
    {
        // Mail filed in bulk at one instant, newer and older mail around it; Outlook owes no order among equal times, so
        // each page below is handed them in a different one.
        List<(string Key, DateTime Utc)> folder = new()
        {
            ("NEWER1", Minute.AddSeconds(3).AddMilliseconds(250)),
            ("NEWER2", Minute.AddSeconds(2).AddMilliseconds(999)),
        };
        for (int i = 1; i <= shared; i++)
        {
            folder.Add(("BULK" + i.ToString(System.Globalization.CultureInfo.InvariantCulture), Minute.AddSeconds(1)));
        }

        folder.Add(("OLDER1", Minute.AddMilliseconds(999)));
        folder.Add(("OLDER2", Minute.AddSeconds(-61)));

        List<List<string>> pages = PageThrough(folder, top, shuffleTies: true);
        AssertEachOnce(folder, pages, shared + " in one second, top " + top);
    }

    [Fact]
    public void ACursorThatCannotCarryAnotherMailOfItsSecond_SaysSo_AndForgetsThatOnTheNextSecond()
    {
        ScanDateCursor cursor = new ScanDateCursor(cap: 2);
        cursor.Admit("A", Minute);
        cursor.Admit("B", Minute);
        Assert.False(cursor.CapReached);

        cursor.Admit("C", Minute.AddMilliseconds(10));
        Assert.True(cursor.CapReached);
        Assert.Equal(new[] { "A", "B" }, cursor.ReturnedInSecond);

        cursor.Admit("D", Minute.AddSeconds(-1));
        Assert.False(cursor.CapReached);
        Assert.Equal(new[] { "D" }, cursor.ReturnedInSecond);
    }

    [Fact]
    public void AWholeSecond_KeepsItsKind_AndAMailWithNoDateLeavesNoPosition()
    {
        DateTime local = new DateTime(2026, 11, 18, 11, 59, 35, 865, DateTimeKind.Local);
        Assert.Equal(new DateTime(2026, 11, 18, 11, 59, 35, DateTimeKind.Local), ScanDateCursor.WholeSecond(local));
        Assert.Equal(DateTimeKind.Local, ScanDateCursor.WholeSecond(local).Kind);
        Assert.Equal(Minute.AddSeconds(1), ScanDateCursor.BoundBefore(Minute));

        ScanDateCursor cursor = ScanDateCursor.Resume(Minute, new[] { "A" }, cap: 5);
        cursor.Clear();
        Assert.Null(cursor.SecondUtc);
        Assert.Empty(cursor.ReturnedInSecond);
        Assert.Null(ScanDateCursor.Resume(null, new[] { "A" }, cap: 5).SecondUtc);
    }

    [Fact]
    public void TheScanState_HandsOverTheWholeSecond_AndTakesItsMailUpOnTheNextPage()
    {
        // The scan's own state, as its row loop drives it. Page 1 of a folder: two mails of 10:59:35 fill the page.
        OutlookComSession.ExhaustiveScanState first = new(maxItems: 2, TimeSpan.FromMinutes(5), resumeFrom: null);
        OutlookComSession.FolderResumePlan fresh = first.PlanFor(isCursorFolder: false);
        first.BeginFolder("FOLDER-1", "Inbox", OutlookComSession.ScanResumeTiers.Date, fresh, ordinalPositionHeld: false);
        first.Admit(AliceMailbox.Mail("INBOX4"), "INBOX4", Minute.AddMilliseconds(35_887));
        first.Admit(AliceMailbox.Mail("INBOX5"), "INBOX5", Minute.AddMilliseconds(35_865));
        ComScanPosition one = first.BuildPosition(foldersTotal: 1)!;

        Assert.Equal(Minute.AddSeconds(35), one.Cursor.DateCursorUtc);
        Assert.Equal(new[] { "INBOX4", "INBOX5" }, one.Cursor.TieEntryIds);

        // Page 2 resumes in that folder: its plan bounds the folder at the cursor's second, the two are suppressed, the
        // third mail of the same second - the one the old bound skipped - is admitted with the next, and the cursor
        // moves to the next mail's second with that mail alone.
        OutlookComSession.ExhaustiveScanState second = new(maxItems: 2, TimeSpan.FromMinutes(5), one.Cursor);
        OutlookComSession.FolderResumePlan resumed = second.PlanFor(isCursorFolder: true);
        Assert.Equal(Minute.AddSeconds(35), resumed.DateBoundUtc);
        second.BeginFolder("FOLDER-1", "Inbox", OutlookComSession.ScanResumeTiers.Date, resumed, ordinalPositionHeld: false);
        Assert.True(second.AlreadyEmitted("INBOX4"));
        Assert.True(second.AlreadyEmitted("INBOX5"));
        second.Admit(AliceMailbox.Mail("INBOX3"), "INBOX3", Minute.AddMilliseconds(35_400));
        second.Admit(AliceMailbox.Mail("INBOX2"), "INBOX2", Minute.AddMilliseconds(34_916));
        ComScanPosition two = second.BuildPosition(foldersTotal: 1)!;

        Assert.Equal(Minute.AddSeconds(34), two.Cursor.DateCursorUtc);
        Assert.Equal(new[] { "INBOX2" }, two.Cursor.TieEntryIds);
    }

    [Fact]
    public void TheScanState_CarriesTheEarlierPagesShareOfASecond_SoABulkFiledSecondEnds()
    {
        // The loop: a page resumed at 10:59:00 with SENT1 and SENT2 carried admits SENT3 and SENT4 in the same second,
        // and its position carries all four - where it carried its own two, and the next page returned SENT1 again.
        ComScanCursor carried = new(
            folderEntryId: "FOLDER-2",
            tier: OutlookComSession.ScanResumeTiers.Date,
            dateCursorUtc: Minute,
            tieEntryIds: new[] { "SENT1", "SENT2" });
        OutlookComSession.ExhaustiveScanState page = new(maxItems: 2, TimeSpan.FromMinutes(5), carried);
        OutlookComSession.FolderResumePlan plan = page.PlanFor(isCursorFolder: true);
        page.BeginFolder("FOLDER-2", "Sent Items", OutlookComSession.ScanResumeTiers.Date, plan, ordinalPositionHeld: false);
        page.Admit(AliceMailbox.Mail("SENT3"), "SENT3", Minute);
        page.Admit(AliceMailbox.Mail("SENT4"), "SENT4", Minute);
        ComScanPosition next = page.BuildPosition(foldersTotal: 1)!;

        Assert.Equal(Minute, next.Cursor.DateCursorUtc);
        Assert.Equal(new[] { "SENT1", "SENT2", "SENT3", "SENT4" }, next.Cursor.TieEntryIds);
        Assert.False(next.Cursor.DedupCapacityReached);
    }

    /// <summary>
    /// Pages through one folder sorted newest first, <paramref name="top"/> a page, as the scan's row loop does on the
    /// date rung: a resumed page restricts to mail received before <see cref="ScanDateCursor.BoundBefore"/>, skips what
    /// the carried cursor holds, admits until the page is full, and hands its cursor to the next page. A page that reads
    /// the folder to its end finishes the chain. Fails if the chain does not end.
    /// </summary>
    private static List<List<string>> PageThrough(IReadOnlyList<(string Key, DateTime Utc)> folder, int top, bool shuffleTies = false)
    {
        List<List<string>> pages = new();
        DateTime? second = null;
        IReadOnlyList<string>? carried = null;
        for (int p = 0; p < 200; p++)
        {
            ScanDateCursor cursor = ScanDateCursor.Resume(second, carried, ScanCursorCap);
            HashSet<string> suppress = new(cursor.ReturnedInSecond, StringComparer.OrdinalIgnoreCase);
            int pageNumber = p;
            IEnumerable<(string Key, DateTime Utc)> rows = folder
                .Where(m => !second.HasValue || m.Utc < ScanDateCursor.BoundBefore(second.Value))
                .OrderByDescending(m => m.Utc)
                .ThenBy(m => shuffleTies ? Mix(m.Key, pageNumber) : 0u);

            List<string> page = new();
            foreach ((string key, DateTime utc) in rows)
            {
                if (suppress.Contains(key))
                {
                    continue;
                }

                cursor.Admit(key, utc);
                page.Add(key);
                if (page.Count >= top)
                {
                    break;
                }
            }

            pages.Add(page);
            if (page.Count < top)
            {
                return pages;
            }

            second = cursor.SecondUtc;
            carried = cursor.ReturnedInSecond.ToList();
        }

        Assert.Fail("the chain did not end within 200 pages: " + string.Join(" | ", pages.Take(8).Select(pg => string.Join(",", pg))));
        return pages;
    }

    /// <summary>An order among equal times that differs from page to page and is the same on every run: FNV-1a over the key, folded with the page.</summary>
    private static uint Mix(string key, int page)
    {
        uint hash = 2166136261u ^ (uint)page;
        foreach (char c in key)
        {
            hash = (hash ^ c) * 16777619u;
        }

        return hash;
    }

    private static void AssertEachOnce(IReadOnlyList<(string Key, DateTime Utc)> folder, List<List<string>> pages, string what)
    {
        List<string> returned = pages.SelectMany(pg => pg).ToList();
        List<string> twice = returned.GroupBy(k => k).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
        List<string> missed = folder.Select(m => m.Key).Where(k => !returned.Contains(k)).ToList();
        Assert.True(
            twice.Count == 0 && missed.Count == 0,
            what + ": twice [" + string.Join(",", twice) + "], missed [" + string.Join(",", missed) + "] over "
                + pages.Count + " page(s): " + string.Join(" | ", pages.Select(pg => string.Join(",", pg))));
    }

    /// <summary>The cap the scan gives its cursor: the same as its emitted list's.</summary>
    private const int ScanCursorCap = OutlookComSession.ScanCursorEmittedIdCap;
}
