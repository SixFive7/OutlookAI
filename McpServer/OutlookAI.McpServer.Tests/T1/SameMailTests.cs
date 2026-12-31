// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Dynamic;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which mail in Outlook a search hit stands for. Until 2026-12-29 a time of Outlook's was also read as if the clock on the wall showed UTC, so
/// that of an hourly report the mail as many hours older as the PC's zone is from UTC counted as the hit's own: with the hit's mail moved
/// away, move_mail, archive_mail, save_attachment, open_in_outlook and read took that one, and said that it went well.
/// </summary>
public sealed class SameMailTests
{
    private const string Report = "invoice report";
    private static readonly DateTime Ten = new(2026, 12, 29, 10, 0, 0, DateTimeKind.Utc);

    private static ComMailMarks Marks(
        DateTime? time, long? size = 1000, string? name = "Backup", string? address = "backup@example.com", string? subject = Report) =>
        new(subject, time, size, name == null ? null : new[] { name }, address == null ? null : new[] { address });

    private static ComMailCandidate There(string entryId, ComMailMarks marks) => new(entryId, "AA10", marks);

    // ================================================================ when a mail came in

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("Eastern Standard Time", "2026-01-15T14:00:00", -5)]
    [InlineData("Eastern Standard Time", "2026-07-15T14:00:00", -4)]
    [InlineData("Eastern Standard Time", "2026-11-01T05:30:00", -4)] // 1:30 in the night in which that hour comes twice
    [InlineData("Eastern Standard Time", "2026-11-01T06:30:00", -5)]
    [InlineData("W. Europe Standard Time", "2026-01-15T14:00:00", 1)]
    [InlineData("W. Europe Standard Time", "2026-07-15T14:00:00", 2)]
    [InlineData("W. Europe Standard Time", "2026-10-25T00:30:00", 2)] // 2:30, in summer time still
    [InlineData("W. Europe Standard Time", "2026-10-25T01:30:00", 1)] // 2:30 again
    public void AMailCameIn_WhenItsPropertySays_WhateverTheClockOnTheWallShowed(string zone, string cameIn, int hoursFromUtc)
    {
        DateTime utc = DateTime.SpecifyKind(DateTime.Parse(cameIn, CultureInfo.InvariantCulture), DateTimeKind.Utc);
        DateTime wall = TimeZoneInfo.ConvertTimeFromUtc(utc, TimeZoneInfo.FindSystemTimeZoneById(zone));
        Assert.Equal(hoursFromUtc, (wall - DateTime.SpecifyKind(utc, DateTimeKind.Unspecified)).TotalHours);

        StandInContacts.MapiProperties properties = new();
        properties.Values["http://schemas.microsoft.com/mapi/proptag/0x0E060040"] = DateTime.SpecifyKind(utc, DateTimeKind.Unspecified);
        dynamic mail = new ExpandoObject();
        mail.EntryID = "AB01";
        mail.ReceivedTime = DateTime.SpecifyKind(wall, DateTimeKind.Unspecified);
        mail.PropertyAccessor = properties;

        DateTime read = OutlookComSession.SnapshotDetail((object)mail, includeHeaders: false, includeBody: false).ReceivedTime!.Value;
        Assert.Equal((utc, DateTimeKind.Utc), (read, read.Kind));

        // The index's time of this very mail, and that of the one that came as many hours apart as the clock on the wall is from UTC.
        Assert.True(SameMail.CanBe(Marks(utc), Marks(read)));
        Assert.False(SameMail.CanBe(Marks(DateTime.SpecifyKind(wall, DateTimeKind.Utc)), Marks(read)));
    }

    // ================================================================ what can be the mail, and what is

    [Fact]
    public void AMailOfAnotherTimeOrSubject_IsAnotherMail()
    {
        // The index cuts a time off at its second, and Outlook does not.
        Assert.True(SameMail.CanBe(Marks(Ten), Marks(Ten.AddMilliseconds(999))));

        // Stored as 0.9996 s, which .NET rounds up when it reads Outlook's date.
        Assert.True(SameMail.CanBe(Marks(Ten), Marks(DateTime.SpecifyKind(DateTime.FromOADate(Ten.ToOADate() + 0.9996 / 86400), DateTimeKind.Utc))));
        Assert.False(SameMail.CanBe(Marks(Ten), Marks(Ten.AddMilliseconds(1001))));
        foreach (double seconds in new[] { -7200, -3600, -120, -5, -1, -0.001, 2, 5, 120, 3600, 7200 })
        {
            Assert.False(SameMail.CanBe(Marks(Ten), Marks(Ten.AddSeconds(seconds))), seconds.ToString(CultureInfo.InvariantCulture));
        }

        Assert.False(SameMail.CanBe(Marks(Ten), Marks(null)));
        Assert.False(SameMail.CanBe(Marks(Ten), Marks(Ten, subject: "invoice reports")));
    }

    [Fact]
    public void TheOnlyMailThatNothingTellsApart_IsTheOne()
    {
        ComMailCandidate itself = There("AB01", Marks(Ten));
        Assert.Same(itself, SameMail.Of(Marks(Ten), new[] { itself, There("AB02", Marks(Ten, size: 1001)), There("AB03", Marks(Ten.AddHours(-1))) }));

        // Not the only one, or not the same: it is not certain then, and nobody is taken.
        Assert.Null(SameMail.Of(Marks(Ten), new[] { itself, There("AB02", Marks(Ten)) }));
        Assert.Null(SameMail.Of(Marks(Ten), new[] { There("AB02", Marks(Ten, size: 1001)) }));
        Assert.Null(SameMail.Of(Marks(Ten), new[] { There("AB02", Marks(Ten, address: "other@example.com")) }));
        Assert.Null(SameMail.Of(Marks(Ten, address: null), new[] { There("AB02", Marks(Ten, name: "Restore")) }));
        Assert.Null(SameMail.Of(Marks(Ten), Array.Empty<ComMailCandidate>()));

        // What one of the two does not say tells nothing apart, and neither does the way Exchange itself writes an address.
        Assert.NotNull(SameMail.Of(Marks(Ten, size: null, name: null, address: null), new[] { itself }));
        Assert.NotNull(SameMail.Of(Marks(Ten), new[] { There("AB01", Marks(Ten, address: "/o=Example/cn=backup")) }));

        // One mail that was found twice is one.
        Assert.NotNull(SameMail.Of(Marks(Ten), new[] { itself, There("ab01", Marks(Ten)) }));
    }

    [Fact]
    public void OfTwoAlikeInOneSecond_NeitherIsTheOne()
    {
        // Measured on 2026-12-29: the holidays of a calendar, one title and one size for every year, were made some 0.75 s apart, and the index
        // has their time to the second. Which of the two in one second a hit stands for is not to be seen, however near one is to the whole second.
        ComMailCandidate[] years = Enumerable.Range(0, 3).Select(n => There("AB0" + n, Marks(Ten.AddMilliseconds(20 + 750 * n)))).ToArray();
        Assert.Null(SameMail.Of(Marks(Ten), years));
        Assert.Same(years[2], SameMail.Of(Marks(Ten.AddSeconds(1)), years));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ARowOfAFolder_IsReadIntoItsMarks()
    {
        DateTime made = Ten.AddHours(-1);
        object?[,] page = new object?[4, OutlookComSession.MarkColumns.Length];
        void Row(int row, object? id, object? cameIn, object? subject = null, object? names = null, object? addresses = null)
        {
            object?[] values = { id, subject, cameIn, DateTime.SpecifyKind(made, DateTimeKind.Unspecified), 1234, names, names, addresses, null };
            for (int i = 0; i < values.Length; i++)
            {
                page[row, i] = values[i];
            }
        }

        Row(0, "AB01", DateTime.SpecifyKind(Ten, DateTimeKind.Unspecified), Report, "Backup", "backup@example.com");
        Row(1, new byte[] { 0xAB, 0x02 }, null);
        Row(2, null, DateTime.SpecifyKind(Ten, DateTimeKind.Unspecified));
        Row(3, "AB04", unchecked((int)0x8004010F));

        List<ComMailCandidate> mails = OutlookComSession.MailsIn(page, "AA10").ToList();
        Assert.Equal(new[] { "AB01", "AB02", "AB04" }, mails.Select(m => m.EntryId));
        Assert.Equal((Report, Ten, DateTimeKind.Utc, 1234L), (mails[0].Marks.Subject, mails[0].Marks.TimeUtc, mails[0].Marks.TimeUtc!.Value.Kind, mails[0].Marks.SizeBytes));
        Assert.Equal(("Backup", "backup@example.com", "AA10"), (mails[0].Marks.SenderNames[0], Assert.Single(mails[0].Marks.SenderAddresses), mails[0].StoreId));

        // An appointment never came in: what the index files as its date is when it was made.
        Assert.Equal((made, made), (mails[1].Marks.TimeUtc, mails[2].Marks.TimeUtc));
    }

    // ================================================================ from a hit to its mail

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(true)]
    [InlineData(false)]
    public void AReportThatWasMovedAway_IsNeverTakenForTheOneBesideIt(bool dataFile)
    {
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        world.TakesTheIdsOfTheIndex = dataFile;
        SearchWorld.Folder filed = inbox.Mailbox.Holding(world, "Filed", 0);
        List<SearchWorld.Mail> reports = Enumerable.Range(1, 3).Select(hours => world.PutIndexed(inbox, Report, SearchWorld.Noon.AddHours(-hours))).ToList();
        SearchWorld.Mail isNew = world.Put(inbox, Report, SearchWorld.Noon);
        using MailService service = world.Service();

        // The new one is shown beside those of the hours before it.
        IReadOnlyList<HitSummary> hits = service.Search(new SearchRequest { Query = SearchWorld.Word }).Hits;
        Assert.Equal(reports.Prepend(isNew).Select(m => (DateTime?)m.ReceivedUtc), hits.Select(h => h.ReceivedUtc).OrderDescending());

        inbox.InOutlook.Remove(reports[0]);
        world.Put(filed, Report, reports[0].ReceivedUtc);
        string gone = hits.Single(h => h.ReceivedUtc == reports[0].ReceivedUtc).Id;
        Assert.Contains("moved or deleted", SaidOf(() => service.MoveMail(new[] { gone }, filed.Id)), StringComparison.Ordinal);
        Assert.Contains("moved or deleted", SaidOf(() => service.ArchiveMail(new[] { gone })), StringComparison.Ordinal);
        Assert.Contains("moved or deleted", Record.Exception(() => service.Read(gone))!.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { reports[1], reports[2], isNew }, inbox.InOutlook.Where(m => m.Subject == Report));

        // And the hit of one that is still there takes that one.
        string stays = hits.Single(h => h.ReceivedUtc == reports[1].ReceivedUtc).Id;
        Assert.Equal(reports[1].EntryId, Assert.Single(service.MoveMail(new[] { stays }, filed.Id).Items).OldEntryId, ignoreCase: true);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TwoMailsThatNothingTellsApart_AreBothNamed_AndNeitherIsTaken()
    {
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        SearchWorld.Folder filed = inbox.Mailbox.Holding(world, "Filed", 0);
        SearchWorld.Mail one = world.PutIndexed(inbox, Report, SearchWorld.Noon.AddHours(-1));
        SearchWorld.Mail other = world.PutIndexed(inbox, Report, SearchWorld.Noon.AddHours(-1));
        SearchWorld.Mail larger = world.PutIndexed(inbox, Report, SearchWorld.Noon.AddHours(-1), size: 2000);
        using MailService service = world.Service();
        IReadOnlyList<HitSummary> hits = service.Search(new SearchRequest { Query = SearchWorld.Word }).Hits;

        string said = SaidOf(() => service.MoveMail(new[] { hits.First(h => h.SizeBytes == 1000).Id }, filed.Id));
        Assert.Contains("not certain which mail", said, StringComparison.Ordinal);
        Assert.Contains(one.EntryId, said, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(other.EntryId, said, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(filed.InOutlook);

        MoveItemView moved = Assert.Single(service.MoveMail(new[] { hits.Single(h => h.SizeBytes == 2000).Id }, filed.Id).Items);
        Assert.Equal(larger.EntryId, moved.OldEntryId, ignoreCase: true);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnAttachmentsHit_GoesByTheMailItIsIn_AsTheIndexHasThatMail()
    {
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        SearchWorld.Folder filed = inbox.Mailbox.Holding(world, "Filed", 0);
        SearchWorld.Mail earlier = world.PutIndexed(inbox, Report, SearchWorld.Noon.AddHours(-1).AddMinutes(-1));
        SearchWorld.Mail mail = world.PutIndexed(inbox, Report, SearchWorld.Noon.AddHours(-1));
        inbox.AttachmentsInIndex.Add(new SearchWorld.AttachmentText(mail, "invoice.txt", "document"));
        using MailService service = world.Service();

        MoveItemView moved = Assert.Single(service.MoveMail(new[] { Assert.Single(service.Search(SearchWorld.Request()).Hits, h => h.IsAttachmentHit).Id }, filed.Id).Items);
        Assert.Equal(mail.EntryId, moved.OldEntryId, ignoreCase: true);
        Assert.Contains(earlier, inbox.InOutlook);

        // Without the mail's own entry there is nothing to know it by: the subject and the size of the attachment's are not the mail's.
        IndexHit hit = new() { StorePrefix = inbox.Mailbox.IndexPrefix, StoreDisplayName = inbox.Mailbox.Name, FolderSegments = new[] { "Inbox" }, IsAttachmentHit = true, Subject = "invoice.txt (" + Report + ")" };
        HitLocationResult located = HitLocator.Locate(ForwardingSession.Create((_, _) => throw new InvalidOperationException("asked")), hit, () => null);
        Assert.Equal((null, HitLocator.MailNotInIndex), (located.EntryId, located.Error));
        Assert.Contains("Search for the mail itself", LocateFailureAdvice.Describe(located.Error), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0, "COMException 0x80040107", true)] // Exchange does not know ids of this kind: the folder is looked in.
    [InlineData(0, "COMException 0x8004010F", false)] // The data file does, and has no mail with this one.
    [InlineData(1, null, true)] // A shared mailbox's hits carry its owner's id: they are not opened by it at all.
    public void AMailThatIsGone_IsNotLookedForAmongTheOthers(int storeType, string? idAnswer, bool looksInFolder)
    {
        List<string> asked = new();
        IOutlookSession session = ForwardingSession.Create(
            (method, args) =>
            {
                asked.Add(method.Name);
                if (method.Name == nameof(IOutlookSession.TryOpenItem))
                {
                    args![2] = idAnswer;
                    return null;
                }

                args![4] = null;
                return new[] { There("AB01", Marks(Ten)) };
            });
        IndexHit hit = new()
        {
            StorePrefix = AliceMailbox.StorePrefix, StoreDisplayName = AliceMailbox.Store, StoreType = storeType, EntryIdHex = "00AB",
            FolderSegments = storeType == 1 ? new[] { "Shared Mailbox", "Inbox" } : new[] { "Inbox" }, Subject = Report, DateReceivedUtc = Ten, SizeBytes = 1000,
        };

        HitLocationResult located = HitLocator.Locate(session, hit);

        Assert.Equal(looksInFolder ? "AB01" : null, located.EntryId);
        Assert.Equal(looksInFolder ? null : HitLocator.NoSuchMail, located.Error);
        Assert.Equal(storeType == 0, asked.Contains(nameof(IOutlookSession.TryOpenItem)));
        Assert.Equal(looksInFolder, asked.Contains(nameof(IOutlookSession.FindMails)));
    }

    [Fact]
    public void AMailThatChangedAfterTheSearch_IsNamed_AndSoAreNoMoreThanFive()
    {
        string one = LocateFailureAdvice.Describe("NotCertain:AB01");
        Assert.Contains("another size or another sender", one, StringComparison.Ordinal);
        Assert.EndsWith(": AB01.", one, StringComparison.Ordinal);

        string many = LocateFailureAdvice.Describe("NotCertain:" + string.Join(",", Enumerable.Range(1, 7).Select(n => "AB0" + n)));
        Assert.EndsWith("AB01, AB02, AB03, AB04, AB05 and 2 more.", many, StringComparison.Ordinal);
    }

    /// <summary>What a tool answers of the one mail it was given, or fails with.</summary>
    private static string SaidOf(Func<object> work)
    {
        try
        {
            object outcome = work();
            IReadOnlyList<MoveItemView> items = outcome is MoveMailOutcome moved ? moved.Items : ((ArchiveMailOutcome)outcome).Items;
            MoveItemView item = Assert.Single(items);
            Assert.False(item.Ok);
            return item.Error!;
        }
        catch (InvalidOperationException refused)
        {
            return refused.Message;
        }
    }
}
