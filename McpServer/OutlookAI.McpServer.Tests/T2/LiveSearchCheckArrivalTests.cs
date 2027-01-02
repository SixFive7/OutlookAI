// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The search check while the index and Outlook do not hold the same: mails arrive in the hub's Inbox and are deleted
/// again. Until Windows Search has heard of them the index holds fewer, or more, than Outlook. The mails a search reads
/// from Outlook itself make up for the fewer, and once Windows Search is done the two are equal again.
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveSearchCheckArrivalTests
{
    private const int Mails = 3;

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSearchCheckArrivalTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private MailService Service => _fixture.Service;

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void MailThatArrivesAndLeaves_MakesTheNumbersUnequal_AndTheNewMailCheckMakesUpForIt()
    {
        Assert.True(OutlookIds.TryDecodeFolderId(LiveIds.FolderId(Service, Hub, "Inbox"), "folder_id", out string inbox, out string? problem), problem);
        SearchCheckScope alone = new() { StoreEntryId = _fixture.GetStoreId(Hub), FolderEntryId = inbox, IncludeSubfolders = false };
        FolderLook start = WatchUntilEqual(alone, "at rest", _ => true);

        List<string> subjects = Enumerable.Range(1, Mails).Select(i => _fixture.TaggedSubject("search check " + i)).ToList();
        HashSet<string> arrived = new(StringComparer.Ordinal);
        try
        {
            DateTime sinceUtc = DateTime.UtcNow.AddMinutes(-15);
            foreach (string subject in subjects)
            {
                LiveOutlookTestMailer.SendSelfMail(Hub, subject, "Search check seed.", attachmentPath: null);
            }

            // ------------------------------------------------ they arrive
            int madeUpFor = 0;
            Stopwatch sinceNudge = Stopwatch.StartNew();
            WatchUntilEqual(
                alone, "arriving",
                look =>
                {
                    if (arrived.Count < Mails && sinceNudge.Elapsed > TimeSpan.FromSeconds(15))
                    {
                        LiveInboxArrival.NudgeIfDue(0);
                        sinceNudge.Restart();
                    }

                    ComSweepResult sweep = Sweep(sinceUtc);
                    arrived.UnionWith(sweep.Items.Where(m => m.FolderKind == "inbox" && subjects.Contains(m.Subject!)).Select(m => m.EntryId));
                    SearchCheckScope withNewMail = new()
                    {
                        StoreEntryId = alone.StoreEntryId, FolderEntryId = inbox, IncludeSubfolders = false, NewMail = NewMailRead.Of(sweep, _ => sinceUtc),
                    };
                    MailboxCheckView made = Assert.Single(Service.CheckSearch(withNewMail).Mailboxes!);
                    if (InboxIds(Sweep(sinceUtc)).SetEquals(InboxIds(sweep)) && made.InOutlook == look.InOutlook)
                    {
                        // No mail arrived while this was asked, so the mails read and the older ones in the index are all of them.
                        Assert.True(made.InOutlook == made.InIndex, $"outlook={made.InOutlook} index and new mail={made.InIndex}, index alone={look.InIndex}");
                        Assert.Equal("complete", made.Verdict);
                        madeUpFor += look.InIndex < look.InOutlook ? 1 : 0;
                    }

                    return arrived.Count == Mails && look.InOutlook == start.InOutlook + Mails;
                });
            _output.WriteLine($"looks at which the index alone was short and the new-mail check made up for it: {madeUpFor}");
            SayWhenNeverBehind(madeUpFor > 0, "the new-mail check makes up for an index that is short");

            // ------------------------------------------------ they leave
            foreach (string entryId in arrived)
            {
                Assert.True(LiveOutlookTestMailer.DeleteItemByEntryId(Hub, entryId, _fixture.RunMarker));
            }

            bool surplus = false;
            WatchUntilEqual(
                alone, "leaving",
                look =>
                {
                    surplus |= look.InIndex > look.InOutlook;
                    return look.InOutlook == start.InOutlook;
                });
            SayWhenNeverBehind(surplus, "the index can hold more than Outlook after mails were deleted");
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                Hub, _fixture.RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifactsAfterPurgingStragglers(
            Hub, _fixture.RunMarker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive, out _));
        _output.WriteLine(_fixture.VerifyHubReconciled());
    }

    /// <summary>
    /// Whether Windows Search was behind at one of the looks is a matter of its speed at that moment, and no fault of
    /// OutlookAI's when it was not. What was asserted at each look holds; only this was not seen.
    /// </summary>
    private void SayWhenNeverBehind(bool seen, string what)
    {
        if (!seen)
        {
            _output.WriteLine("PROVED NOTHING: Windows Search was never behind at a look, so this run did not show that " + what + ".");
        }
    }

    private ComSweepResult Sweep(DateTime sinceUtc)
        => _fixture.VerifySession.SweepFoldersNewerThan(sinceUtc, MailService.SweepPerFolderCap, includeBodies: false, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));

    private static HashSet<string> InboxIds(ComSweepResult sweep)
        => sweep.Items.Where(m => m.FolderKind == "inbox").Select(m => m.EntryId).ToHashSet(StringComparer.Ordinal);

    private sealed record FolderLook(long InOutlook, long InIndex);

    /// <summary>
    /// Looks at the folder until <paramref name="settled"/> agrees and the two numbers are equal, and prints every
    /// change with its time and what Windows Search said of itself. A difference must never be called final here:
    /// Windows Search is behind, whatever it says of itself.
    /// </summary>
    private FolderLook WatchUntilEqual(SearchCheckScope scope, string stage, Func<FolderLook, bool> settled)
    {
        LiveWaitBudget budget = LiveWaitBudget.OfSeconds(LiveInboxArrival.DeadlineSeconds);
        Stopwatch clock = Stopwatch.StartNew();
        string? last = null;
        TimeSpan outlookMovedAt = TimeSpan.Zero;
        FolderLook? before = null;
        while (true)
        {
            SearchCheckView check = Service.CheckSearch(scope);
            Assert.True(check.Mailboxes is { Count: 1 }, check.Message);
            MailboxCheckView mailbox = check.Mailboxes![0];
            FolderLook look = new(mailbox.InOutlook!.Value, mailbox.InIndex!.Value);
            string line = $"outlook={look.InOutlook} index={look.InIndex} {mailbox.Verdict} windows={check.WindowsSearch?.Condition}/{check.WindowsSearch?.Status} "
                + $"waiting={check.WindowsSearch?.Waiting}";
            if (line != last)
            {
                _output.WriteLine($"{stage} +{clock.Elapsed.TotalSeconds:F1} s: {line} ms={check.ElapsedMs}");
                last = line;
            }

            if (before != null && before.InOutlook != look.InOutlook)
            {
                outlookMovedAt = clock.Elapsed;
            }

            before = look;
            Assert.DoesNotContain(mailbox.Verdict, new[] { "unreadableMails", "cannotJudge", "stopped" });
            Assert.Equal(look.InIndex > look.InOutlook && look.InOutlook > 0, mailbox.Verdict == "moreInIndex");
            if (settled(look) && look.InOutlook == look.InIndex)
            {
                _output.WriteLine($"{stage} equal after {clock.Elapsed.TotalSeconds:F1} s, {(clock.Elapsed - outlookMovedAt).TotalSeconds:F1} s after Outlook's number last changed");
                return look;
            }

            Assert.True(budget.HasTimeLeft, $"{stage}: not equal within {LiveInboxArrival.DeadlineSeconds} s, last {line}");
            Thread.Sleep(200);
        }
    }
}
