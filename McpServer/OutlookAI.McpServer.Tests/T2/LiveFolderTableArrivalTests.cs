// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The table of a mailbox's folders while its numbers change. The check of a search rests on those numbers, so one that
/// lags behind Outlook's own would let a missing mail go unseen. Mails arrive in the hub's Inbox, are moved and are
/// deleted, and all the while the table is held against what Outlook says of those folders right before it and right
/// after it. So is what the mailbox says of its default folders alone, by which the check of new mail skips the ones
/// without an item. Both are asked without a pause, so of a mailbox that stays open the whole time, as it does between
/// two searches. The Outbox is judged by itself (<see cref="FolderTableComparison.MailWentThrough"/>).
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveFolderTableArrivalTests
{
    private const int Mails = 3;

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFolderTableArrivalTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "Transport")]
    public void WhileMailsArriveMoveAndAreDeleted_TheTableIsNeverBehindOutlook() => LiveHelperProcess.Run(_output, outlook =>
    {
        ComStoreDetail hub = outlook.Run(s => s.GetStoreDetails()).Single(s => string.Equals(s.DisplayName, Hub, StringComparison.OrdinalIgnoreCase));
        string drafts = LiveIds.FolderId(_fixture.Service, Hub, "Drafts");
        string profile = _fixture.VerifySession.GetProfileName();
        ComMailboxToCount[] question = { new(hub.StoreId, hub.RootFolderEntryId) };
        List<string> subjects = Enumerable.Range(1, Mails).Select(i => _fixture.TaggedSubject("folder table " + i)).ToList();
        try
        {
            using Watch watch = new(outlook, hub, profile);
            foreach (string subject in subjects)
            {
                watch.Stage = "a mail is sent and arrives";
                DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "Folder table seed.", attachmentPath: null);
                ComMailBrief mail = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
                watch.SeeIt();

                watch.Stage = "it is moved";
                MoveItemView moved = Assert.Single(_fixture.Service.MoveMail(new[] { mail.EntryId }, drafts).Items);
                Assert.True(moved.Ok, moved.Error);
                Assert.NotEqual(0, DefaultFolders.Read(profile, question, new[] { SpecialFolders.OlFolderDrafts }, MapiQuestions.TimeLimitMs)[0].Values.Single().Items);
                watch.SeeIt();

                watch.Stage = "it is deleted";
                Assert.True(LiveOutlookTestMailer.DeleteItemByEntryId(Hub, moved.NewEntryId!, _fixture.RunMarker));
                watch.SeeIt();
            }

            (IReadOnlyList<string> lines, int changes, int filled, int compared, IReadOnlyList<string> behind) = watch.End();
            foreach (string line in lines)
            {
                _output.WriteLine(line);
            }

            _output.WriteLine(
                $"{compared} tables compared, {changes} changes seen, {filled} times a mail in an empty default folder, "
                + $"{behind.Count} times another number than Outlook before and after");
            Assert.True(changes >= Mails * 3, "the numbers changed only " + changes + " times, so little was shown");
            Assert.True(filled >= Mails, "an empty default folder got a mail only " + filled + " times, so little was shown");
            Assert.True(behind.Count == 0, string.Join(Environment.NewLine, behind.Take(30)));
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, _fixture.RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifactsAfterPurgingStragglers(
            Hub, _fixture.RunMarker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive, out _));
        _output.WriteLine(_fixture.VerifyHubReconciled());
    });

    /// <summary>Reads, one after the other without a pause, Outlook's numbers and the mailbox's, and keeps what changed and what was behind.</summary>
    private sealed class Watch : IDisposable
    {
        private readonly RemoteComGateway _outlook;
        private readonly ComStoreDetail _hub;
        private readonly string _profile;
        private readonly Stopwatch _clock = Stopwatch.StartNew();
        private readonly List<string> _lines = new();
        private readonly List<string> _behind = new();
        private readonly Task _reading;
        private volatile bool _ended;
        private int _compared;
        private int _changes;
        private int _filled;

        internal Watch(RemoteComGateway outlook, ComStoreDetail hub, string profile)
        {
            _outlook = outlook;
            _hub = hub;
            _profile = profile;
            _reading = Task.Factory.StartNew(Read, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        }

        /// <summary>What the test is doing, for the output.</summary>
        internal volatile string Stage = "before the first mail";

        /// <summary>
        /// Gives the watch two seconds, and longer when it has not looked once from beginning to end by then: two steps that fall
        /// between two looks are one change to it.
        /// </summary>
        internal void SeeIt()
        {
            // The look that is under way may have begun before the step.
            int seen = Volatile.Read(ref _compared) + 2;
            LiveWaitBudget wait = LiveWaitBudget.OfSeconds(120);
            Thread.Sleep(2000);
            while (Volatile.Read(ref _compared) < seen && !_reading.IsCompleted)
            {
                Assert.True(wait.HasTimeLeft, "the watch did not look at the mailbox twice in 120 s");
                Thread.Sleep(100);
            }
        }

        internal (IReadOnlyList<string> Lines, int Changes, int Filled, int Compared, IReadOnlyList<string> Behind) End()
        {
            _ended = true;
            _reading.GetAwaiter().GetResult();
            return (_lines, _changes, _filled, _compared, _behind);
        }

        public void Dispose()
        {
            _ended = true;
            ((IAsyncResult)_reading).AsyncWaitHandle.WaitOne();
        }

        private void Read()
        {
            ComMailboxToCount[] question = { new(_hub.StoreId, _hub.RootFolderEntryId) };
            int[] kinds = OutlookComSession.DefaultSweepFolders.Select(f => f.FolderId).ToArray();
            ComFolderCounts before = Ask();
            while (!_ended)
            {
                string stage = Stage;
                ComFolderCounts table = _outlook.Run(s => s.CountMailboxes(question, MailService.FolderWalkAbsoluteCap, MapiQuestions.TimeLimitMs))[0]
                    ?? throw new InvalidOperationException("the hub gave no table");
                IReadOnlyDictionary<int, DefaultFolder> own = DefaultFolders.Read(_profile, question, kinds, MapiQuestions.TimeLimitMs)[0];
                TimeSpan at = _clock.Elapsed;
                ComFolderCounts after = Ask();
                _compared++;
                if (!own.ContainsKey(SpecialFolders.OlFolderInbox) || !own.ContainsKey(SpecialFolders.OlFolderDrafts))
                {
                    _behind.Add($"+{at.TotalSeconds:F2} s ({stage}): the mailbox did not name its Inbox and Drafts");
                }

                foreach ((int kind, DefaultFolder folder) in own)
                {
                    long? then = Items(before, folder);
                    long? now = Items(after, folder);
                    _filled += then == 0 && now > 0 ? 1 : 0;
                    if (then == now && folder.Items != now && !FolderTableComparison.MailWentThrough(kind == SpecialFolders.OlFolderOutbox, folder.Items, now))
                    {
                        _behind.Add($"+{at.TotalSeconds:F2} s ({stage}): the mailbox says '{folder.Name}' has {folder.Items} items and Outlook {now}");
                    }
                }

                _behind.AddRange(FolderTableComparison.Differences(before, table, after, mayBeNamed: true, mailIsSent: true).Select(d => $"+{at.TotalSeconds:F2} s ({stage}): {d}"));
                string change = string.Join(", ", after.Folders.Join(before.Folders, f => f.EntryId, f => f.EntryId, (now, then) => (now, then))
                    .Where(f => f.now.Items != f.then.Items).Select(f => $"'{f.now.Path}' {f.then.Items} -> {f.now.Items}"));
                if (change.Length > 0)
                {
                    _changes++;
                    _lines.Add($"+{at.TotalSeconds:F2} s ({stage}): {change}");
                }

                before = after;
            }
        }

        private static long? Items(ComFolderCounts counts, DefaultFolder folder)
            => counts.Folders.Single(f => string.Equals(f.EntryId, folder.EntryId, StringComparison.OrdinalIgnoreCase)).Items;

        private ComFolderCounts Ask() => _outlook.Run(s => s.CountFolders(
            _hub.StoreId, _hub.ProfilePosition, null, true, MailService.FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0));
    }
}
