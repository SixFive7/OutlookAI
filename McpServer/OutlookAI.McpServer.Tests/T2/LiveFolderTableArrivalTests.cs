using System.Diagnostics;
using OutlookAI.ComHost.Client;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The table of a mailbox's folders while its numbers change (question 260): the check rests on them, so a number that stands behind
/// Outlook's own would let a mail that is missing go unseen. Mails arrive in the hub's Inbox, are moved and are deleted, and all the while
/// the table is held against what Outlook says of those folders right before it and right after it. A check of new mail skips a folder the
/// mailbox calls quiet, so the moment Outlook has the mail the mailbox may not call its folder that.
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
        List<string> subjects = Enumerable.Range(1, Mails).Select(i => _fixture.TaggedSubject("folder table " + i)).ToList();
        try
        {
            using Watch watch = new(outlook, hub);
            foreach (string subject in subjects)
            {
                watch.Stage = "a mail is sent and arrives";
                DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "Folder table seed.", attachmentPath: null);
                ComMailBrief mail = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
                Assert.DoesNotContain(SpecialFolders.OlFolderInbox, QuietFolders(hub, sentUtc).Keys);
                Thread.Sleep(2000);

                watch.Stage = "it is moved";
                MoveItemView moved = Assert.Single(_fixture.Service.MoveMail(new[] { mail.EntryId }, drafts).Items);
                Assert.True(moved.Ok, moved.Error);
                Assert.DoesNotContain(SpecialFolders.OlFolderDrafts, QuietFolders(hub, sentUtc).Keys);
                Thread.Sleep(2000);

                watch.Stage = "it is deleted";
                Assert.True(LiveOutlookTestMailer.DeleteItemByEntryId(Hub, moved.NewEntryId!, _fixture.RunMarker));
                Thread.Sleep(2000);
            }

            (IReadOnlyList<string> lines, int changes, int compared, IReadOnlyList<string> behind) = watch.End();
            foreach (string line in lines)
            {
                _output.WriteLine(line);
            }

            _output.WriteLine($"{compared} tables compared, {changes} changes seen, {behind.Count} times another number than Outlook before and after");
            Assert.True(changes >= Mails * 3, "the numbers changed only " + changes + " times, so little was shown");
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

    /// <summary>The hub's folders that hold nothing for a check of new mail, as the mailbox itself says it at this moment.</summary>
    private IReadOnlyDictionary<int, QuietFolder> QuietFolders(ComStoreDetail hub, DateTime sinceUtc) => NewMailTables.Read(
        _fixture.VerifySession.GetProfileName(), new[] { new ComMailboxToCount(hub.StoreId, hub.RootFolderEntryId) }, new[] { sinceUtc },
        OutlookComSession.DefaultSweepFolders.Select(f => (f.FolderId, OutlookComSession.IsReadWhole(f.Kind))).ToArray(), MapiQuestions.TimeLimitMs)[0];

    /// <summary>Reads, one after the other without a pause, Outlook's numbers and the table's, and keeps what changed and what was behind.</summary>
    private sealed class Watch : IDisposable
    {
        private readonly RemoteComGateway _outlook;
        private readonly ComStoreDetail _hub;
        private readonly Stopwatch _clock = Stopwatch.StartNew();
        private readonly List<string> _lines = new();
        private readonly List<string> _behind = new();
        private readonly Task _reading;
        private volatile bool _ended;
        private int _compared;
        private int _changes;

        internal Watch(RemoteComGateway outlook, ComStoreDetail hub)
        {
            _outlook = outlook;
            _hub = hub;
            _reading = Task.Factory.StartNew(Read, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        }

        /// <summary>What the test is doing, for the output.</summary>
        internal volatile string Stage = "before the first mail";

        internal (IReadOnlyList<string> Lines, int Changes, int Compared, IReadOnlyList<string> Behind) End()
        {
            _ended = true;
            _reading.GetAwaiter().GetResult();
            return (_lines, _changes, _compared, _behind);
        }

        public void Dispose()
        {
            _ended = true;
            ((IAsyncResult)_reading).AsyncWaitHandle.WaitOne();
        }

        private void Read()
        {
            ComMailboxToCount[] question = { new(_hub.StoreId, _hub.RootFolderEntryId) };
            ComFolderCounts before = Ask();
            while (!_ended)
            {
                string stage = Stage;
                ComFolderCounts table = _outlook.Run(s => s.CountMailboxes(question, MailService.FolderWalkAbsoluteCap, MapiQuestions.TimeLimitMs))[0]
                    ?? throw new InvalidOperationException("the hub gave no table");
                TimeSpan at = _clock.Elapsed;
                ComFolderCounts after = Ask();
                _compared++;
                _behind.AddRange(FolderTableComparison.Differences(before, table, after, mayBeNamed: true).Select(d => $"+{at.TotalSeconds:F2} s ({stage}): {d}"));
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

        private ComFolderCounts Ask() => _outlook.Run(s => s.CountFolders(
            _hub.StoreId, _hub.ProfilePosition, null, true, MailService.FolderWalkAbsoluteCap, untilMail: false, timeBudgetMs: 0));
    }
}
