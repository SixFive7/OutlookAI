// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2: what the product knows of a mail waiting in the Outbox, from the list of the folder alone (question 260): the beginning
/// of its text, for a search, and which conversation it belongs to, for <c>thread</c>. It opens no mail there, because that can
/// stop it from being sent. Nothing but a run says whether Outlook gives a column and fills it.
/// <para>
/// The first runs did not find the mail in any folder the product read: Outlook took the column "Body" and then refused every
/// row (2026-12-29). The product reads the folder without a refused column since, so a mail it shows proves no column: each of
/// its list is asked for here by itself. And a mail that it does not show is looked for by the numbers of every folder of every
/// mailbox, before and after.
/// </para>
/// <para>
/// Writes: one self-mail on the hub that Outlook is told to hold back for two hours, taken back from the Outbox by the
/// tested helpers. Logging is this test's own mail only (S4).
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveOutboxConversationTests
{
    private const int InTheOutboxWithinSeconds = 60;
    private static readonly TimeSpan HeldFor = TimeSpan.FromHours(2);

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveOutboxConversationTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    /// <summary>
    /// On the test guests alone, where the hub is a data file (decided 2026-12-28): a mail held back in a mailbox on a server is
    /// not this test's to leave there when a run is broken off.
    /// </summary>
    [Fact]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "PstStore")]
    public void TheListOfTheOutbox_GivesTheConversationAndTheBeginningOfTheTextOfAWaitingMail()
    {
        string subject = _fixture.TaggedSubject("outboxconversation lapwing");

        // Longer than a list gives, with letters that take two and three bytes: a list that cut by bytes would give fewer of them.
        string text = string.Join(" ", Enumerable.Range(1, 60).Select(i => "caf\u00E9 \u20AC" + i));
        string? entryId = null;
        IReadOnlyDictionary<string, int> before = CountsOfEveryMailbox();
        try
        {
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, text, attachmentPath: null, heldFor: HeldFor);
            ComMailBrief waiting = WaitUntilItWaits(subject, sentUtc, before);
            entryId = waiting.EntryId;

            IReadOnlyList<string> refused = ColumnsRefused(Hub, subject);
            (string? ConversationId, string? Text)? itself = LiveOutlookTestMailer.OpenInTheOutbox(Hub, subject);
            _output.WriteLine(
                $"conversation: from the list {waiting.ConversationId ?? "none"}, from the mail itself {itself?.ConversationId ?? "none"}; text: from the list "
                + $"{waiting.Body?.Length ?? -1} characters, from the mail itself {itself?.Text?.Length ?? -1}; made {waiting.CreatedTime:u}");

            Assert.True(refused.Count == 0, "Outlook refuses the product's list of the Outbox, so the product reads that folder without a part of it: " + string.Join("; ", refused));
            Assert.True(itself != null, "the mail was no longer in the list of the Outbox when it was opened");
            Assert.False(string.IsNullOrEmpty(itself.Value.ConversationId));
            Assert.Equal(itself.Value.ConversationId, waiting.ConversationId, ignoreCase: true);

            // The beginning of the text, as long as the product takes a cut one to be. A shorter one it would take for the whole text.
            Assert.StartsWith(text, itself.Value.Text, StringComparison.Ordinal);
            Assert.Equal(text[..OutlookComSession.TableTextLimit], waiting.Body);
            Assert.True(waiting.BodyTruncated);
            Assert.NotNull(waiting.CreatedTime);
        }
        finally
        {
            _fixture.CleanUpHub(new[] { entryId });
        }

        _fixture.AssertHubClean(_output.WriteLine);
    }

    /// <summary>The mail as the product's check of new mail reads it from the Outbox, once Outlook has put it there.</summary>
    private ComMailBrief WaitUntilItWaits(string subject, DateTime sentUtc, IReadOnlyDictionary<string, int> before)
    {
        OutlookComSession session = _fixture.VerifySession;
        string hubStoreId = LiveIds.StoreIdOf(session, Hub);
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(InTheOutboxWithinSeconds);
        while (true)
        {
            ComSweepResult read = session.SweepFoldersNewerThan(
                sentUtc.AddMinutes(-LiveInboxArrival.WindowLeadMinutes), perFolderCap: 100, includeBodies: false, onlyStore: new(hubStoreId));
            ComMailBrief? mail = read.Items.FirstOrDefault(item => string.Equals(item.Subject, subject, StringComparison.Ordinal));
            if (mail?.FolderKind == OutlookComSession.WholeSweptFolderKind)
            {
                return mail;
            }

            // Drafts is read as well: a mail that is still there is on its way to the Outbox.
            if (!wait.HasTimeLeft)
            {
                throw new TimeoutException(
                    $"the product does not see the mail that Outlook was told to hold back in the hub's Outbox after {InTheOutboxWithinSeconds} s, but in: "
                    + $"{mail?.FolderKind ?? "none of the folders read"} ({read.FoldersSwept} read, {read.FoldersFailed} failed, {read.FoldersSkipped} skipped, "
                    + $"{read.FoldersAbsent} not there, {read.FoldersReadWhole.Count} read whole, {read.RowsUnreadable} rows unreadable). " + WhereItIs(subject, before));
            }

            Thread.Sleep(1000);
        }
    }

    /// <summary>
    /// Where the mail is that the product does not see in the Outbox. The mail itself is opened last, because that can take it out
    /// of the state it waits in. Numbers, folder names and this mail's own values only.
    /// </summary>
    private string WhereItIs(string subject, IReadOnlyDictionary<string, int> before)
    {
        IReadOnlyDictionary<string, int> now = CountsOfEveryMailbox();
        List<string> changed = now.Where(folder => before.GetValueOrDefault(folder.Key) != folder.Value)
            .Select(folder => $"{folder.Key} from {before.GetValueOrDefault(folder.Key)} to {folder.Value}").ToList();
        _output.WriteLine("folders with another number of mails than before it was sent: " + (changed.Count == 0 ? "none" : string.Join("; ", changed)));

        IReadOnlyList<string> refused = ColumnsRefused(Hub, subject);
        return LiveOutlookTestMailer.OpenInTheOutbox(Hub, subject) != null
            ? "Outlook's own list of the Outbox has it, so the product's reading of that folder is at fault. Lists that Outlook refuses: "
                + (refused.Count == 0 ? "none" : string.Join("; ", refused))
            : "Outlook's own list of the hub's Outbox does not have it either. Folders with another number of mails than before it was sent: "
                + (changed.Count == 0 ? "none, in any mailbox" : string.Join("; ", changed));
    }

    /// <summary>Which of the product's columns Outlook does not give this mail's row with, each by itself and all of them together.</summary>
    private static IReadOnlyList<string> ColumnsRefused(string hub, string subject) =>
        LiveOutlookTestMailer.TheListOfTheOutbox(hub, subject, OutlookComSession.WaitingMailColumns)
            .Where(list => list.Wrong != null).Select(list => list.Columns + ": " + list.Wrong).ToList();

    /// <summary>How many mails each folder of each mailbox holds, by the mailbox's name and the folder's path.</summary>
    private IReadOnlyDictionary<string, int> CountsOfEveryMailbox() =>
        _fixture.Settings.ExpectedStoreDisplayNames
            .SelectMany(store => OutlookAsks.FolderCounts(store).Select(folder => (Name: store + folder.Key, folder.Value)))
            .ToDictionary(folder => folder.Name, folder => folder.Value, StringComparer.OrdinalIgnoreCase);
}
