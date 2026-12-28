using OutlookAI.Core.Com;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2: which conversation a mail waiting in the Outbox belongs to, from the list of the folder (question 260). The
/// product opens no mail there, because that can stop it from being sent, so for <c>thread</c> the list's column for the
/// conversation's ID is the only answer there is. Nothing but a run says whether Outlook gives that column and fills it.
/// <para>
/// The first run (2026-12-28) did not find the mail in any folder the product read, and nothing said whether it was in the
/// Outbox. So a mail that the product does not show there is looked for: in Outlook's own list of the Outbox, column by column,
/// and by the numbers of every folder of every mailbox, before and after.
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
    public void TheListOfTheOutbox_GivesTheConversationOfAWaitingMail()
    {
        string subject = _fixture.TaggedSubject("outboxconversation lapwing");
        string? entryId = null;
        IReadOnlyDictionary<string, int> before = CountsOfEveryMailbox();
        try
        {
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "A mail that waits.", attachmentPath: null, heldFor: HeldFor);
            ComMailBrief waiting = WaitUntilItWaits(subject, sentUtc, before);
            entryId = waiting.EntryId;

            (bool isThere, string? columnRefused, string? inTheList, string? ofTheMail) = LiveOutlookTestMailer.ReadConversationInTheOutbox(Hub, subject);
            _output.WriteLine(
                $"the column: {columnRefused ?? "given"}; in the list: {inTheList ?? "empty"}; from the mail itself: {ofTheMail ?? "none"}; "
                + $"through the product: {waiting.ConversationId ?? "none"}, made {waiting.CreatedTime:u}");

            Assert.True(isThere, "the mail was no longer in the list of the Outbox when its conversation was read");
            Assert.True(
                columnRefused == null,
                $"the column is ABSENT: Outlook refuses the list of the Outbox a column for a conversation's ID ({columnRefused}), so thread cannot say of any "
                + $"waiting mail which conversation it belongs to; the mail itself gives {ofTheMail ?? "none"}");
            Assert.True(
                inTheList != null,
                $"the column is EMPTY: Outlook takes a column for a conversation's ID and gives this mail none; the mail itself gives {ofTheMail ?? "none"}");
            Assert.Equal(ofTheMail, inTheList, ignoreCase: true);

            // And the product reads what the list gives.
            Assert.Equal(inTheList, waiting.ConversationId, ignoreCase: true);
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

        IReadOnlyList<string> list = LiveOutlookTestMailer.DescribeTheListOfTheOutbox(
            Hub, subject, OutlookComSession.WaitingMailColumns.Concat(OutlookComSession.WaitingMailTexts).ToList());
        foreach (string line in list)
        {
            _output.WriteLine("Outlook's list of the Outbox with " + line);
        }

        (bool isThere, string? columnRefused, string? inTheList, string? ofTheMail) = LiveOutlookTestMailer.ReadConversationInTheOutbox(Hub, subject);
        string conversation = $"the column of its conversation: {columnRefused ?? "given"}; in the list: {inTheList ?? "empty"}; from the mail itself: {ofTheMail ?? "none"}";
        _output.WriteLine(conversation);
        return isThere
            ? $"Outlook's own list of the Outbox has it, so the product's reading of that folder is at fault; {conversation}. The output says which column Outlook refuses"
            : "Outlook's own list of the hub's Outbox does not have it either. Folders with another number of mails than before it was sent: "
                + (changed.Count == 0 ? "none, in any mailbox" : string.Join("; ", changed));
    }

    /// <summary>How many mails each folder of each mailbox holds, by the mailbox's name and the folder's path.</summary>
    private IReadOnlyDictionary<string, int> CountsOfEveryMailbox() =>
        _fixture.Settings.ExpectedStoreDisplayNames
            .SelectMany(store => OutlookAsks.FolderCounts(store).Select(folder => (Name: store + folder.Key, folder.Value)))
            .ToDictionary(folder => folder.Name, folder => folder.Value, StringComparer.OrdinalIgnoreCase);
}
