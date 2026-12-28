using OutlookAI.Core.Com;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2: which conversation a mail waiting in the Outbox belongs to, from the list of the folder (question 260). The
/// product opens no mail there, because that can stop it from being sent, so for <c>thread</c> the list's column for the
/// conversation's ID is the only answer there is. Nothing but a run says whether Outlook gives that column and fills it.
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
        try
        {
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "A mail that waits.", attachmentPath: null, heldFor: HeldFor);
            ComMailBrief waiting = WaitUntilItWaits(subject, sentUtc);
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
    private ComMailBrief WaitUntilItWaits(string subject, DateTime sentUtc)
    {
        OutlookComSession session = _fixture.VerifySession;
        string hubStoreId = LiveIds.StoreIdOf(session, Hub);
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(InTheOutboxWithinSeconds);
        while (true)
        {
            ComMailBrief? mail = session
                .SweepFoldersNewerThan(sentUtc.AddMinutes(-LiveInboxArrival.WindowLeadMinutes), perFolderCap: 100, includeBodies: false, onlyStore: new(hubStoreId))
                .Items.FirstOrDefault(item => string.Equals(item.Subject, subject, StringComparison.Ordinal));
            if (mail?.FolderKind == OutlookComSession.WholeSweptFolderKind)
            {
                return mail;
            }

            // Drafts is read as well: a mail that is still there is on its way to the Outbox.
            if (!wait.HasTimeLeft)
            {
                throw new TimeoutException(
                    $"the mail Outlook was told to hold back is not in the hub's Outbox after {InTheOutboxWithinSeconds} s, but in: {mail?.FolderKind ?? "none of the folders read"}");
            }

            Thread.Sleep(1000);
        }
    }
}
