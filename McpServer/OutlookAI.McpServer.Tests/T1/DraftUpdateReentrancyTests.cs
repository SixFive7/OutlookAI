// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json;

using ModelContextProtocol.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tools;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Repeating an interrupted <c>update_draft</c> finishes it and does not do it a second time. The update is about twenty COM
/// calls in a row without a transaction, and one that runs out of time ends the COM host: mostly between two of them, and past
/// every <c>finally</c>. That can leave a file on the draft twice, or the draft out of its thread, because Outlook gives a draft
/// with a new title a new conversation index. So what the draft was is recorded before the first change, and a repeat starts
/// from that record.
/// <para>
/// A stand-in session throws where the COM host would have ended. What a repeat could get wrong is tested state by state.
/// </para>
/// </summary>
public sealed class DraftUpdateReentrancyTests : IDisposable
{
    /// <summary>Looks like an EntryID: hex, of even length, and long enough to be taken for one.</summary>
    private const string DraftId = "AB01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30AB31CD32EF33AB34CD35EF36AB37CD38EF39AB40";

    private const string OriginalIndex = "01CA0000000000000000000000000000000000000000000000ABCDEF";
    private const string OriginalTopic = "The original thread";

    /// <summary>A part of the change stands in the window the user has open, and goes with the next save there.</summary>
    private const string StillInTheWindow = "COMException 0x80004005; the draft's open window still shows the change, or a part of it";

    private readonly string _directory;

    public DraftUpdateReentrancyTests()
    {
        _directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-t1reentry-" + Guid.NewGuid().ToString("N")[..12]);
        _ = Directory.CreateDirectory(_directory);
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_directory, recursive: true);
        }
        catch (IOException)
        {
        }
    }

    // ---------------------------------------------------------------- what a repeat still has to do

    [Fact]
    public void AFirstAttempt_RemovesEveryMatch_AndAddsEveryFile()
    {
        // Nothing is applied yet, so what was on the draft is what is on it: every match goes and every file comes.
        string[] onTheDraft = { "offer.pdf", "terms.txt" };

        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            onTheDraft, onTheDraft, new[] { @"C:\x\notes.txt" }, new[] { "terms.txt" });

        Assert.Equal(new[] { @"C:\x\notes.txt" }, plan.PathsToAdd);
        Assert.Equal("terms.txt", Assert.Single(plan.Removals).FileName);
        Assert.Equal(2, Assert.Single(plan.Removals[0].Positions));
        Assert.Empty(plan.AlreadyAttached);
        Assert.Empty(plan.AlreadyRemoved);
    }

    [Fact]
    public void AFileTheKilledAttemptAlreadyAttached_IsNotAttachedTwice()
    {
        // Adding is the one step that leaves something else when it is done twice.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "offer.pdf" },
            namesNow: new[] { "offer.pdf", "notes.txt" },
            addPaths: new[] { @"C:\x\notes.txt" },
            removeNames: Array.Empty<string>());

        Assert.Empty(plan.PathsToAdd);
        Assert.Equal("notes.txt", Assert.Single(plan.AlreadyAttached));
        Assert.Empty(plan.Removals);
    }

    [Fact]
    public void OnlyTheFilesTheKilledAttemptDidNotReach_AreStillAttached()
    {
        // Files go on in the order asked, so what is missing is the end of the list.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: Array.Empty<string>(),
            namesNow: new[] { "a.txt" },
            addPaths: new[] { @"C:\x\a.txt", @"C:\x\b.txt", @"C:\x\c.txt" },
            removeNames: Array.Empty<string>());

        Assert.Equal(new[] { @"C:\x\b.txt", @"C:\x\c.txt" }, plan.PathsToAdd);
    }

    [Fact]
    public void ADraftThatAlreadyHadAFileOfThatName_StillGetsTheNewOne()
    {
        // The names from before tell a file the first attempt attached from one the draft always had. The names of now do not,
        // and a guess loses a file or attaches it twice, without a sign.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "notes.txt" },
            namesNow: new[] { "notes.txt" },
            addPaths: new[] { @"C:\x\notes.txt" },
            removeNames: Array.Empty<string>());

        Assert.Equal(new[] { @"C:\x\notes.txt" }, plan.PathsToAdd);
        Assert.Empty(plan.AlreadyAttached);
    }

    [Fact]
    public void AFileTheKilledAttemptAlreadyRemoved_StaysRemovedAndIsReportedRemoved()
    {
        // Removing a name that is not there does nothing, but "not found" would be the wrong answer: what was asked is done.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "offer.pdf" },
            namesNow: Array.Empty<string>(),
            addPaths: Array.Empty<string>(),
            removeNames: new[] { "offer.pdf" });

        Assert.Empty(plan.Removals);
        Assert.Equal("offer.pdf", Assert.Single(plan.AlreadyRemoved));
    }

    [Fact]
    public void ANameThatMatchedNothingAtAll_IsNotReportedAsRemoved()
    {
        // A name that was never on the draft still comes back as attachmentsNotFound.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "offer.pdf" },
            namesNow: new[] { "offer.pdf" },
            addPaths: Array.Empty<string>(),
            removeNames: new[] { "ghost.pdf" });

        Assert.Empty(plan.Removals);
        Assert.Empty(plan.AlreadyRemoved);
    }

    [Theory]
    // With nothing applied the old copy stands alone, and with everything applied the new one does. Nothing tells those two
    // apart, so the plan has to be right for both.
    [InlineData(new[] { "offer.pdf" }, 1)]
    // Killed between the addition and the removal.
    [InlineData(new[] { "offer.pdf", "offer.pdf" }, 2)]
    public void ReplacingAFile_ConvergesFromEveryStateTheKillCanLeave(string[] namesNow, int expectedRemovals)
    {
        // The old copy and the new one have the same name, so the names from before do not help. Every copy goes and the file
        // is attached again, which is right from each of these states and safe, because the source is a file on disk.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "offer.pdf" },
            namesNow: namesNow,
            addPaths: new[] { @"C:\x\offer.pdf" },
            removeNames: new[] { "offer.pdf" });

        Assert.Equal(new[] { @"C:\x\offer.pdf" }, plan.PathsToAdd);
        Assert.Equal(expectedRemovals, Assert.Single(plan.Removals).Positions.Count);
    }

    [Fact]
    public void RemovalsAreCountedBeforeAnythingIsAttached()
    {
        // Files are added first, so that a kill in between leaves one twice and none lost. That is right only because
        // Attachments.Add appends, and the plan takes the copies with the lowest index, counted before anything is attached.
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "offer.pdf", "offer.pdf" },
            namesNow: new[] { "offer.pdf", "offer.pdf" },
            addPaths: new[] { @"C:\x\offer.pdf" },
            removeNames: new[] { "offer.pdf" });

        Assert.Equal(2, Assert.Single(plan.Removals).Positions.Count);
    }

    [Fact]
    public void NamesAreMatchedCaseInsensitively_LikeOutlooksOwnAttachmentNames()
    {
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            namesBefore: new[] { "Offer.PDF" },
            namesNow: new[] { "Offer.PDF" },
            addPaths: Array.Empty<string>(),
            removeNames: new[] { "offer.pdf" });

        _ = Assert.Single(Assert.Single(plan.Removals).Positions);
    }

    [Fact]
    public void WithoutAResume_ThePreImageIsTheDraftsOwnCurrentNames()
    {
        // Which names the plan rests on. No test without Outlook reaches the place that asks, and the wrong choice gives no sign.
        DraftAttachmentWork plan = DraftAttachmentPlan.BuildForAttempt(
            null, new[] { "notes.txt" }, new[] { @"C:\x\notes.txt" }, Array.Empty<string>());

        Assert.Equal(new[] { @"C:\x\notes.txt" }, plan.PathsToAdd);
    }

    [Fact]
    public void WithAResume_TheRecordedNamesAreThePreImage()
    {
        DraftAttachmentWork plan = DraftAttachmentPlan.BuildForAttempt(
            new ComDraftUpdateResume(Array.Empty<string>()),
            new[] { "notes.txt" },
            new[] { @"C:\x\notes.txt" },
            Array.Empty<string>());

        Assert.Empty(plan.PathsToAdd);
        Assert.Equal("notes.txt", Assert.Single(plan.AlreadyAttached));
    }

    [Fact]
    public void TheThreadIndexRestored_ComesFromTheRecordWhenThereIsOne()
    {
        // A new title makes Outlook give the draft a new index. A repeat that took the draft's own would restore the new one and
        // still say that the thread is kept.
        Assert.Equal("live", ComDraftUpdateResume.ThreadIndexFor(null, "live"));
        Assert.Equal("live", ComDraftUpdateResume.ThreadIndexFor(new ComDraftUpdateResume(), "live"));
        Assert.Equal(
            "recorded",
            ComDraftUpdateResume.ThreadIndexFor(new ComDraftUpdateResume(null, "recorded", "topic"), "regenerated"));
        Assert.Equal(
            "topic",
            ComDraftUpdateResume.ThreadTopicFor(new ComDraftUpdateResume(null, "recorded", "topic"), "regenerated"));
    }

    // ---------------------------------------------------------------- what identifies a repeat

    [Fact]
    public void TheKey_IsDerivedFromTheRequest_SoTheCallerSuppliesNothing()
    {
        Assert.Equal(KeyFor("hello"), KeyFor("hello"));
    }

    /// <summary>
    /// What a person or an agent can ask of update_draft is in the key, each by its value. Two requests with one key would be
    /// taken for the same one, and the second would finish the first.
    /// </summary>
    [Fact]
    public void AnyChangedArgument_IsANewRequestRatherThanARepeat()
    {
        string Key(
            ComDraftBody? body = null, string? subject = null, string[]? to = null, string[]? cc = null, string[]? bcc = null,
            int? importance = null, bool? receipt = null, ComSignatureOverride? signature = null, string[]? attach = null,
            string[]? remove = null, bool display = true, string draft = DraftId) =>
            DraftUpdateIntents.KeyFor(draft, body, subject, to, cc, bcc, importance, receipt, signature, attach ?? [], remove ?? [], display);

        string[] keys =
        [
            Key(), Key(draft: DraftId + "00"), Key(display: false),
            Key(ComDraftBody.FromText("one")), Key(ComDraftBody.FromText("two")), Key(ComDraftBody.FromHtml("one")),
            Key(subject: "one"), Key(subject: "two"),
            Key(to: ["a@example.com"]), Key(to: ["b@example.com"]), Key(to: ["a@example.com", "b@example.com"]),
            Key(cc: ["a@example.com"]), Key(bcc: ["a@example.com"]),
            Key(importance: 0), Key(importance: 2), Key(receipt: true), Key(receipt: false),
            Key(signature: new ComSignatureOverride("one", @"C:\x\one.htm")), Key(signature: new ComSignatureOverride("two", @"C:\x\one.htm")),
            Key(signature: ComSignatureOverride.NoSignature()),
            Key(attach: [@"C:\x\one.pdf"]), Key(attach: [@"C:\x\two.pdf"]),
            Key(remove: ["one.pdf"]), Key(remove: ["two.pdf"]),
        ];

        Assert.Equal(keys.Length, keys.Distinct(StringComparer.Ordinal).Count());
    }

    [Fact]
    public void TheKey_IsLowercaseHex_PinnedForOneRequest()
    {
        // Computed outside OutlookAI and not by its own code, so that a change of the hex's case shows: the SHA-256, in
        // lowercase hex, of the text KeyFor makes of this request: "entry=00000000AABBCCDD\n",
        // "bodyKind=none\n", "body=0\n", "removeObjects=0\n", "subject=1|Plan\n", "to=1|1\n", "to=a@example.com\n", "cc=0\n",
        // "bcc=0\n", "importance=0\n", "readReceipt=0\n", "signature=0\n", "signaturePath=0\n",
        // "signatureNone=0\n", "attach=1|0\n", "remove=1|0\n", "display=1\n".
        Assert.Equal(
            "852a070f97c680a22f0aec6a5d271cee4b22eaa10c62a53c05f8819b0fc275ea",
            DraftUpdateIntents.KeyFor(
                "00000000AABBCCDD", null, "Plan", new[] { "a@example.com" }, null, null, null, null, null,
                Array.Empty<string>(), Array.Empty<string>(), true));
    }

    [Fact]
    public void AnOmittedRecipientListAndAnEmptyOne_DoNotShareAKey()
    {
        // update_draft reads these as "leave alone" and "clear": with one key for both, one could resume as the other.
        string omitted = DraftUpdateIntents.KeyFor(
            DraftId, null, null, null, null, null, null, null, null,
            Array.Empty<string>(), Array.Empty<string>(), true);
        string empty = DraftUpdateIntents.KeyFor(
            DraftId, null, null, null, Array.Empty<string>(), null, null, null, null,
            Array.Empty<string>(), Array.Empty<string>(), true);

        Assert.NotEqual(omitted, empty);
    }

    [Fact]
    public void ADifferentDraft_IsNeverAResumeEvenWithIdenticalArguments()
    {
        DraftUpdateIntents intents = new DraftUpdateIntents();
        intents.Begin("key", DraftId, new ComDraftUpdateResume());

        Assert.Null(intents.Resume("key", DraftId[..40] + DraftId[40..].Replace('A', 'B')));
        Assert.NotNull(intents.Resume("key", DraftId));
    }

    [Fact]
    public void ACallThatAnswered_LeavesNothingToResume()
    {
        // An identical call is a repeat only while the outcome of the first is unknown. After an answer it is a new update.
        DraftUpdateIntents intents = new DraftUpdateIntents();
        intents.Begin("key", DraftId, new ComDraftUpdateResume());
        intents.Settle("key");

        Assert.Null(intents.Resume("key", DraftId));
    }

    [Fact]
    public void AnyOtherUpdateToTheSameDraft_DropsThePendingPreImage()
    {
        // After another update the draft is not the one that was recorded.
        DraftUpdateIntents intents = new DraftUpdateIntents();
        intents.Begin("first", DraftId, new ComDraftUpdateResume());
        intents.Begin("second", DraftId, new ComDraftUpdateResume());

        Assert.Null(intents.Resume("first", DraftId));
        Assert.NotNull(intents.Resume("second", DraftId));
    }

    [Fact]
    public void ARepeatOfTheSameRequest_KeepsTheORIGINALPreImage()
    {
        // A repeat that is interrupted too can still be resumed from before the first attempt. What the draft holds now is half
        // of an update.
        DraftUpdateIntents intents = new DraftUpdateIntents();
        intents.Begin("key", DraftId, new ComDraftUpdateResume(new[] { "first.txt" }));
        intents.Begin("key", DraftId, new ComDraftUpdateResume(new[] { "second.txt" }));

        ComDraftUpdateResume? resume = intents.Resume("key", DraftId);
        Assert.NotNull(resume);
        Assert.Equal("first.txt", Assert.Single(resume!.AttachmentNamesBefore));
    }

    [Fact]
    public void AStaleIntent_IsNotResumable_BecauseTheUserMayHaveEditedTheDraftSince()
    {
        DateTime now = new DateTime(2026, 8, 19, 3, 0, 0, DateTimeKind.Utc);
        DraftUpdateIntents intents = new DraftUpdateIntents(TimeSpan.FromMinutes(10), () => now);
        intents.Begin("key", DraftId, new ComDraftUpdateResume());
        Assert.NotNull(intents.Resume("key", DraftId));

        now = now.AddMinutes(11);
        Assert.Null(intents.Resume("key", DraftId));
    }

    [Fact]
    public void DiscardingTheDraft_ForgetsItsPendingIntents()
    {
        DraftUpdateIntents intents = new DraftUpdateIntents();
        intents.Begin("key", DraftId, new ComDraftUpdateResume());
        intents.Forget(DraftId);

        Assert.Null(intents.Resume("key", DraftId));
    }

    // ---------------------------------------------------------------- the kill, end to end

    [Fact]
    public void AKilledUpdate_TellsTheCallerToReIssueTheExactCall()
    {
        string message = MailService.DescribeUpdateOutcomeUnknown("Outlook did not respond within 300000 ms.", resumable: true);

        Assert.Contains("UNKNOWN", message, StringComparison.Ordinal);
        Assert.Contains("RE-ISSUE THIS EXACT CALL", message, StringComparison.Ordinal);
        Assert.Contains("not attached twice", message, StringComparison.Ordinal);
        Assert.Contains("Outlook did not respond within 300000 ms.", message, StringComparison.Ordinal);
    }

    [Fact]
    public void AKilledUpdateWithNoRecord_StillSaysDoNotRetry()
    {
        // Without a record there is nothing to finish from, so this says what every killed change says.
        string message = MailService.DescribeUpdateOutcomeUnknown("The Outlook COM host is not connected.", resumable: false);

        Assert.Contains("UNKNOWN", message, StringComparison.Ordinal);
        Assert.Contains("Do NOT simply retry it", message, StringComparison.Ordinal);
        Assert.DoesNotContain("RE-ISSUE", message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheFirstAttempt_RecordsThePreImageBeforeItTouchesAnything()
    {
        // A record written after the call that dies is no record, and only the order of the calls shows that.
        RecordingSession session = new RecordingSession { FailNextUpdate = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, subject: "New subject"));

        Assert.Equal(
            new[] { nameof(IOutlookSession.TryGetMailInfo), nameof(IOutlookSession.TryUpdateDraft) },
            session.Calls);
    }

    [Theory]
    [MemberData(nameof(NotReadyFailures.Names), MemberType = typeof(NotReadyFailures))]
    public async Task AnUpdateOutlookWasNotReadyFor_SaysNothingChanged_AndLeavesNothingToFinish(string why)
    {
        RecordingSession session = new RecordingSession { NextUpdateThrows = () => NotReadyFailures.Create(why) };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => service.UpdateDraft(DraftId, subject: "New subject"));

        Assert.True(result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Equal(NotReadyFailures.Create(why).Message, error.GetProperty("message").GetString());

        session.NextUpdateThrows = null;
        Assert.NotEqual(true, service.UpdateDraft(DraftId, subject: "New subject").Resumed);
        Assert.Null(session.LastResume);
    }

    [Theory]
    [MemberData(nameof(NotReadyFailures.Names), MemberType = typeof(NotReadyFailures))]
    public void ARepeatOfAKilledUpdate_ThatFindsOutlookNotReady_StillHasSomethingToFinish(string why)
    {
        RecordingSession session = new RecordingSession { FailNextUpdate = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));
        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, subject: "New subject"));

        session.FailNextUpdate = false;
        session.NextUpdateThrows = () => NotReadyFailures.Create(why);
        Exception failure = Assert.ThrowsAny<Exception>(() => service.UpdateDraft(DraftId, subject: "New subject"));
        Assert.Equal(why, failure.GetType().Name);

        session.NextUpdateThrows = null;
        Assert.True(service.UpdateDraft(DraftId, subject: "New subject").Resumed);
    }

    [Fact]
    public void ARepeatOfAKilledUpdate_CarriesThePreImageIntoTheComLayer()
    {
        RecordingSession session = new RecordingSession { FailNextUpdate = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, subject: "New subject"));
        Assert.Null(session.LastResume);

        session.FailNextUpdate = false;
        UpdateDraftOutcome outcome = service.UpdateDraft(DraftId, subject: "New subject");

        Assert.NotNull(session.LastResume);
        Assert.Equal(OriginalIndex, session.LastResume!.ConversationIndex);
        Assert.Equal(OriginalTopic, session.LastResume!.ConversationTopic);
        Assert.True(outcome.Resumed);
        Assert.NotNull(outcome.ResumedAdvice);
    }

    [Fact]
    public void AResumeIsOfferedOnlyForTheSameRequest()
    {
        // To finish the earlier request in this one's place would do something nobody asks for now.
        RecordingSession session = new RecordingSession { FailNextUpdate = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, subject: "New subject"));

        session.FailNextUpdate = false;
        _ = service.UpdateDraft(DraftId, subject: "A different subject");

        Assert.Null(session.LastResume);
    }

    [Fact]
    public void AnUpdateThatAnswered_LeavesNoResumeForTheNextIdenticalCall()
    {
        RecordingSession session = new RecordingSession();
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = service.UpdateDraft(DraftId, subject: "New subject");
        _ = service.UpdateDraft(DraftId, subject: "New subject");

        Assert.Null(session.LastResume);
    }

    [Fact]
    public void ANamedRefusal_SettlesTheIntent_BecauseItProvesNothingWasChanged()
    {
        // Every named refusal is decided before anything is written, so there is nothing to finish.
        RecordingSession session = new RecordingSession { UpdateRefusal = "AlreadySent" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = Assert.Throws<DraftRefusedException>(() => service.UpdateDraft(DraftId, subject: "New subject"));

        session.UpdateRefusal = null;
        _ = service.UpdateDraft(DraftId, subject: "New subject");

        Assert.Null(session.LastResume);
    }

    [Fact]
    public void ARefusalBeforeAnythingWasSaved_SaysThisCallChangedNothing_AndWhy()
    {
        // The caller has to hear that nothing was saved, not that the outcome is unknown and the same call has to go again.
        RecordingSession session = new RecordingSession
        {
            UpdateRefusal = OutlookComSession.RevisionFailure(saveStarted: false, ComposeDocument.FloatingDrawingRefusal),
        };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(
            () => service.UpdateDraft(DraftId, subject: "New subject"));
        Assert.Equal("revision_not_applied", refusal.Reason);
        Assert.StartsWith("NOTHING OF THIS CALL WAS SAVED", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("floats beside the text", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", refusal.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(MutationOutcome.Unchanged, refusal.Answer.Outcome);

        session.UpdateRefusal = null;
        _ = service.UpdateDraft(DraftId, subject: "New subject");
        Assert.Null(session.LastResume);
    }

    [Theory]
    [InlineData(false, "COMException 0x80004005", "RevisionNotSaved:COMException 0x80004005")]
    [InlineData(true, "COMException 0x80004005", "COMException 0x80004005")]
    [InlineData(false, "NoWordEditor:COMException 0x80004005", "NoWordEditor:COMException 0x80004005")]
    [InlineData(false, "ActivateFailed:COMException 0x80004005", "ActivateFailed:COMException 0x80004005")]
    [InlineData(false, "SignatureFileMissing", "SignatureFileMissing")]
    [InlineData(false, "NoInspector", "NoInspector")]
    [InlineData(false, StillInTheWindow, StillInTheWindow)]
    public void AFailedRevision_IsUnknownOnlyFromTheSaveOn(bool saveStarted, string error, string expected)
    {
        Assert.Equal(expected, OutlookComSession.RevisionFailure(saveStarted, error));
    }

    [Fact]
    public void AnUnclassifiedComFailure_KeepsTheIntent_BecauseItCanLandPartWayThrough()
    {
        // The one refusal that does not say the draft was left alone. It comes from the catch around the whole sequence, so the
        // body may be saved already, or a file gone.
        RecordingSession session = new RecordingSession { UpdateRefusal = "COMException 0x80004005" };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(
            () => service.UpdateDraft(DraftId, subject: "New subject"));
        Assert.Contains("UNKNOWN", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("Nothing was changed", refusal.Message, StringComparison.Ordinal);

        session.UpdateRefusal = null;
        _ = service.UpdateDraft(DraftId, subject: "New subject");

        Assert.NotNull(session.LastResume);
    }

    [Fact]
    public void ADraftNoStoreCouldOpen_KeepsItsOwnMessageAndLeavesNothingPending()
    {
        // No store opened the draft, so nothing was applied. As an unknown outcome it would have the caller send the call again
        // for an id that leads nowhere.
        RecordingSession session = new RecordingSession { UpdateRefusal = ComErrorTokens.ItemNotFound };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        InvalidOperationException failure = Assert.Throws<InvalidOperationException>(
            () => service.UpdateDraft(DraftId, subject: "New subject"));
        Assert.Contains("could not be opened", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("UNKNOWN", failure.Message, StringComparison.Ordinal);

        session.UpdateRefusal = null;
        _ = service.UpdateDraft(DraftId, subject: "New subject");

        Assert.Null(session.LastResume);
    }

    [Fact]
    public void DiscardingTheDraft_DropsTheResumeOfferThatWouldOutliveIt()
    {
        // The record goes by EntryID, and the id of a discarded draft leads nowhere.
        RecordingSession session = new RecordingSession();
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        // An update that goes through comes first: discard_draft takes only a draft this server made or changed.
        _ = service.UpdateDraft(DraftId, subject: "First");

        session.FailNextUpdate = true;
        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, subject: "Second"));

        session.FailNextUpdate = false;
        _ = service.DiscardDraft(DraftId);
        _ = service.UpdateDraft(DraftId, subject: "Second");

        Assert.Null(session.LastResume);
    }

    [Fact]
    public void AnUpdateThatNeedsNoPreImage_TakesNoExtraReads()
    {
        // A body or a list of recipients written twice is the same, so such an update reads nothing extra.
        RecordingSession session = new RecordingSession();
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = service.UpdateDraft(DraftId, body: "rewritten");

        Assert.DoesNotContain(nameof(IOutlookSession.TryGetMailInfo), session.Calls);
    }

    [Fact]
    public void AttachingAFile_TakesTheAttachmentPreImage()
    {
        // Whether the file is on the draft already cannot be told from the request.
        string path = Path.Combine(_directory, "notes.txt");
        File.WriteAllText(path, "payload");

        RecordingSession session = new RecordingSession { AttachmentNames = new[] { "offer.pdf" } };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        _ = service.UpdateDraft(DraftId, attachments: new[] { path });

        Assert.Contains(nameof(IOutlookSession.SnapshotAttachmentsById), session.Calls);
    }

    /// <summary>
    /// A repeat counts by the names of before which files it still has to add. When one of them is missing, it would take a file that
    /// was always there for the one it was to add, and say so.
    /// </summary>
    [Theory]
    [InlineData(false, "offer.pdf")]
    [InlineData(true, null)]
    public void AKilledUpdate_OfADraftWhoseFilesDidNotAllRead_IsNotToBeRepeatedAsItIs(bool complete, string? there)
    {
        string path = Path.Combine(_directory, "notes.txt");
        File.WriteAllText(path, "payload");
        RecordingSession session = new RecordingSession { FailNextUpdate = true, AttachmentNames = new[] { there }, AttachmentsComplete = complete };
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        OperationOutcomeException unknown = Assert.Throws<OperationOutcomeException>(
            () => service.UpdateDraft(DraftId, attachments: new[] { path }));
        Assert.Contains("Do NOT simply retry it", unknown.Message, StringComparison.Ordinal);

        session.FailNextUpdate = false;
        Assert.Null(service.UpdateDraft(DraftId, attachments: new[] { path }).Resumed);
        Assert.Null(session.LastResume);
    }

    /// <summary>
    /// What is known of the draft from before the killed update is not what it is after another one went through, and a repeat that
    /// went by it would put the difference right a second time.
    /// </summary>
    [Fact]
    public void AnUpdateBetweenTheKilledOneAndItsRepeat_LeavesNothingToFinish()
    {
        string path = Path.Combine(_directory, "notes.txt");
        File.WriteAllText(path, "payload");
        RecordingSession session = new RecordingSession { FailNextUpdate = true };
        using MailService service = new MailService(new DirectGateway(session.AsSession));
        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, attachments: new[] { path }));

        session.FailNextUpdate = false;
        _ = service.UpdateDraft(DraftId, removeObjects: new[] { "picture:1" });
        UpdateDraftOutcome again = service.UpdateDraft(DraftId, attachments: new[] { path });

        Assert.Null(again.Resumed);
        Assert.Null(session.LastResume);
    }

    private static string KeyFor(string body)
    {
        return DraftUpdateIntents.KeyFor(
            DraftId, ComDraftBody.FromText(body), "subject", null, null, null, null, null, null,
            Array.Empty<string>(), Array.Empty<string>(), true);
    }

    /// <summary>
    /// A session that answers the reads, keeps the order it was called in, and when told to ends the update as a killed COM host
    /// does for its caller: a <see cref="TimeoutException"/>, and no word of what was applied.
    /// </summary>
    private sealed class RecordingSession
    {
        private readonly List<string> _calls = new List<string>();

        internal RecordingSession()
        {
            AsSession = ForwardingSession.Create(Handle, defaultsForTheRest: true);
        }

        internal IOutlookSession AsSession { get; }

        /// <summary>Ends the next update as a killed COM host does.</summary>
        internal bool FailNextUpdate { get; set; }

        /// <summary>What the next update ends with before Outlook has it, or null.</summary>
        internal Func<Exception>? NextUpdateThrows { get; set; }

        /// <summary>COM-side refusal token to answer the update with, instead of a result.</summary>
        internal string? UpdateRefusal { get; set; }

        /// <summary>The names of the files on the draft; null for one that gives none.</summary>
        internal IReadOnlyList<string?> AttachmentNames { get; set; } = Array.Empty<string>();

        /// <summary>Whether Outlook gave every file of the draft.</summary>
        internal bool AttachmentsComplete { get; set; } = true;

        /// <summary>The resume argument the last update was handed.</summary>
        internal ComDraftUpdateResume? LastResume { get; private set; }

        internal IReadOnlyList<string> Calls
        {
            get
            {
                lock (_calls)
                {
                    return _calls.ToList();
                }
            }
        }

        private static ComDraftInfo Snapshot()
        {
            return new ComDraftInfo(
                DraftId, "Work", "store-work", "Drafts", "folder-drafts", "A subject",
                "someone@example.com", OriginalIndex, "conv-1", Array.Empty<ComRecipientInfo>(), OriginalTopic);
        }

        private object? Handle(MethodInfo method, object?[]? args)
        {
            lock (_calls)
            {
                _calls.Add(method.Name);
            }

            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());

                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryGetMailInfo):
                    return Snapshot();
                case nameof(IOutlookSession.SnapshotAttachmentsById):
                    args![^1] = AttachmentsComplete;
                    return AttachmentNames.Select((n, i) => new ComAttachmentInfo(i + 1, n, 10L)).ToList();
                case nameof(IOutlookSession.TryDiscardDraft):
                    return new ComDraftDiscardResult(DraftId, DraftId, "Work", "Drafts", "Deleted Items", "A subject");
                case nameof(IOutlookSession.TryUpdateDraft):
                    if (NextUpdateThrows != null)
                    {
                        throw NextUpdateThrows();
                    }

                    LastResume = ProxyArgs.Of(method, args, "resume") as ComDraftUpdateResume;
                    if (FailNextUpdate)
                    {
                        throw new TimeoutException("Outlook did not respond to 'TryUpdateDraft' within 300000 ms.");
                    }

                    if (UpdateRefusal != null)
                    {
                        ProxyArgs.SetOut(method, args, "error", UpdateRefusal);
                        return null;
                    }

                    return new ComDraftUpdateResult(
                        Snapshot(), new[] { "subject" }, Array.Empty<string>(),
                        AttachmentNames.Select((n, i) => new ComAttachmentInfo(i + 1, n, 10L)).ToList(),
                        Array.Empty<string>(), Array.Empty<string>(), Array.Empty<string>(),
                        false, false, false, null, false, null, true);
                default:
                    return null;
            }
        }
    }
}
