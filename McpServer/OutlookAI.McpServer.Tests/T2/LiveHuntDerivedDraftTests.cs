// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// THE HUNT'S VARIANTS (runbook section 4.15; the coordinator's direction of 2026-11-18, option (b)): which part of
/// making a reply or a forward the crash of OUTLOOK.EXE in mso40uiwin32client.dll needs. Seven crashes that day came
/// while the product made a reply or a forward in an Outlook with its main window up - at the creator's call, or at
/// the "Message" form page of the re-opened draft - and the new drafts the same tests made never crashed. Each variant
/// makes derived drafts in a loop for the leg's minutes, or until Outlook ends, a reply and a forward by turns from one
/// mail the leg sent the hub itself, and writes one attempt line a draft, so a run says how many came before a crash:
/// <list type="bullet">
/// <item>ProductLoop, the control: the product's reply_draft and forward_draft in the runner's windowed Outlook, its
/// main window as Outlook opened it, on the Inbox the source mail is in.</item>
/// <item>OtherFolder: the same, the main window moved to the Calendar first, so no mail of the Inbox is on screen.</item>
/// <item>NoWindow: the same in an Outlook that COM started, with no window - the windowed one ended first, after the
/// source was sent. The product loads Word unseen through that Outlook's first draft.</item>
/// <item>NoFormPage: a reply or forward made by the object model and saved, re-opened by its EntryID, its editor read
/// and edited and the inspector closed with olSave - the direct route without the "Message" form page the product added
/// until 2026-12-28, and without what the product does instead, changing the open mail before the close; so the edit is
/// not kept (B2), which nothing here needs.</item>
/// <item>BareCreators: Reply() or Forward() on the source, and what it returned released unsaved.</item>
/// <item>PersonTyping: the product's drafts while a compose window stays open on screen - a new mail or a reply, by
/// turns - with a line typed into it before each of them: a person writing in Outlook while an agent drafts.</item>
/// <item>ColdStarts: Outlook ended and started with no window again and again, the product's reply and forward in
/// each - the one place the product loads Word itself, through its first draft in an Outlook with no window.</item>
/// <item>AgentLoop: the product's drafts the way an agent makes them, a cycle of reply_draft, update_draft of that reply
/// and forward_draft, in the runner's windowed Outlook (the coordinator's direction of 2026-12-15).</item>
/// </list>
/// With <see cref="HuntPlan.ReadsAfter"/> every draft the loop makes or revises is re-opened at once and its editor read
/// directly, the inspector never activated - the way the live tests read drafts since 2026-11-20, never promoted.
/// With <see cref="HuntPlan.NamesSignature"/> every one of the product's drafts names the leg's test signature, made
/// for the leg and deleted after it (rule 6; the fixture's snapshots prove the rest of the folder and every signature
/// setting untouched), and each attempt line says whether the product applied it and whether the direct read found it.
/// With <see cref="HuntPlan.UpdatesBodyOnly"/> AgentLoop's update changes only the body and names no signature, as
/// update_draft's description tells an agent to, so the signature is inserted by the reply and the forward alone; with
/// <see cref="HuntPlan.SignatureWithoutPicture"/> the test signature has no picture (runbook 4.15, question 7 (a)).
/// Every <see cref="ReadingsEvery"/> drafts, and at the leg's start and end, a line reads the hub's Deleted Items,
/// Outlook's memory and handles and its open inspectors, for the slowdown from leg to leg.
/// With <see cref="HuntPlan.ShowsEach"/> every draft comes after a compose window shown and closed - a reply or forward
/// the object model made, promoted the product's own way and closed discarding - as the typed-text tests do before each
/// of the product's drafts; the loops without it make no window at all. With <see cref="HuntPlan.DisplaysEach"/> the
/// product opens each of its drafts on screen, as the draft tools do by default, and the loop closes it as the person would.
/// Gated twice: it runs only in a run that selects the compose collection alone (<see cref="Q149RunGate"/>), and only
/// when the hunt's suite script named a variant (<see cref="HuntPlan.VariantVariable"/>); anywhere else it writes a
/// NOT RUN line and makes nothing. Every draft is the hub's, carries the tag and this run's marker, and is deleted by
/// its EntryID through the tested helper as soon as it is made; the fixture's teardown sweeps whatever is left.
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveHuntDerivedDraftTests
{
    /// <summary>olFolderCalendar.</summary>
    private const int CalendarFolder = 9;

    /// <summary>How long a draft that failed the way a dying Outlook fails waits for the process to end - a debugger
    /// writing its full dump holds Outlook still first, for tens of seconds.</summary>
    private static readonly TimeSpan GoingWait = TimeSpan.FromSeconds(90);

    /// <summary>How long any other failed draft looks for the process to end before the loop goes on.</summary>
    private static readonly TimeSpan FailureWait = TimeSpan.FromSeconds(3);

    /// <summary>How many drafts apart the loop takes its readings (<see cref="Readings"/>).</summary>
    private const int ReadingsEvery = 100;

    /// <summary>The first cycle's steps: a signature missing among them stops the leg, which would hunt nothing it was asked to.</summary>
    private const int FirstCycle = 3;

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveHuntDerivedDraftTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private Q149Run Run => _fixture.Run;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "LocalSignatures")]
    public void Hunt_DerivedDraftsUntilTheLegEndsOrOutlookDoes()
    {
        HuntPlan? plan = HuntPlan.Parse(
            Environment.GetEnvironmentVariable(HuntPlan.VariantVariable),
            Environment.GetEnvironmentVariable(HuntPlan.LegMinutesVariable),
            Environment.GetEnvironmentVariable(HuntPlan.ShowEachVariable),
            out string? why)?.WithPromoteAfter(Environment.GetEnvironmentVariable(HuntPlan.PromoteAfterVariable), out why)
            ?.WithReleaseAfterClose(Environment.GetEnvironmentVariable(HuntPlan.ReleaseAfterCloseVariable), out why)
            ?.WithDisplay(Environment.GetEnvironmentVariable(HuntPlan.DisplayVariable), out why)
            ?.WithReadAfter(Environment.GetEnvironmentVariable(HuntPlan.ReadAfterVariable), out why)
            ?.WithSignature(Environment.GetEnvironmentVariable(HuntPlan.SignatureVariable), out why)
            ?.WithUpdateBodyOnly(Environment.GetEnvironmentVariable(HuntPlan.UpdateBodyOnlyVariable), out why)
            ?.WithSignatureWithoutPicture(Environment.GetEnvironmentVariable(HuntPlan.SignatureWithoutPictureVariable), out why)
            ?.WithKeepReplyOpen(Environment.GetEnvironmentVariable(HuntPlan.KeepReplyOpenVariable), out why)
            ?.WithOpenInOutlook(Environment.GetEnvironmentVariable(HuntPlan.OpenInOutlookVariable), out why);
        if (plan == null)
        {
            _output.WriteLine("NOT RUN: " + why + ".");
            return;
        }

        if (!_fixture.Begin(_output))
        {
            return;
        }

        // The source is sent and arrives in an Outlook with its window up - the runner's, or one started the way a
        // user starts it - in every variant: a window-less Outlook is had only after it.
        LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
        if (plan.Maker == HuntMaker.None)
        {
            // The CalendarOnly step: the main window moved, said, and nothing made.
            using Q149OutlookClient mover = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
            Q149Attempt step = new(plan.Cell + "-outlook", 0);
            step.Set("moved", MoveMainWindowToTheCalendar(mover)).Set("mainWindow", DescribeMainWindow(mover)).Set("visibleWindows", WindowProbe.VisibleOutlookWindows().Count);
            Run.Write(step);
            return;
        }

        string sourceEntryId = Q149Drafts.SeedSelfSentSource(Run, "hunt-source", out _);

        // The leg's test signature, when the plan names one: through the tested helper, under the prefix rule 6 allows
        // and nothing else, deleted when the leg ends however it ends. The fixture's snapshots, taken before the
        // collection, prove the rest of the Signatures folder and every signature setting untouched after it.
        using TestSignature? signature = plan.NamesSignature ? TestSignature.Create(Run.Marker, withPicture: !plan.SignatureWithoutPicture) : null;
        if (plan.ColdStarts)
        {
            HuntColdStarts(plan, sourceEntryId, signature);
            return;
        }

        if (plan.Windowless)
        {
            _fixture.ReleaseService();
            LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        }

        // Window-less, this client's Outlook.Application starts OUTLOOK.EXE with -Embedding, and holds it up for the leg.
        // Released after the asserts, quietly: a release that met the crashed Outlook must not hide what the leg found.
        Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: plan.Windowless);
        try
        {
            Hunt(plan, client, sourceEntryId, signature);
        }
        finally
        {
            try
            {
                client.Dispose();
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
            {
                Run.Log("hunt: the probe client's release failed (" + ex.GetType().Name + ") - its Outlook had ended");
            }
        }
    }

    /// <summary>
    /// One leg: the variant's main window, then drafts until the leg's minutes are up or Outlook ends - each of the
    /// product's naming <paramref name="signature"/> when there is one.
    /// </summary>
    private void Hunt(HuntPlan plan, Q149OutlookClient client, string sourceEntryId, TestSignature? signature)
    {
        IReadOnlyList<int> pids = LiveOutlookRestart.OutlookProcessIds();
        Assert.True(pids.Count == 1, "hunt: not exactly one OUTLOOK.EXE before the first draft (" + pids.Count.ToString(CultureInfo.InvariantCulture) + ")");
        int pid = pids[0];
        string storeId = Q149Drafts.HubStoreId(Run, client);

        Q149Attempt start = new(plan.Cell + "-outlook", 0);
        string? commandLine = Q149Native.TryReadCommandLine(pid);
        start.Set("pid", pid)
            .Set("embedding", commandLine == null ? null : commandLine.Contains("Embedding", StringComparison.OrdinalIgnoreCase))
            .Set("legMinutes", plan.LegMinutes)
            .Set("maker", plan.Maker.ToString())
            .Set("showsEach", plan.ShowsEach)
            .Set("typesEach", plan.TypesEach)
            .Set("promotesAfter", plan.PromotesAfter)
            .Set("releasesAfterClose", plan.ReleasesAfterClose)
            .Set("displaysEach", plan.DisplaysEach)
            .Set("readsAfter", plan.ReadsAfter)
            .Set("agentCycle", plan.AgentCycle)
            .Set("namesSignature", signature != null)
            .Set("updatesBodyOnly", plan.UpdatesBodyOnly)
            .Set("signatureWithoutPicture", plan.SignatureWithoutPicture)
            .Set("keepsReplyOpen", plan.KeepsReplyOpen)
            .Set("opensReplyInOutlook", plan.OpensReplyInOutlook);

        // Which add-in this Outlook runs: the commit a run with -WithAddIn installed, by the mark it leaves, and whether
        // Outlook has OutlookAI's add-in connected - it can turn an add-in off after a slow start, under the debugger say,
        // and then a leg with no crash says nothing of the add-in.
        start.Set("testedAddIn", TestedAddIn()).Set("addIn", AddInState(client));
        if (plan.ShowsCalendar)
        {
            start.Set("moved", MoveMainWindowToTheCalendar(client));
        }

        start.Set("mainWindow", DescribeMainWindow(client)).Set("visibleWindows", WindowProbe.VisibleOutlookWindows().Count);

        // KeepsReplyOpen: the frames Outlook has before the first draft - its Explorer's - so that the frames beside them
        // are the compose windows (Explorer and Inspector share the class rctrl_renwnd32).
        HashSet<IntPtr> explorers = LiveComposeProbe.FrameSnapshot();
        start.Set("explorerFrames", DescribeFrames(Q149Native.OutlookTopWindows().Where(w => explorers.Contains(w.Handle))));
        Readings(start, client, pid);

        // Which thread of this process is which, by id: a crash dump names the thread whose release Outlook was running
        // (runbook 4.15), and these lines - here, at a failure that says Outlook is going, and in the summary - name it.
        start.Set("probeClientThread", client.Run((app, ns) => Q149Native.GetCurrentThreadId()))
            .Set("testHostThreads", Q149Native.NamedThreadsOfThisProcess());

        // The guest's time as the leg's stopwatch starts, so each attempt's second maps to the times the store gives its
        // items - what the census before the sweep compares the newest item it finds with (LiveQ149Fixture).
        start.Set("legStartedUtc", DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture));
        Run.Write(start);

        // The drafts' own allowlist, under the run's marker: the fixture's holds the source alone, so its teardown does
        // not delete by EntryID every draft this leg already deleted - the tag sweep after it finds any that were left.
        // After a crash it looks them up, read-only, through Run.LoopDrafts.
        Q149Run drafts = new(Run.Settings, Run.Marker, _output.WriteLine);
        drafts.Allow(sourceEntryId);
        Stopwatch leg = Stopwatch.StartNew();
        TimeSpan budget = TimeSpan.FromMinutes(plan.LegMinutes);
        PersonWindow? person = null;
        int personWindows = 0;
        int made = 0;
        int failed = 0;
        int failedInARow = 0;
        int replies = 0;
        int updates = 0;
        int forwards = 0;
        int readsAfter = 0;
        int signedDrafts = 0;
        int signedUpdates = 0;
        int signatureReads = 0;
        int unsigned = 0;
        int bodyOnlyUpdates = 0;
        int signatureKept = 0;
        int signatureLost = 0;
        bool unsignedInTheFirstCycle = false;
        int updatesWithWindowOpen = 0;
        int windowsReplacedByUpdates = 0;
        int windowsClosedAfterUpdates = 0;
        int updatesLeavingTwoWindows = 0;
        int repliesOpenedInOutlook = 0;
        bool windowMissingInTheFirstCycle = false;
        bool alive = true;

        // AgentLoop keeps each cycle's reply for the update after it, and deletes it once updated.
        string? agentReply = null;
        for (int i = 1; leg.Elapsed < budget; i++)
        {
            string kind = plan.AgentCycle ? HuntPlan.AgentStep(i) : (i % 2 == 0 ? "forward" : "reply");
            bool forward = kind == "forward";
            Q149Attempt attempt = new(plan.Cell, i);
            attempt.Set("kind", kind).Set("pid", pid);
            Stopwatch one = Stopwatch.StartNew();
            string? entryId = null;
            string? updatedFrom = null;
            string? failure = null;
            bool going = false;

            // Set by the step that made a draft or an update, when the leg names a signature: what the product said of it.
            bool madeOne = false;
            bool? openedInOutlook = null;
            bool? signatureApplied = null;
            string? signatureError = null;
            try
            {
                if (plan.KeepsAWindowOpen)
                {
                    if (person == null)
                    {
                        personWindows++;
                        person = PersonWindow.Open(this, drafts, client, sourceEntryId, storeId, newMail: personWindows % 2 == 1, personWindows);
                    }

                    attempt.Set("personWindow", personWindows).Set("personKind", person.Kind);
                    person.Type(client, "Person line " + i.ToString(CultureInfo.InvariantCulture));
                }

                if (plan.ShowsEach)
                {
                    ShowAndClose(drafts, client, sourceEntryId, storeId, forward, i, attempt, plan.TypesEach, plan.ReleasesAfterClose);
                }

                if (kind == "update")
                {
                    if (agentReply == null)
                    {
                        attempt.Set("skipped", "no reply to update: the cycle's reply failed");
                    }
                    else
                    {
                        // Whatever the update does, its own outcome decides what is deleted after it.
                        updatedFrom = agentReply;
                        agentReply = null;

                        // KeepsReplyOpen: the reply's window, which the product displayed, is still open as the update
                        // comes - the tools' default flow. The compose frames by handle before the update and after it say
                        // whether the update kept that window, replaced it or left a second; numbers only, never a title.
                        IReadOnlyList<Q149Native.TopWindow>? framesBefore = null;
                        if (plan.KeepsReplyOpen)
                        {
                            framesBefore = ComposeFrames(explorers);
                            attempt.Set("framesBefore", DescribeFrames(framesBefore));
                            if (framesBefore.Any(w => w.Visible))
                            {
                                updatesWithWindowOpen++;
                            }
                            else
                            {
                                windowMissingInTheFirstCycle = windowMissingInTheFirstCycle || i <= FirstCycle;
                            }
                        }

                        // Body only: no signature named, so the product keeps the one the reply carries - what the
                        // tool's description tells an agent to do.
                        UpdateDraftOutcome updated = ProductUpdate(updatedFrom, i, plan.DisplaysEach, plan.UpdatesBodyOnly ? null : signature?.Name);
                        if (framesBefore != null)
                        {
                            IReadOnlyList<Q149Native.TopWindow> framesAfter = ComposeFrames(explorers);
                            attempt.Set("framesAfter", DescribeFrames(framesAfter));
                            windowsReplacedByUpdates += FramesReplaced(framesBefore, framesAfter) ? 1 : 0;
                        }

                        entryId = string.IsNullOrEmpty(updated.EntryId) ? updatedFrom : updated.EntryId;
                        signatureApplied = updated.SignatureApplied;
                        signatureError = updated.SignatureApplied == true ? null : updated.SignatureReason;
                        madeOne = true;
                        attempt.Set("entryIdKept", string.Equals(entryId, updatedFrom, StringComparison.OrdinalIgnoreCase));
                        if (plan.UpdatesBodyOnly)
                        {
                            bodyOnlyUpdates++;
                            attempt.Set("updateNamedSignature", false)
                                .Set("changed", updated.Changed == null ? null : string.Join(",", updated.Changed))
                                .Set("signatureRemoved", updated.SignatureRemoved);
                        }

                        updates++;
                        made++;
                        failedInARow = 0;
                    }
                }
                else
                {
                    // OpensReplyInOutlook: the reply made with display off, and shown by open_in_outlook just below.
                    bool opensInOutlook = plan.OpensReplyInOutlook && kind == "reply";
                    if (plan.Maker == HuntMaker.Product)
                    {
                        DraftOutcome outcome = ProductDraftOutcome(sourceEntryId, forward, i, plan.DisplaysEach && !opensInOutlook, signature?.Name);
                        entryId = outcome.EntryId;
                        signatureApplied = outcome.SignatureApplied;
                        signatureError = outcome.SignatureApplied == true ? null : outcome.SignatureError ?? outcome.SignatureReason;
                    }
                    else
                    {
                        entryId = plan.Maker == HuntMaker.NoFormPage
                            ? DirectWithoutTheFormPage(drafts, client, sourceEntryId, storeId, forward, i, attempt)
                            : BareCreator(client, sourceEntryId, storeId, forward);
                    }

                    madeOne = true;
                    made++;
                    if (forward)
                    {
                        forwards++;
                    }
                    else
                    {
                        replies++;
                    }

                    failedInARow = 0;
                    if (opensInOutlook && entryId != null)
                    {
                        // The product's own open_in_outlook on the reply it just made: a window by the item's EntryID, by a
                        // call of its own, which the cycle's update then finds open. The reply is the step's already, so
                        // an open that throws still has it updated or deleted, and leaves this false for the failure's line.
                        openedInOutlook = false;
                        openedInOutlook = ProductOpenInOutlook(entryId);
                        attempt.Set("openedInOutlook", openedInOutlook);
                        repliesOpenedInOutlook += openedInOutlook == true ? 1 : 0;
                    }
                }
            }
            catch (Exception ex) when (IsStepFailure(ex))
            {
                // open_in_outlook reports a failure as an OperationOutcomeException, an InvalidOperationException: named.
                if (openedInOutlook == false)
                {
                    attempt.Set("openedInOutlook", false);
                }

                failed++;
                failedInARow++;
                failure = Describe(ex);
                going = HuntPlan.SaysOutlookIsGoing(failure) || LiveOutlookRestart.IsSessionGone(ex) || ex is OutlookUnavailableException;
                attempt.Set("failure", Q149Com.Failure(ex)).Set("failureSaysOutlookIsGoing", going);
                if (going)
                {
                    attempt.Set("testHostThreads", Q149Native.NamedThreadsOfThisProcess());
                }
            }

            attempt.Set("ms", one.ElapsedMilliseconds).Set("made", made).Set("atSecond", (long)leg.Elapsed.TotalSeconds);

            // In memory only: after a crash the fixture's teardown looks each of the leg's drafts up by its EntryID, to say
            // which the store still has whatever its folders' tables list (LiveQ149Fixture, question 7 (a), point 6).
            Run.RecordLoopDraft(entryId);
            bool bodyOnly = kind == "update" && plan.UpdatesBodyOnly;
            if (signature != null && madeOne && !bodyOnly)
            {
                // What the product said of the signature the step named: applied, or why not.
                attempt.Set("signatureApplied", signatureApplied);
                if (signatureApplied == true)
                {
                    signedUpdates += kind == "update" ? 1 : 0;
                    signedDrafts += kind == "update" ? 0 : 1;
                }
                else
                {
                    unsigned++;
                    unsignedInTheFirstCycle = unsignedInTheFirstCycle || i <= FirstCycle;
                    attempt.Set("signatureError", signatureError ?? "none given");
                }
            }

            if (entryId != null && plan.KeepsReplyOpen && kind == "reply")
            {
                // Left open for the cycle's update, which an agent's next call is; closed after it. OpensReplyInOutlook:
                // the window open_in_outlook opened, when it did.
                attempt.Set("windowKeptOpen", !plan.OpensReplyInOutlook || openedInOutlook == true);
            }
            else if (plan.DisplaysEach && (entryId != null || (plan.KeepsReplyOpen && kind == "update" && updatedFrom != null)))
            {
                // As the person the product opened it for: the compose window closed, discarding nothing the product saved.
                // After an update with the reply's window kept open, every window on the draft: one when the update kept or
                // replaced the reply's window, two when it left a second beside it.
                try
                {
                    if (plan.KeepsReplyOpen && kind == "update")
                    {
                        int closed = CloseEveryDisplayed(client, entryId ?? updatedFrom!, updatedFrom);
                        windowsClosedAfterUpdates += closed;
                        updatesLeavingTwoWindows += closed > 1 ? 1 : 0;
                        attempt.Set("displayedClosedCount", closed);
                    }
                    else
                    {
                        attempt.Set("displayedClosed", CloseDisplayed(client, entryId!));
                    }
                }
                catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
                {
                    attempt.Set("displayedCloseFailure", Q149Com.Failure(ex));
                    failure ??= Describe(ex);
                    going = going || HuntPlan.SaysOutlookIsGoing(failure) || LiveOutlookRestart.IsSessionGone(ex);
                }
            }

            if (entryId != null && plan.PromotesAfter)
            {
                // PROMOTED ON PURPOSE: re-opened, promoted, closed discarding, as the typed-text tests read every draft of
                // the product's until 2026-11-20 - the step the crash needs, which this reproduces (runbook 4.15).
                try
                {
                    (_, string? promoted) = Q149Editor.ReadLookOfPromoted(drafts, client, entryId, storeId, readLayout: false);
                    attempt.Set("promotedAfter", promoted == "layout not read (ablation)" ? "promoted" : promoted);
                }
                catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
                {
                    attempt.Set("promoteAfterFailure", Q149Com.Failure(ex));
                    failure ??= Describe(ex);
                    going = going || HuntPlan.SaysOutlookIsGoing(failure) || LiveOutlookRestart.IsSessionGone(ex);
                }
            }

            if (entryId != null && plan.ReadsAfter)
            {
                // READ DIRECTLY, NEVER PROMOTED: re-opened, its editor read with the inspector never activated, Word's
                // layout walked, closed discarding - the way the live tests read every draft since 2026-11-20. A suite run
                // crashed Outlook that way on 2026-12-15 with nothing promoted, as far as it recorded (runbook 4.15).
                try
                {
                    (List<WordParagraphLook>? look, string? readFailure) = Q149Editor.ReadLookOf(drafts, client, entryId, storeId, readLayout: true);
                    if (readFailure == null)
                    {
                        readsAfter++;
                    }

                    attempt.Set("readAfter", readFailure ?? "read");
                    if (signature != null && look != null)
                    {
                        // The signature as Word lays the stored draft out: its marker in one of the paragraphs.
                        bool found = look.Exists(p => p.Text.Contains(signature.BodyMarker, StringComparison.Ordinal));
                        signatureReads += found ? 1 : 0;
                        attempt.Set("signatureRead", found);
                        if (bodyOnly && madeOne)
                        {
                            // A body-only update names no signature: whether the one the reply had is still there.
                            signatureKept += found ? 1 : 0;
                            signatureLost += found ? 0 : 1;
                        }
                    }
                }
                catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
                {
                    attempt.Set("readAfterFailure", Q149Com.Failure(ex));
                    failure ??= Describe(ex);
                    going = going || HuntPlan.SaysOutlookIsGoing(failure) || LiveOutlookRestart.IsSessionGone(ex);
                }
            }

            if (entryId != null && plan.AgentCycle && kind == "reply")
            {
                // Kept for the cycle's update, which deletes it.
                agentReply = entryId;
            }
            else if (entryId != null)
            {
                Delete(entryId, attempt);
            }

            if (updatedFrom != null && !string.Equals(entryId, updatedFrom, StringComparison.OrdinalIgnoreCase))
            {
                // The update failed, or left the reply under another EntryID: the reply it was given goes too.
                Delete(updatedFrom, attempt);
            }

            alive = failure == null ? Alive(pid) : StaysAlive(pid, going ? GoingWait : FailureWait);
            attempt.Set("outlookAlive", alive).Set("visibleWindows", WindowProbe.VisibleOutlookWindows().Count);
            if (alive && i % ReadingsEvery == 0)
            {
                // After the step's draft is read and deleted, never between a draft and its read.
                Readings(attempt, client, pid);
            }

            if (person != null && alive && i % HuntPlan.DraftsPerOpenWindow == 0)
            {
                attempt.Set("personClosed", person.CloseAndDelete(client));
                person = null;
            }

            Run.Write(attempt);
            if (HuntPlan.StopsAfter(alive, failedInARow) || unsignedInTheFirstCycle || windowMissingInTheFirstCycle)
            {
                break;
            }
        }

        if (person != null && alive)
        {
            person.CloseAndDelete(client);
        }

        Q149Attempt end = new(plan.Cell + "-summary", 0);
        if (agentReply != null && alive)
        {
            // The leg ended between a cycle's reply and its update: its minutes were up, or the reply's signature was missing.
            if (plan.KeepsReplyOpen)
            {
                try
                {
                    end.Set("displayedClosedAtTheEnd", CloseEveryDisplayed(client, agentReply, null));
                }
                catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
                {
                    end.Set("displayedCloseFailure", Q149Com.Failure(ex));
                }
            }

            Delete(agentReply, end);
        }

        end.Set("made", made).Set("failed", failed).Set("outlookEnded", !alive).Set("seconds", (long)leg.Elapsed.TotalSeconds).Set("pid", pid)
            .Set("replies", replies).Set("updates", updates).Set("forwards", forwards).Set("readsAfter", readsAfter)
            .Set("namesSignature", signature != null).Set("updatesBodyOnly", plan.UpdatesBodyOnly).Set("signatureWithoutPicture", plan.SignatureWithoutPicture)
            .Set("keepsReplyOpen", plan.KeepsReplyOpen).Set("opensReplyInOutlook", plan.OpensReplyInOutlook)
            .Set("endedUtc", DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture))
            .Set("testHostThreads", Q149Native.NamedThreadsOfThisProcess());
        if (signature != null)
        {
            end.Set("signedDrafts", signedDrafts).Set("signedUpdates", signedUpdates).Set("signatureReads", signatureReads).Set("unsigned", unsigned);
        }

        if (plan.UpdatesBodyOnly)
        {
            end.Set("bodyOnlyUpdates", bodyOnlyUpdates);
            if (plan.ReadsAfter)
            {
                end.Set("signatureKeptByUpdates", signatureKept).Set("signatureLostByUpdates", signatureLost);
            }
        }

        if (plan.KeepsReplyOpen)
        {
            end.Set("updatesWithWindowOpen", updatesWithWindowOpen).Set("windowsReplacedByUpdates", windowsReplacedByUpdates)
                .Set("windowsClosedAfterUpdates", windowsClosedAfterUpdates).Set("updatesLeavingTwoWindows", updatesLeavingTwoWindows);
        }

        if (plan.OpensReplyInOutlook)
        {
            end.Set("repliesOpenedInOutlook", repliesOpenedInOutlook);
        }

        if (alive)
        {
            end.Set("mainWindow", DescribeMainWindow(client)).Set("addIn", AddInState(client));
            Readings(end, client, pid);
        }

        Run.Write(end);
        Assert.True(alive, "hunt: OUTLOOK.EXE " + pid.ToString(CultureInfo.InvariantCulture) + " ended after " + made.ToString(CultureInfo.InvariantCulture)
            + " derived draft(s) of variant " + plan.Variant + " in " + ((long)leg.Elapsed.TotalSeconds).ToString(CultureInfo.InvariantCulture) + " s - the crash the hunt is for; its dumps are the run's");
        Assert.True(failedInARow < HuntPlan.MostFailuresInARow, "hunt: " + failedInARow.ToString(CultureInfo.InvariantCulture) + " drafts in a row failed with Outlook still running - the attempt lines say how");
        Assert.True(
            unsigned == 0,
            "hunt: " + unsigned.ToString(CultureInfo.InvariantCulture) + " of the product's " + made.ToString(CultureInfo.InvariantCulture)
                + " drafts and updates came back without the signature they named" + (unsignedInTheFirstCycle ? ", in the first cycle too, so the leg stopped there" : string.Empty)
                + " - the attempt lines say which, and why");
        Assert.False(
            windowMissingInTheFirstCycle,
            "hunt: an update of the first cycle came with no window open on its reply, so the leg stopped there - the arm did not keep it open; the attempt's framesBefore says what Outlook had");
        Assert.True(
            signatureLost == 0,
            "hunt: " + signatureLost.ToString(CultureInfo.InvariantCulture) + " of the " + bodyOnlyUpdates.ToString(CultureInfo.InvariantCulture)
                + " body-only updates left the draft without the signature its reply had, as the direct read found it - the attempt lines say which");
    }

    /// <summary>
    /// The product's own reply_draft or forward_draft of the source, display off - or on, the tools' default, with
    /// <paramref name="display"/> - naming <paramref name="signature"/>, or none, and its whole outcome: whether the
    /// product promoted the draft's compose surface among it, and whether it applied the signature.
    /// </summary>
    private DraftOutcome ProductDraftOutcome(string sourceEntryId, bool forward, int i, bool display = false, string? signature = null)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, forward ? "hunt forward_draft" : "hunt reply_draft");
        string text = "Hunt " + (forward ? "forward " : "reply ") + i.ToString(CultureInfo.InvariantCulture) + " " + Run.Marker;
        return forward
            ? _fixture.Service.ForwardDraft(sourceEntryId, text, to: Run.Hub, display: display, signature: signature)
            : _fixture.Service.ReplyDraft(sourceEntryId, text, replyAll: false, display: display, signature: signature);
    }

    /// <summary>
    /// OpensReplyInOutlook: the product's own open_in_outlook on the cycle's reply, which it made with display off - a
    /// visible window, opened by the item's EntryID (<c>MailItem.Display</c>). Whether the product said it displayed it;
    /// never the subject it answers with.
    /// </summary>
    private bool ProductOpenInOutlook(string entryId)
    {
        // open_in_outlook is classed as a write (ComSessionOperations): Display() can mark an item read.
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "hunt open_in_outlook");
        return _fixture.Service.OpenInOutlook(entryId).Displayed;
    }

    /// <summary>
    /// AgentLoop: the product's own update_draft of the cycle's reply - its body replaced, display off, or on with
    /// <paramref name="display"/> - naming <paramref name="signature"/> when there is one, which with the signature the
    /// reply already carries replaces that region (<c>ComposeDocument.ApplySignature</c>), so the update inserts it too.
    /// </summary>
    private UpdateDraftOutcome ProductUpdate(string replyEntryId, int i, bool display = false, string? signature = null)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "hunt update_draft");
        string text = "Hunt update " + i.ToString(CultureInfo.InvariantCulture) + " " + Run.Marker;
        return _fixture.Service.UpdateDraft(replyEntryId, body: text, signature: signature, display: display);
    }

    /// <summary>
    /// The readings the slowdown from leg to leg is looked at by (the coordinator's note of 2026-12-15, on 1,637, 1,024
    /// and 705 calls in three legs of one Outlook): how many items the hub's Deleted Items holds - every draft the loop
    /// deletes goes there until the leg's sweep - Outlook's working set, private bytes and handles, read through
    /// System.Diagnostics, and how many inspectors Outlook has open. A reading that fails is said, and stops nothing.
    /// </summary>
    private void Readings(Q149Attempt attempt, Q149OutlookClient client, int pid)
    {
        try
        {
            using Process outlook = Process.GetProcessById(pid);
            attempt.Set("outlookWorkingSetMB", outlook.WorkingSet64 / (1024 * 1024))
                .Set("outlookPrivateMB", outlook.PrivateMemorySize64 / (1024 * 1024))
                .Set("outlookHandles", outlook.HandleCount);
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception)
        {
            attempt.Set("processReadingFailure", ex.GetType().Name);
        }

        try
        {
            (int deletedItems, int inspectors) = Q149Drafts.HubDeletedItemsAndInspectors(Run, client);
            attempt.Set("deletedItems", deletedItems).Set("inspectors", inspectors);
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
        {
            attempt.Set("outlookReadingFailure", Q149Com.Failure(ex));
        }
    }

    /// <summary>
    /// ColdStarts: the product's exposure where it loads Word (<see cref="ComposeSurface.LoadWordUnseen"/>). Each cycle ends Outlook through the one graceful stop the
    /// live tests share (<see cref="LiveComposeProbe.StopOutlook"/>, through <see cref="LiveOutlookRestart.Stop"/>:
    /// rule 7, the open-Inspector and Outbox checks first and nothing killed), starts it with no window through a COM
    /// client, as an agent's server does when Outlook is not running, and has the product make a reply - that process's
    /// first draft, through which the product loads Word - and then a forward, a derived draft right after it, where every
    /// loop's crash struck. One attempt line a start. It ends at a crash, at
    /// <see cref="HuntPlan.MostColdStarts"/> starts, or at the leg's minutes.
    /// <para>
    /// With <paramref name="signature"/>, both drafts name it, as a person's account with a default signature has the
    /// product insert one through the same code (the coordinator's decision of 2026-12-16). Whether each came back
    /// signed is what the product says of it, never a read of the draft: a test's own open between the product's
    /// calls is what set the crash off in question 7 (a). A draft unsigned in the first start stops the leg, and any
    /// unsigned draft fails it. Each draft is recorded by its EntryID before its delete, so a crash between the two
    /// leaves it to the teardown's look and the ledger's sweep. After its drafts each start reads whether OutlookAI's
    /// add-in is connected in that Outlook, which can turn an add-in off after a slow start.
    /// </para>
    /// <para>
    /// A leg whose Outlook is still running ends with Outlook's window up again, as it began. A window-less Outlook ends
    /// by itself once its last client lets go, here when the test host ends, and the next round's fixture can meet it
    /// ending: round 2 of run 20261216-094457-unindexed-552bd8b7214c refused to start, "Outlook exited while OutlookAI was
    /// waiting for it to finish starting". A windowed Outlook stays.
    /// </para>
    /// <para>
    /// No draft here depends on the date: each is a reply or a forward of the one mail the leg sent itself, deleted as
    /// soon as it is made. The frozen guests' clocks jump to the real date about 54 minutes after their restore (Q240),
    /// so every start records the guest's time, and a start whose clock moved more than a minute beyond its stopwatch
    /// since the last says so, with both times.
    /// </para>
    /// </summary>
    private void HuntColdStarts(HuntPlan plan, string sourceEntryId, TestSignature? signature)
    {
        Stopwatch leg = Stopwatch.StartNew();
        TimeSpan budget = TimeSpan.FromMinutes(plan.LegMinutes);
        int starts = 0;
        int made = 0;
        int firstDrafts = 0;
        int promotedFirsts = 0;
        int failed = 0;
        int failedInARow = 0;
        int signedDrafts = 0;
        int unsigned = 0;
        bool unsignedInTheFirstStart = false;
        int addInReadStarts = 0;
        int addInConnectedStarts = 0;
        int clockJumps = 0;
        long firstJumpAtSecond = -1;
        bool alive = true;
        int lastPid = -1;
        DateTime lastUtc = DateTime.UtcNow;
        Stopwatch sinceLast = Stopwatch.StartNew();
        while (starts < HuntPlan.MostColdStarts && leg.Elapsed < budget)
        {
            starts++;
            Q149Attempt attempt = new(plan.Cell, starts);
            DateTime nowUtc = DateTime.UtcNow;
            double drift = (nowUtc - lastUtc).TotalSeconds - sinceLast.Elapsed.TotalSeconds;
            attempt.Set("utc", nowUtc.ToString("o", CultureInfo.InvariantCulture)).Set("atSecond", (long)leg.Elapsed.TotalSeconds);
            if (Math.Abs(drift) > 60)
            {
                clockJumps++;
                firstJumpAtSecond = firstJumpAtSecond < 0 ? (long)leg.Elapsed.TotalSeconds : firstJumpAtSecond;
                attempt.Set("clockJumpedSeconds", (long)drift).Set("clockFrom", lastUtc.ToString("o", CultureInfo.InvariantCulture));
                Run.Log("hunt: the guest's clock jumped " + ((long)drift).ToString(CultureInfo.InvariantCulture) + " s between starts "
                    + (starts - 1).ToString(CultureInfo.InvariantCulture) + " and " + starts.ToString(CultureInfo.InvariantCulture) + ", from "
                    + lastUtc.ToString("o", CultureInfo.InvariantCulture) + " to " + nowUtc.ToString("o", CultureInfo.InvariantCulture));
            }

            lastUtc = nowUtc;
            sinceLast.Restart();

            // The product lets go first, so the stop finds no session of the suite holding Outlook up.
            _fixture.ReleaseService();
            LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
            Stopwatch up = Stopwatch.StartNew();
            Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: true);
            string? failure = null;
            bool going = false;
            int pid = -1;
            try
            {
                IReadOnlyList<int> pids = LiveOutlookRestart.OutlookProcessIds();
                pid = pids.Count == 1 ? pids[0] : -1;
                string? commandLine = pid > 0 ? Q149Native.TryReadCommandLine(pid) : null;
                attempt.Set("pid", pid).Set("outlookProcesses", pids.Count).Set("newProcess", pid > 0 && pid != lastPid)
                    .Set("embedding", commandLine == null ? null : commandLine.Contains("Embedding", StringComparison.OrdinalIgnoreCase))
                    .Set("startMs", up.ElapsedMilliseconds).Set("visibleWindowsAtStart", WindowProbe.VisibleOutlookWindows().Count);
                lastPid = pid;
                for (int d = 1; d <= HuntPlan.DraftsPerColdStart; d++)
                {
                    bool forward = d % 2 == 0;
                    string key = "draft" + d.ToString(CultureInfo.InvariantCulture);
                    Stopwatch one = Stopwatch.StartNew();
                    try
                    {
                        DraftOutcome outcome = ProductDraftOutcome(sourceEntryId, forward, (starts * 10) + d, signature: signature?.Name);
                        made++;

                        // In memory and in the ledger, before the delete: a crash between the two leaves the draft to the
                        // teardown's look by its EntryID and to the ledger's sweep (question 9 (a)).
                        Run.RecordLoopDraft(outcome.EntryId);
                        bool promoted = outcome.ComposeSurfacePromoted == true;
                        firstDrafts += d == 1 ? 1 : 0;
                        promotedFirsts += d == 1 && promoted ? 1 : 0;
                        attempt.Set(key + "Kind", forward ? "forward" : "reply").Set(key + "Promoted", promoted).Set(key + "Placement", outcome.BodyPlacement)
                            .Set(key + "Ms", one.ElapsedMilliseconds);
                        if (signature != null)
                        {
                            // What the product said of the signature it was told to insert: applied, or why not.
                            attempt.Set(key + "SignatureApplied", outcome.SignatureApplied);
                            if (outcome.SignatureApplied == true)
                            {
                                signedDrafts++;
                            }
                            else
                            {
                                unsigned++;
                                unsignedInTheFirstStart = unsignedInTheFirstStart || starts == 1;
                                attempt.Set(key + "SignatureError", outcome.SignatureError ?? outcome.SignatureReason ?? "none given");
                            }
                        }

                        Delete(outcome.EntryId, attempt);
                    }
                    catch (Exception ex) when (IsStepFailure(ex))
                    {
                        failed++;
                        failure = Describe(ex);
                        going = HuntPlan.SaysOutlookIsGoing(failure) || LiveOutlookRestart.IsSessionGone(ex) || ex is OutlookUnavailableException;
                        attempt.Set(key + "Failure", Q149Com.Failure(ex)).Set("failureSaysOutlookIsGoing", going);
                        break;
                    }
                }

                // Asked before anything lets go: a window-less Outlook ends by itself once its last client has.
                alive = pid < 0 || (failure == null ? Alive(pid) : StaysAlive(pid, going ? GoingWait : FailureWait));
                if (alive && failure == null)
                {
                    // Which add-in this Outlook runs, after its drafts, so that nothing comes between the product's calls.
                    string addIn = AddInState(client);
                    addInReadStarts++;
                    addInConnectedStarts += addIn == "connected" ? 1 : 0;
                    attempt.Set("addIn", addIn);
                }

                attempt.Set("outlookAlive", alive).Set("made", made).Set("visibleWindows", WindowProbe.VisibleOutlookWindows().Count);
            }
            finally
            {
                try
                {
                    client.Dispose();
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
                {
                    Run.Log("hunt: the probe client's release failed (" + ex.GetType().Name + ") - its Outlook had ended");
                }

                Run.Write(attempt);
            }

            failedInARow = failure == null ? 0 : failedInARow + 1;
            if (HuntPlan.StopsAfter(alive, failedInARow) || unsignedInTheFirstStart)
            {
                break;
            }
        }

        Q149Attempt end = new(plan.Cell + "-summary", 0);
        end.Set("coldStarts", starts).Set("made", made).Set("firstDrafts", firstDrafts).Set("promotedFirsts", promotedFirsts).Set("failed", failed).Set("outlookEnded", !alive)
            .Set("clockJumps", clockJumps).Set("firstClockJumpAtSecond", firstJumpAtSecond < 0 ? null : firstJumpAtSecond)
            .Set("seconds", (long)leg.Elapsed.TotalSeconds)
            .Set("namesSignature", signature != null).Set("signatureWithoutPicture", plan.SignatureWithoutPicture)
            .Set("testedAddIn", TestedAddIn()).Set("addInReadStarts", addInReadStarts).Set("addInConnectedStarts", addInConnectedStarts);
        if (signature != null)
        {
            end.Set("signedDrafts", signedDrafts).Set("unsigned", unsigned);
        }

        Run.Write(end);
        if (alive)
        {
            // The product lets go first, as before each stop; the window-less Outlook is stopped through the shared
            // graceful stop and Outlook started the way a user starts it, which outlives this test host.
            _fixture.ReleaseService();
            LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
        }

        Assert.True(alive, "hunt: OUTLOOK.EXE " + lastPid.ToString(CultureInfo.InvariantCulture) + " ended in cold start " + starts.ToString(CultureInfo.InvariantCulture)
            + ", after " + made.ToString(CultureInfo.InvariantCulture) + " of the product's drafts in all - the crash the hunt is for; its dumps are the run's");
        Assert.True(failedInARow < HuntPlan.MostFailuresInARow, "hunt: " + failedInARow.ToString(CultureInfo.InvariantCulture) + " cold starts in a row failed with Outlook still running - the attempt lines say how");
        Assert.True(
            promotedFirsts == 0,
            "hunt: the product promoted " + promotedFirsts.ToString(CultureInfo.InvariantCulture) + " of the " + firstDrafts.ToString(CultureInfo.InvariantCulture)
                + " first drafts its cold starts made: Word did not load unseen there, and the draft's window was activated; the attempt lines say which");
        Assert.True(
            unsigned == 0,
            "hunt: " + unsigned.ToString(CultureInfo.InvariantCulture) + " of the product's " + made.ToString(CultureInfo.InvariantCulture)
                + " drafts in its cold starts came back without the signature they named" + (unsignedInTheFirstStart ? ", in the first start too, so the leg stopped there" : string.Empty)
                + " - the attempt lines say which, and why");
    }

    /// <summary>
    /// Whether <paramref name="ex"/> is how one of a loop's steps fails - the product's own failures, Outlook's COM failures
    /// and a session gone - so that the step is counted and the leg goes on, or ends at a crash with its failure line and
    /// summary. update_draft and discard_draft report a failure as a DraftRefusedException, which derives from Exception
    /// alone: before the filter named it, Outlook ending inside an update ended the leg with no failure line, no summary
    /// and no readings - adfcbcf7's two signature runs.
    /// </summary>
    private static bool IsStepFailure(Exception ex)
    {
        return ex is InvalidOperationException or TimeoutException or AggregateException or ArgumentException or OutlookUnavailableException or DraftRefusedException
            || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex);
    }

    /// <summary>
    /// The commit whose add-in a run with -WithAddIn installed over the checkpoint's, by the mark it leaves in the staged
    /// tree (<see cref="LivePaneTests.TestedAddInMark"/>); null where there is none, and Outlook runs the checkpoint's.
    /// </summary>
    private static string? TestedAddIn()
    {
        string mark = Path.Combine(RepoPaths.RepoRoot(), LivePaneTests.TestedAddInMark);
        return File.Exists(mark) ? File.ReadAllText(mark).Trim() : null;
    }

    /// <summary>
    /// KeepsReplyOpen: closes every compose window Outlook has open on <paramref name="entryId"/> or
    /// <paramref name="otherEntryId"/>, discarding nothing the product saved, and says how many it closed.
    /// </summary>
    private static int CloseEveryDisplayed(Q149OutlookClient client, string entryId, string? otherEntryId)
    {
        return client.Run((app, ns) =>
        {
            int closed = 0;
            dynamic? inspectors = null;
            try
            {
                inspectors = app.Inspectors;
                for (int n = (int)inspectors.Count; n >= 1; n--)
                {
                    dynamic? inspector = null;
                    dynamic? current = null;
                    try
                    {
                        inspector = inspectors.Item(n);
                        current = inspector.CurrentItem;
                        string? shown = (string?)current.EntryID;
                        if (string.Equals(shown, entryId, StringComparison.Ordinal) || (otherEntryId != null && string.Equals(shown, otherEntryId, StringComparison.Ordinal)))
                        {
                            inspector.Close(LiveComposeProbe.OlDiscard);
                            closed++;
                        }
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        // An inspector closing as it was read: not one on this draft.
                    }
                    finally
                    {
                        Q149Com.Release(current);
                        Q149Com.Release(inspector);
                    }
                }

                return closed;
            }
            finally
            {
                Q149Com.Release(inspectors);
            }
        });
    }

    /// <summary>KeepsReplyOpen: OUTLOOK.EXE's frames (class rctrl_renwnd32) beside the Explorer's the leg began with - its compose windows, shown or hidden.</summary>
    private static IReadOnlyList<Q149Native.TopWindow> ComposeFrames(HashSet<IntPtr> explorers)
    {
        return Q149Native.OutlookTopWindows()
            .Where(w => string.Equals(w.ClassName, "rctrl_renwnd32", StringComparison.Ordinal) && !explorers.Contains(w.Handle))
            .ToList();
    }

    /// <summary>Frames by handle and whether shown - "0x1A2B3C shown, 0x4D5E6F hidden" - numbers only, never a title; "none" for none.</summary>
    internal static string DescribeFrames(IEnumerable<Q149Native.TopWindow> frames)
    {
        List<string> parts = frames
            .Select(w => "0x" + w.Handle.ToInt64().ToString("X", CultureInfo.InvariantCulture) + (w.Visible ? " shown" : " hidden"))
            .ToList();
        return parts.Count == 0 ? "none" : string.Join(", ", parts);
    }

    /// <summary>Whether the shown frames after the update are not the ones before it: the update closed the window it found and opened another, or opened one beside it.</summary>
    internal static bool FramesReplaced(IEnumerable<Q149Native.TopWindow> before, IEnumerable<Q149Native.TopWindow> after)
    {
        HashSet<IntPtr> shownBefore = before.Where(w => w.Visible).Select(w => w.Handle).ToHashSet();
        return !shownBefore.SetEquals(after.Where(w => w.Visible).Select(w => w.Handle));
    }

    /// <summary>
    /// DisplaysEach: closes the compose window the product opened on <paramref name="entryId"/>, discarding nothing the
    /// product saved, as the person it was opened for would. Says whether Outlook had one open on it.
    /// </summary>
    internal static bool CloseDisplayed(Q149OutlookClient client, string entryId)
    {
        return client.Run((app, ns) =>
        {
            dynamic? inspectors = null;
            try
            {
                inspectors = app.Inspectors;
                for (int n = (int)inspectors.Count; n >= 1; n--)
                {
                    dynamic? inspector = null;
                    dynamic? current = null;
                    try
                    {
                        inspector = inspectors.Item(n);
                        current = inspector.CurrentItem;
                        if (string.Equals((string?)current.EntryID, entryId, StringComparison.Ordinal))
                        {
                            inspector.Close(LiveComposeProbe.OlDiscard);
                            return true;
                        }
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        // An inspector closing as it was read: not the one the product opened.
                    }
                    finally
                    {
                        Q149Com.Release(current);
                        Q149Com.Release(inspector);
                    }
                }

                return false;
            }
            finally
            {
                Q149Com.Release(inspectors);
            }
        });
    }

    /// <summary>
    /// NoFormPage: Reply() or Forward() saved with no inspector (<see cref="Q149Drafts.CreateDerivedWithoutInspector"/>),
    /// then re-opened by its EntryID, its inspector never activated, its editor read directly, a line put above the
    /// quote and the inspector closed with olSave - the product's direct route, without <c>ModifiedFormPages.Add</c>.
    /// </summary>
    private string DirectWithoutTheFormPage(Q149Run drafts, Q149OutlookClient client, string sourceEntryId, string storeId, bool forward, int i, Q149Attempt attempt)
    {
        (string entryId, _) = Q149Drafts.CreateDerivedWithoutInspector(drafts, client, sourceEntryId, storeId, forward, "hunt-" + i.ToString(CultureInfo.InvariantCulture));
        string text = "Hunt " + (forward ? "forward " : "reply ") + i.ToString(CultureInfo.InvariantCulture) + " " + Run.Marker;
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "hunt edit without the form page");
        client.Run<object?>((app, ns) =>
        {
            dynamic? item = null;
            dynamic? inspector = null;
            object? document = null;
            bool closed = false;
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
                Q149Drafts.RequireOwnUnsentDraft(drafts, item);
                inspector = item.GetInspector;
                Q149EditorRead read = Q149Editor.ReadEditor((object)inspector, 2_000, 250);
                document = read.Document;
                attempt.Set("editorOk", read.Ok).Set("editorPolls", read.Polls).Set("editorFailure", read.Failure);
                if (document != null)
                {
                    InsertAtTheStart(document, text);
                }

                inspector.Close(LiveComposeProbe.OlSave);
                closed = true;
                return null;
            }
            finally
            {
                Q149Com.Release(document);
                if (!closed && inspector is not null)
                {
                    try
                    {
                        inspector!.Close(LiveComposeProbe.OlDiscard);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                    }
                }

                Q149Com.Release(inspector);
                Q149Com.Release(item);
            }
        });
        return entryId;
    }

    /// <summary>BareCreators: Reply() or Forward() on the source, and what it returned released unsaved - nothing is written.</summary>
    private string? BareCreator(Q149OutlookClient client, string sourceEntryId, string storeId, bool forward)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(sourceEntryId, Run.Created));
        client.Run<object?>((app, ns) =>
        {
            dynamic? source = null;
            dynamic? derived = null;
            try
            {
                source = ns.GetItemFromID(sourceEntryId, storeId);
                Q149Drafts.Refuse(Q149ProbeGuards.RefuseSubject((string?)source.Subject, Run.Marker));
                derived = forward ? source.Forward() : source.Reply();
                return null;
            }
            finally
            {
                Q149Com.Release(derived);
                Q149Com.Release(source);
            }
        });
        return null;
    }

    /// <summary>
    /// ShowsEach: a reply or forward the object model makes and saves (<see cref="Q149Drafts.CreateDerivedWithoutInspector"/>),
    /// opened in an inspector and promoted the product's own way - activated, and hidden again
    /// (<see cref="ComposeSurface.PromoteForWordEditor(object, out string?)"/>), as the typed-text tests read every draft -
    /// then closed discarding and deleted. Activating it is what OutlookAI's own add-in puts its task pane on; closing it
    /// is what the add-in takes the pane off at. The window's Word document is released before the window is closed,
    /// as <see cref="Q149Editor.ReadLookOf"/> releases it - or, with <paramref name="releaseAfterClose"/> on a typed
    /// window, after it, as the typed-text tests release theirs (<see cref="HuntPlan.ReleasesAfterClose"/>).
    /// </summary>
    private void ShowAndClose(Q149Run drafts, Q149OutlookClient client, string sourceEntryId, string storeId, bool forward, int i, Q149Attempt attempt, bool typed, bool releaseAfterClose)
    {
        Stopwatch shown = Stopwatch.StartNew();
        (string entryId, _) = Q149Drafts.CreateDerivedWithoutInspector(drafts, client, sourceEntryId, storeId, forward, "hunt-shown-" + i.ToString(CultureInfo.InvariantCulture));
        try
        {
            string? error = client.Run<string?>((app, ns) =>
            {
                dynamic? item = null;
                object? inspector = null;
                object? document = null;
                try
                {
                    item = ns.GetItemFromID(entryId, storeId);
                    Q149Drafts.RequireOwnUnsentDraft(drafts, item);
                    if (typed)
                    {
                        // As the typed-text tests do: the compose window displayed, typed into at Outlook's insertion point.
                        item.Display(false);
                        inspector = (object)item.GetInspector;
                        Q149EditorRead read = Q149Editor.ReadEditor(inspector, 10_000, 250);
                        document = read.Document;
                        if (document == null)
                        {
                            return "no editor in the displayed compose window";
                        }

                        TypeAtTheInsertionPoint(document, "Hunt typed " + i.ToString(CultureInfo.InvariantCulture) + " " + Run.Marker);
                        return null;
                    }

                    // PROMOTED ON PURPOSE: -HuntShowEach shows a window the product's way before each draft, which is what the
                    // hunt measures (runbook 4.15).
                    inspector = (object)item.GetInspector;
                    document = ComposeSurface.PromoteForWordEditor(inspector, out string? promoteError);
                    return document == null ? (promoteError ?? "NoWordEditor") : null;
                }
                finally
                {
                    if (!releaseAfterClose)
                    {
                        Q149Com.Release(document);
                    }

                    if (inspector != null)
                    {
                        try
                        {
                            ((dynamic)inspector).Close(LiveComposeProbe.OlDiscard);
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                        }
                    }

                    if (releaseAfterClose)
                    {
                        // As the typed-text tests' TypeIntoTheComposeWindow: the document outlives the window it was typed in.
                        Q149Com.Release(document);
                    }

                    Q149Com.Release(inspector);
                    Q149Com.Release(item);
                }
            });
            attempt.Set("shownMs", shown.ElapsedMilliseconds).Set("shownError", error);
        }
        finally
        {
            try
            {
                attempt.Set("shownDeleted", LiveOutlookTestMailer.DeleteItemByEntryId(Run.Hub, entryId, Run.Marker));
            }
            catch (Exception ex) when (ex is InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
            {
                attempt.Set("shownDeleteFailure", Q149Com.Failure(ex));
            }
        }
    }

    /// <summary>Two lines typed through Word's own typing at the insertion point Outlook gave the displayed window.</summary>
    private static void TypeAtTheInsertionPoint(object document, string text)
    {
        dynamic? windows = null;
        dynamic? window = null;
        dynamic? selection = null;
        try
        {
            windows = ((dynamic)document).Windows;
            window = windows.Item(1);
            selection = window.Selection;
            selection.TypeText(text);
            selection.TypeParagraph();
            selection.TypeText("Typed line two");
        }
        finally
        {
            Q149Com.Release(selection);
            Q149Com.Release(window);
            Q149Com.Release(windows);
        }
    }

    /// <summary>
    /// PersonTyping's open compose window: a new mail or a reply of this leg's, saved by the object model, re-opened by
    /// its EntryID and displayed on screen, typed into before each of the product's drafts and closed discarding after
    /// <see cref="HuntPlan.DraftsPerOpenWindow"/> of them. Its objects live on the probe client's STA, where they were made.
    /// </summary>
    private sealed class PersonWindow
    {
        private readonly LiveHuntDerivedDraftTests _test;
        private readonly string _entryId;
        private object? _item;
        private object? _inspector;
        private object? _document;

        private PersonWindow(LiveHuntDerivedDraftTests test, string entryId, string kind)
        {
            _test = test;
            _entryId = entryId;
            Kind = kind;
        }

        public string Kind { get; }

        public static PersonWindow Open(LiveHuntDerivedDraftTests test, Q149Run drafts, Q149OutlookClient client, string sourceEntryId, string storeId, bool newMail, int n)
        {
            string label = "hunt-person-" + n.ToString(CultureInfo.InvariantCulture);
            string entryId = newMail
                ? Q149Drafts.CreateTaggedDraft(drafts, client, label, htmlBody: null, addressToHub: true).EntryId
                : Q149Drafts.CreateDerivedWithoutInspector(drafts, client, sourceEntryId, storeId, forward: false, label).EntryId;
            PersonWindow window = new(test, entryId, newMail ? "new" : "reply");
            client.Run<object?>((app, ns) =>
            {
                dynamic item = ns.GetItemFromID(entryId, storeId);
                window._item = (object)item;
                Q149Drafts.RequireOwnUnsentDraft(drafts, item);
                item.Display(false);
                window._inspector = (object)item.GetInspector;
                Q149EditorRead read = Q149Editor.ReadEditor(window._inspector, 10_000, 250);
                window._document = read.Document ?? throw new InvalidOperationException("hunt: no editor in the person's displayed compose window");
                return null;
            });
            return window;
        }

        public void Type(Q149OutlookClient client, string line)
        {
            client.Run<object?>((app, ns) =>
            {
                TypeAtTheInsertionPoint(_document!, line + " " + _test.Run.Marker);
                return null;
            });
        }

        /// <summary>Closes the window discarding and deletes its draft through the tested helper. Says whether the delete applied.</summary>
        public bool CloseAndDelete(Q149OutlookClient client)
        {
            try
            {
                client.Run<object?>((app, ns) =>
                {
                    try
                    {
                        ((dynamic)_inspector!).Close(LiveComposeProbe.OlDiscard);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Q149Com.Release(_document);
                        Q149Com.Release(_inspector);
                        Q149Com.Release(_item);
                        _document = null;
                        _inspector = null;
                        _item = null;
                    }

                    return null;
                });
            }
            catch (Exception ex) when (ex is TimeoutException or InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
            {
                return false;
            }

            try
            {
                return LiveOutlookTestMailer.DeleteItemByEntryId(_test.Run.Hub, _entryId, _test.Run.Marker);
            }
            catch (Exception ex) when (ex is InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
            {
                return false;
            }
        }
    }

    /// <summary>A line above everything in the draft - above the quote, where the product puts its text.</summary>
    internal static void InsertAtTheStart(object document, string text)
    {
        dynamic doc = document;
        dynamic? range = null;
        try
        {
            range = doc.Range(0, 0);
            range.InsertBefore(text + "\r");
        }
        finally
        {
            Q149Com.Release(range);
        }
    }

    /// <summary>Deletes one draft of this leg by its EntryID, the tag and the marker (rule 2), through the tested helper.</summary>
    private void Delete(string entryId, Q149Attempt attempt)
    {
        try
        {
            attempt.Set("deleted", LiveOutlookTestMailer.DeleteItemByEntryId(Run.Hub, entryId, Run.Marker));
        }
        catch (Exception ex) when (ex is InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
        {
            attempt.Set("deleteFailure", Q149Com.Failure(ex));
        }
    }

    /// <summary>OtherFolder: the main window moved to the default Calendar. Says what it shows after.</summary>
    private static string MoveMainWindowToTheCalendar(Q149OutlookClient client)
    {
        return client.Run((app, ns) =>
        {
            dynamic? explorer = null;
            dynamic? calendar = null;
            try
            {
                explorer = app.ActiveExplorer();
                if (explorer == null)
                {
                    throw new InvalidOperationException("hunt: Outlook has no main window to move to the Calendar.");
                }

                calendar = ns.GetDefaultFolder(CalendarFolder);
                explorer.CurrentFolder = calendar;
                return "moved";
            }
            finally
            {
                Q149Com.Release(calendar);
                Q149Com.Release(explorer);
            }
        });
    }

    /// <summary>What the main window shows: its folder's name and item type, and how many items are selected - or that there is none.</summary>
    private static string DescribeMainWindow(Q149OutlookClient client)
    {
        try
        {
            return client.Run((app, ns) =>
            {
                dynamic? explorer = null;
                dynamic? folder = null;
                dynamic? selection = null;
                try
                {
                    explorer = app.ActiveExplorer();
                    if (explorer == null)
                    {
                        return "no main window";
                    }

                    folder = explorer.CurrentFolder;
                    string name = folder == null ? "(no folder)" : (string)folder.Name;
                    int itemType = folder == null ? -1 : (int)folder.DefaultItemType;
                    int selected = -1;
                    try
                    {
                        selection = explorer.Selection;
                        selected = (int)selection.Count;
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                    }

                    return string.Format(CultureInfo.InvariantCulture, "folder '{0}', item type {1}, {2} selected", name, itemType, selected);
                }
                finally
                {
                    Q149Com.Release(selection);
                    Q149Com.Release(folder);
                    Q149Com.Release(explorer);
                }
            }, TimeSpan.FromSeconds(30));
        }
        catch (Exception ex) when (ex is TimeoutException or InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
        {
            return "not read: " + ex.GetType().Name;
        }
    }

    /// <summary>
    /// Whether Outlook has OutlookAI's own add-in connected (<c>COMAddIns.Item("OutlookAI").Connect</c>): "connected", "not
    /// connected", "not listed", or why it was not read.
    /// </summary>
    internal static string AddInState(Q149OutlookClient client)
    {
        try
        {
            return client.Run((app, ns) =>
            {
                dynamic? addIns = null;
                dynamic? addIn = null;
                try
                {
                    addIns = app.COMAddIns;
                    try
                    {
                        addIn = addIns.Item("OutlookAI");
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        return "not listed";
                    }

                    return (bool)addIn.Connect ? "connected" : "not connected";
                }
                finally
                {
                    Q149Com.Release(addIn);
                    Q149Com.Release(addIns);
                }
            }, TimeSpan.FromSeconds(30));
        }
        catch (Exception ex) when (ex is TimeoutException or InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
        {
            return "not read: " + ex.GetType().Name;
        }
    }

    /// <summary>A failure and every exception inside it, each as its type, HRESULT and message - what the going test reads.</summary>
    private static string Describe(Exception ex)
    {
        List<string> parts = new();
        Stack<Exception> pending = new();
        pending.Push(ex);
        while (pending.Count > 0 && parts.Count < 8)
        {
            Exception e = pending.Pop();
            parts.Add(e.GetType().Name + " 0x" + e.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + e.Message);
            if (e is AggregateException aggregate)
            {
                foreach (Exception inner in aggregate.InnerExceptions)
                {
                    pending.Push(inner);
                }
            }
            else if (e.InnerException != null)
            {
                pending.Push(e.InnerException);
            }
        }

        return string.Join(" | ", parts);
    }

    private static bool Alive(int pid)
    {
        try
        {
            using Process process = Process.GetProcessById(pid);
            return !process.HasExited;
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException)
        {
            return false;
        }
    }

    /// <summary>Whether the process is still there after <paramref name="wait"/>, looked at once a second - false as soon as it ends.</summary>
    private static bool StaysAlive(int pid, TimeSpan wait)
    {
        Stopwatch waited = Stopwatch.StartNew();
        while (waited.Elapsed < wait)
        {
            if (!Alive(pid))
            {
                return false;
            }

            Thread.Sleep(1000);
        }

        return Alive(pid);
    }
}
