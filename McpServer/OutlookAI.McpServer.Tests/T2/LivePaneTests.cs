// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The add-in's task pane, driven on a test guest (Q168 (b), decided 2026-11-18): the code-sharing refactor's
/// stage S4 moved the pane's reading and writing of a draft onto OutlookAI.Core's <see cref="ComposeDocument"/>
/// and its signatures onto Core's catalog and selection rule, and nothing else drives the pane. A draft the MCP
/// server opens in a compose window gets the pane, as any compose window does; the test types an instruction
/// into it and clicks "Edit current draft" through Win32 messages, and the pane's AI requests go to
/// <see cref="ClaudeCliStandIn"/>, which answers the body and a signature name the test chose. Then the open
/// window is read, read only, through <see cref="LiveOutlookTestMailer.ReadOpenDraft"/>.
/// <para>
/// What it measures, for Q165 (c): the pane still writes one paragraph a line (its layout, which Core's writer
/// keeps for it); the AI's own signature choice (Q162 (b)) follows the body it wrote and replaces the signature
/// the agent put in - also when the AI chooses the account's default, which until Q248 left the agent's in - and on
/// a draft the agent made without one adds it (Q226); a draft whose signature is the AI's choice already, the
/// account's default an agent's draft gets, keeps it as it is, and what putting it in over itself would show is
/// measured through "Select the best signature"; nothing asked the AI anything
/// before the click - on a saved draft, which the add-in's opening choice of before Q225 left alone too, so its
/// removal is T1 <c>TaskPaneSignatureChoiceTests</c>' to hold; the chosen signature's picture is embedded, where the
/// pane used to leave a link to the signature's folder (D47); the signature request lists the signatures with
/// Core's catalog; "Select the best signature" puts in the signature its request was answered with (A12); and
/// the compose ribbon's AI
/// Assistant toggle reads pressed while the pane shows and not pressed once the toggle has hidden it - its
/// getPressed callback threw on every refresh of such a window's ribbon until stream K2's trace of
/// OUTLOOK.EXE found it (2026-11-20), read through the add-in's automation object, which calls the callback
/// as Office does.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed partial class LivePaneTests
{
    private static readonly TimeSpan PaneTimeout = TimeSpan.FromSeconds(120);

    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LivePaneTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ThePaneRewritesTheDraftInParagraphs_ThenItsAIChoosesTheSignature_WithThePictureEmbedded() =>
        OnTheTestedAddIn(() =>
        {
            DriveThePane();
            DriveThePaneOnADraftWithoutASignature();
            DriveThePaneOnADraftWithTheDefaultIn();
        });

    /// <summary>
    /// "Select the best signature" on a signature with something of the person's own in it, a line typed or a picture put
    /// right in front of it: the first press leaves it whole and says so, asking Claude nothing, and the second replaces it.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void SelectTheBestSignature_ReplacesWhatAPersonPutInTheSignature_OnlyOnASecondPress() =>
        OnTheTestedAddIn(DriveSelectSignatureOverAPersonsOwn);

    /// <summary>
    /// How a request ends that brings no answer, and what Claude Code is given, read back in the program the add-in in
    /// Outlook started: the pane says how long it has been working; Stop, and closing the draft, end Claude Code and the
    /// process it started, and the draft stays as it was; a request that fails says why. Then "Draft new email": it asks
    /// before it replaces a draft that holds something, sends nothing of it, and starts at once on an empty one.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ARequestEndsWithStop_WithAFailure_OrWithItsDraft_AndANewDraftAsksBeforeItReplacesOne() =>
        OnTheTestedAddIn(() =>
        {
            DriveRequestsThatBringNoAnswer();
            DriveANewDraftOverAnEmptyOne();
        });

    /// <summary>
    /// Question 264 (2026-12-28): what a person types in the draft while Claude works stays there, and Claude is asked
    /// again, with it, until nobody typed during a call. Each call is held until the text is in the open window.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void WhatIsTypedWhileClaudeWorks_IsInTheDraftWithTheAnswer_AndStopKeepsItWithoutOne() =>
        OnTheTestedAddIn(DriveTypingWhileClaudeWorks);

    /// <summary>
    /// "Draft new email" on a draft with a picture, a table and formatting: the new text takes the place of all of it and
    /// none of its look, the pane says what went, and one undo brings it back. What a person puts in after the press stays.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ANewDraft_TakesThePlaceOfTheOldOneWithItsPictures_ButNotOfWhatWasPutInAfterThePress() =>
        OnTheTestedAddIn(DriveANewDraftOverObjects);

    /// <summary>
    /// "Edit selection only" while a person works in the selected text: Claude is asked again with what the text has become,
    /// and when it is gone the answer stays out and the pane says so.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ASelectionTypedInWhileClaudeWorks_IsAskedAboutAgain_AndADeletedOneGetsNoAnswer() =>
        OnTheTestedAddIn(DriveTypingInTheSelection);

    /// <summary>
    /// A mail window that was open before the add-in started - Outlook opened while setup was at work, or a person switched
    /// the add-in on later - gets its pane by itself, as one opened later does.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AWindowOpenBeforeTheAddInStarted_GetsItsPane() =>
        OnTheTestedAddIn(DriveAWindowOpenBeforeTheAddIn);

    private void OnTheTestedAddIn(Action drive)
    {
        // A test machine's checkpoint holds the add-in of the day it was made; only a run that installed the tested
        // commit's (Invoke-LiveTierOnGuest.ps1 -WithAddIn) has the pane this test means to drive, and that run marks it.
        string mark = Path.Combine(RepoPaths.RepoRoot(), TestedAddInMark);
        IReadOnlyList<string> testedAddIn = LivePopulationCoverage.Require(
            _fixture.Settings,
            File.Exists(mark) ? new[] { File.ReadAllText(mark).Trim() } : Array.Empty<string>(),
            "the tested commit's add-in, installed on this machine for this run",
            "driving the task pane",
            "run Testbed/host/Invoke-LiveTierOnGuest.ps1 with -WithAddIn, which installs it before Outlook starts and marks it",
            _output.WriteLine);
        foreach (string commit in testedAddIn)
        {
            _output.WriteLine("the add-in under test: " + commit);
            drive();
        }
    }

    /// <summary>The file a run with -WithAddIn writes into the suite's source folder once the tested add-in is ready.</summary>
    internal const string TestedAddInMark = ".tested-addin";

    /// <summary>
    /// "Edit selection only" writes the answer over the selected words and nothing else, the signature included. And an
    /// edit of the draft whose answer takes a table out does that, the pane says so, and one undo brings the draft back.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void EditSelectionOnly_ChangesTheSelectionAlone_AndATableTheAITakesOutIsNamedAndComesBack() =>
        OnTheTestedAddIn(DriveThePaneOnASelection);

    private void DriveThePane()
    {
        using TestSignature agentsChoice = TestSignature.Create(Marker);
        using TestSignature aisChoice = TestSignature.Create(Marker, "B");
        string body = "Stand-in draft, first line " + Marker + "\nStand-in draft, second line.\n\nStand-in draft, a paragraph of its own.";
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: aisChoice.Name, bodyAnswer: body);

        // Q248: the AI's choice is the account's default for new mail, and the agent named another. Until 2026-12-21 the
        // pane took any signature it had not put in for that default, and left the agent's in.
        using HubNewMailDefault? hubDefault = HubNewMailDefault.Set(_fixture, aisChoice.Name, _output);

        // The test machine's pointer rests at the screen's centre, where this test's compose window comes up. Hovered
        // there, a tooltip and its shadow came up and stayed after the window closed, and the headless tests that run
        // after this one counted them as windows composing put on screen (2026-11-18, 1 -> 3 twice on OutlookAI-Indexed;
        // named at ea135b9: tooltips_class32 and SysShadow on Outlook's thread). The count skips those classes since
        // Q230 (a); the pointer still goes to the screen's bottom-left corner, on the taskbar, first, and again once the
        // window has closed, so that no tooltip of a class the count does not know comes up over the window either.
        PaneControls.ParkPointer();
        string subject = _fixture.TaggedSubject("pane");
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject,
            "The agent's text " + Marker, display: true, signature: agentsChoice.Name);
        try
        {
            Assert.True(draft.SignatureApplied, $"the agent's signature must apply (error: {draft.SignatureError ?? "-"})");
            if (hubDefault != null)
            {
                Assert.Equal(aisChoice.Name, draft.SignatureSuggestion);
            }

            // The compose window and its pane come up; the agent's signature is in it.
            OpenDraftReading opened = WaitFor(
                "the draft's compose window with the agent's signature",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(agentsChoice.BodyMarker, StringComparison.Ordinal));
            _output.WriteLine($"opened: window 0x{opened.Window.ToInt64():X}, draft {opened.DraftParagraphs} paragraph(s), "
                + $"signature pictures {opened.SignaturePictures} ({opened.SignaturePicturesLinked} linked)");

            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            _output.WriteLine($"pane: instruction box {PaneControls.Describe(prompt)}, button {PaneControls.Describe(edit)}, "
                + $"status \"{PaneControls.ReadStatus(opened.Window)}\"");
            Assert.True(ToggleReadsPressed(draft.EntryId), "the AI Assistant toggle must read pressed while the window's pane shows");

            // The window opened and its pane came up, and nothing has asked the AI anything yet. A saved draft: the
            // opening choice removed by Q225 chose only for an unsaved reply or forward, so this holds either way.
            Assert.Empty(standIn.Prompts());
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            PaneControls.Click(edit);

            // What the pane says along the way is what tells a click that never landed from a request that failed.
            // And its last word is the wait's end: the pane puts the chosen signature in, then embeds its
            // pictures, and only then says which it chose - a draft that already holds the signature's text can
            // still hold its picture as a link. Run 20261120-114454-unindexed-39e97e05fbb4 read it there: the AI's
            // signature in, one picture linked, and the pane still at "Done!".
            List<string> statuses = new List<string>();
            string chose = "The AI chose the signature \"" + aisChoice.Name + "\".";
            OpenDraftReading after;
            try
            {
                after = WaitFor(
                    "the stand-in's body and the AI's signature in the open window, and the pane's word that it chose",
                    () =>
                    {
                        string now = PaneControls.ReadStatus(opened.Window);
                        if (statuses.Count == 0 || statuses[^1] != now)
                        {
                            statuses.Add(now);
                        }

                        return ReadOpenDraftWhileThePaneWrites(draft.EntryId);
                    },
                    r => r.DraftText.Contains("Stand-in draft, first line", StringComparison.Ordinal)
                         && r.SignatureText.Contains(aisChoice.BodyMarker, StringComparison.Ordinal)
                         && statuses[^1].EndsWith(chose, StringComparison.Ordinal));
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(
                    ex.Message + "\npane status, in order: " + string.Join(" -> ", statuses.Select(st => "\"" + st + "\""))
                    + "\ninstruction box now: " + PaneControls.Describe(prompt) + "; button now: " + PaneControls.Describe(edit)
                    + "\nlast failed read of the open draft: " + (_lastOpenDraftReadError ?? "none")
                    + "\nprompts the stand-in received: " + standIn.Prompts().Count
                    + "; the stand-in is still at " + ClaudeCliStandIn.CliPath + ": " + ClaudeCliStandIn.IsInPlace, ex);
            }
            IReadOnlyList<string> prompts = standIn.Prompts();
            string status = PaneControls.ReadStatus(opened.Window);
            _output.WriteLine($"after: draft {after.DraftParagraphs} paragraph(s), signature pictures {after.SignaturePictures} "
                + $"({after.SignaturePicturesLinked} linked), {prompts.Count} prompt(s) to the stand-in, pane status \"{status}\"");
            _output.WriteLine("draft text: " + after.DraftText.Replace("\r", "\\r", StringComparison.Ordinal).Replace("\v", "\\v", StringComparison.Ordinal));

            // The pane's layout, kept through Core's writer: every line its own paragraph, no soft line breaks.
            Assert.DoesNotContain("\v", after.DraftText, StringComparison.Ordinal);
            Assert.True(after.DraftParagraphs >= 4, $"one paragraph a line: 4 lines, {after.DraftParagraphs} paragraph(s)");

            // Q162 (b), Q248: the AI chose after it wrote the body, and replaced the signature the agent put in with the
            // account's default.
            Assert.DoesNotContain(agentsChoice.BodyMarker, after.SignatureText, StringComparison.Ordinal);
            Assert.Contains(prompts, p => p.Contains("Rewrite this mail. " + Marker, StringComparison.Ordinal));
            Assert.Contains(prompts, p => p.Contains("## Available Signatures", StringComparison.Ordinal)
                                          && p.Contains(agentsChoice.Name, StringComparison.Ordinal)
                                          && p.Contains(aisChoice.Name, StringComparison.Ordinal));

            // D47: the chosen signature's picture is embedded, not a link to the signature's folder.
            Assert.True(after.SignaturePictures >= 1, "the chosen signature's picture must be in the draft");
            Assert.Equal(0, after.SignaturePicturesLinked);

            // "Select the best signature" runs in the scaffold the edits run in (the code-sharing refactor's
            // A12). Asked now, the stand-in names the agent's signature, so the click shows in the draft: the
            // agent's signature is back, the AI's gone, and the body stays as the edit wrote it.
            standIn.AnswerSignaturesWith(agentsChoice.Name);
            IntPtr selectButton = WaitForWindow(
                "the pane's Select the best signature button",
                () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Select the best signature"));
            int promptsBefore = standIn.Prompts().Count;
            PaneControls.Click(selectButton);
            OpenDraftReading reselected;
            try
            {
                // The same end as above: the pane's word that it applied the signature, which follows the embed.
                reselected = WaitFor(
                    "the agent's signature, chosen again through Select the best signature, and the pane's word that it applied it",
                    () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                    r => r.SignatureText.Contains(agentsChoice.BodyMarker, StringComparison.Ordinal)
                         && PaneControls.ReadStatus(opened.Window).Contains(
                             "Applied signature \"" + agentsChoice.Name + "\"", StringComparison.Ordinal));
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(
                    ex.Message + "\npane status now: \"" + PaneControls.ReadStatus(opened.Window) + "\""
                    + "\nbutton now: " + PaneControls.Describe(selectButton)
                    + "\nprompts the stand-in received since the click: " + (standIn.Prompts().Count - promptsBefore)
                    + "\nlast failed read of the open draft: " + (_lastOpenDraftReadError ?? "none"), ex);
            }
            string reselectStatus = PaneControls.ReadStatus(opened.Window);
            _output.WriteLine($"select the best signature: {standIn.Prompts().Count - promptsBefore} prompt(s) more, "
                + $"pane status \"{reselectStatus}\"");
            Assert.DoesNotContain(aisChoice.BodyMarker, reselected.SignatureText, StringComparison.Ordinal);
            Assert.Contains("Stand-in draft, first line", reselected.DraftText, StringComparison.Ordinal);
            Assert.Contains("Applied signature \"" + agentsChoice.Name + "\"", reselectStatus, StringComparison.Ordinal);
            Assert.True(standIn.Prompts().Count > promptsBefore, "the click must have asked the stand-in");

            // The conversation about this draft stays for its next request; every choice of a signature had a process of its
            // own, which is gone, and none waits ahead of a request (224 (a)).
            AssertOnlyTheDraftsOwnRuns(standIn);
            int own = standIn.Messages().First(m => m.Sent.Words.Contains("Rewrite this mail. " + Marker, StringComparison.Ordinal)).Process;
            Assert.All(standIn.Messages(), m => Assert.Equal(m.Sent.Words.Contains("## Available Signatures", StringComparison.Ordinal), m.Process != own));

            // The toggle pressed again hides the pane, and then reads not pressed.
            PressToggle(draft.EntryId);
            _ = WaitFor<bool?>(
                "the AI Assistant toggle to read not pressed once it has hidden the pane",
                () => ToggleReadsPressed(draft.EntryId) ? null : true,
                hidden => hidden == true);
            _output.WriteLine("the AI Assistant toggle: pressed while the pane showed, not pressed once it hid it");
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test");
        }

        AssertNothingRuns(standIn, "closing the draft", System.Diagnostics.Stopwatch.StartNew());
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveThePaneOnASelection()
    {
        using TestSignature signature = TestSignature.Create(Marker, "S");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "2 and a half");

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-selection"),
            body: null, display: true, signature: signature.Name,
            bodyHtml: "<p>Line one</p><table border=\"1\"><tr><td>Item</td><td>Cost</td></tr></table><p>Line two of it</p>");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window with its signature",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(signature.BodyMarker, StringComparison.Ordinal));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr selection = WaitForWindow("the pane's Edit selection only button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit selection only"));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            string before = string.Empty;
            InTheDraft(draft, document => before = OpenDraftDocument.Whole(document));
            Select(draft, "two");
            _output.WriteLine("before:    " + before);

            // In a window as low as a test machine's, the pane once moved the button from under the pointer at the press.
            PaneControls.SetText(prompt, "Say how many. " + Marker);
            PaneControls.ClickWithTheMouse(selection);
            PaneControls.ParkPointer();
            WaitForThePanesWord(opened.Window, standIn, "Done!");
            Assert.True(PaneControls.IsOnTop(PaneControls.Find(opened.Window, "WindowsForms10.STATIC", "Done!")), "what the pane says must be in view");
            string after = string.Empty;
            InTheDraft(draft, document => after = OpenDraftDocument.Whole(document));
            _output.WriteLine("selection: " + after);
            Assert.Equal(TextIn(before).Replace("Line two of it", "Line 2 and a half of it", StringComparison.Ordinal), TextIn(after));

            // One request and no more: the signature is not part of what was selected.
            Thread.Sleep(3000);
            string asked = Assert.Single(standIn.Prompts());
            Assert.Contains("The user selected this part of the draft.", asked, StringComparison.Ordinal);
            Assert.Contains("[[table:1 holding: Item | Cost]]", asked, StringComparison.Ordinal);
            Assert.Contains("[[remove picture:1]]", asked, StringComparison.Ordinal);
            InTheDraft(draft, document => Assert.True((bool)((dynamic)document).Undo(1)));
            InTheDraft(draft, document => Assert.Equal(before, OpenDraftDocument.Whole(document)));

            standIn.AnswerBodiesWith("All of it\n[[remove table:1]]");
            PaneControls.Click(edit);
            WaitForThePanesWord(opened.Window, standIn, "Done. The AI took 1 table out of your draft; Ctrl+Z brings it back.");
            InTheDraft(draft, document => after = OpenDraftDocument.Whole(document));
            _output.WriteLine("table out: " + after);
            Assert.Contains("tables 0 ", after, StringComparison.Ordinal);
            Assert.Contains("text \"All of it\\x0D", after, StringComparison.Ordinal);
            InTheDraft(draft, document => Assert.True((bool)((dynamic)document).Undo(1)));
            InTheDraft(draft, document => Assert.Equal(before, OpenDraftDocument.Whole(document)));
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test on a selection");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void InTheDraft(DraftOutcome draft, Action<object> work) =>
        Assert.True(LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, work), "the draft's window must be open");

    /// <summary>The whole text out of <see cref="OpenDraftDocument.Whole"/>, without the position the draft ends at.</summary>
    private static string TextIn(string whole) => whole[whole.IndexOf(" signature ", StringComparison.Ordinal)..];

    /// <summary>Waits until every request is answered and the pane says <paramref name="word"/>.</summary>
    private void WaitForThePanesWord(IntPtr window, ClaudeCliStandIn standIn, string word)
    {
        string status = WaitFor<string>(
            "the pane's word \"" + word + "\"", () => PaneControls.ReadStatus(window),
            s => s.Contains(word, StringComparison.Ordinal) && standIn.RunningCount() <= 1);
        _output.WriteLine("pane status: \"" + status + "\"");
    }

    /// <summary>
    /// Q226: a draft the agent made with no signature ("none") gets the AI's choice added when the pane rewrites its
    /// body - between the pane's text and the end, picture embedded. Until Q225 the pane read a draft's empty signature
    /// region as it opened and then added nothing.
    /// </summary>
    private void DriveThePaneOnADraftWithoutASignature()
    {
        using TestSignature other = TestSignature.Create(Marker, "C");
        using TestSignature aisChoice = TestSignature.Create(Marker, "D");
        string body = "Stand-in draft without a signature " + Marker + "\nIts second line.";
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: aisChoice.Name, bodyAnswer: body);

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-nosig"),
            "The agent's text " + Marker, display: true, signature: "none");
        try
        {
            Assert.Equal("none", draft.SignatureSource);
            OpenDraftReading opened = WaitFor(
                "the draft's compose window, without a signature",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero);
            Assert.True(opened.SignatureText.Trim().Length == 0, "the agent's draft must have no signature: \"" + opened.SignatureText + "\"");
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            Assert.Empty(standIn.Prompts());
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            PaneControls.Click(edit);

            List<string> statuses = new List<string>();
            string chose = "The AI chose the signature \"" + aisChoice.Name + "\".";
            OpenDraftReading after;
            try
            {
                after = WaitFor(
                    "the stand-in's body and the AI's signature added in the open window, and the pane's word that it chose",
                    () =>
                    {
                        string now = PaneControls.ReadStatus(opened.Window);
                        if (statuses.Count == 0 || statuses[^1] != now)
                        {
                            statuses.Add(now);
                        }

                        return ReadOpenDraftWhileThePaneWrites(draft.EntryId);
                    },
                    r => r.DraftText.Contains("Stand-in draft without a signature", StringComparison.Ordinal)
                         && r.SignatureText.Contains(aisChoice.BodyMarker, StringComparison.Ordinal)
                         && statuses[^1].EndsWith(chose, StringComparison.Ordinal));
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(
                    ex.Message + "\npane status, in order: " + string.Join(" -> ", statuses.Select(st => "\"" + st + "\""))
                    + "\nlast failed read of the open draft: " + (_lastOpenDraftReadError ?? "none")
                    + "\nprompts the stand-in received: " + standIn.Prompts().Count, ex);
            }

            IReadOnlyList<string> prompts = standIn.Prompts();
            _output.WriteLine($"no signature, then: draft {after.DraftParagraphs} paragraph(s), signature pictures {after.SignaturePictures} "
                + $"({after.SignaturePicturesLinked} linked), {prompts.Count} prompt(s) to the stand-in, pane status \"{statuses[^1]}\"");
            Assert.DoesNotContain(other.BodyMarker, after.SignatureText, StringComparison.Ordinal);
            Assert.DoesNotContain(aisChoice.BodyMarker, after.DraftText, StringComparison.Ordinal);
            Assert.Contains(prompts, p => p.Contains("## Available Signatures", StringComparison.Ordinal)
                                          && p.Contains(other.Name, StringComparison.Ordinal)
                                          && p.Contains(aisChoice.Name, StringComparison.Ordinal));
            Assert.True(after.SignaturePictures >= 1, "the added signature's picture must be in the draft");
            Assert.Equal(0, after.SignaturePicturesLinked);
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test without a signature");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>
    /// Q248: a draft an agent made without naming a signature has the account's default, and when the AI chooses that one
    /// the pane leaves it as it is - though it put in no signature itself, it reads the draft's as the AI's choice, link
    /// and all: Word holds a link as a field. Then "Select the best signature", answered with the same signature, puts it
    /// in over itself, as a person may ask it to: what that shows - the signature's text, its pictures and the mail's
    /// paragraphs - is measured, not asserted.
    /// </summary>
    private void DriveThePaneOnADraftWithTheDefaultIn()
    {
        using TestSignature other = TestSignature.Create(Marker, "E");
        using TestSignature byDefault = TestSignature.Create(Marker, "F", withLink: true);
        string body = "Stand-in draft with the default " + Marker + "\nIts second line.";
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: byDefault.Name, bodyAnswer: body);
        using HubNewMailDefault? hubDefault = HubNewMailDefault.Set(_fixture, byDefault.Name, _output);
        if (hubDefault == null)
        {
            return;
        }

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-default"),
            "The agent's text " + Marker, display: true, signature: null);
        try
        {
            Assert.Equal("accountDefault", draft.SignatureSource);
            Assert.Equal(byDefault.Name, draft.Signature);
            OpenDraftReading opened = WaitFor(
                "the draft's compose window with the account's default",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(byDefault.BodyMarker, StringComparison.Ordinal));
            _output.WriteLine("the default as the draft opened: " + Escaped(opened.SignatureText));
            Assert.Contains(TestSignature.LinkText, opened.SignatureText, StringComparison.Ordinal);
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            Assert.Empty(standIn.Prompts());
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            PaneControls.Click(edit);

            // The body, the signature request answered with the default - its process gone, the draft's own there - and then
            // time for the pane to put the answer in, which would end in its word that it chose.
            List<string> statuses = new List<string>();
            OpenDraftReading written;
            try
            {
                written = WaitFor(
                    "the stand-in's body in the open window, and its signature request answered",
                    () =>
                    {
                        string now = PaneControls.ReadStatus(opened.Window);
                        if (statuses.Count == 0 || statuses[^1] != now)
                        {
                            statuses.Add(now);
                        }

                        return ReadOpenDraftWhileThePaneWrites(draft.EntryId);
                    },
                    r => r.DraftText.Contains("Stand-in draft with the default", StringComparison.Ordinal)
                         && standIn.Prompts().Any(p => p.Contains("## Available Signatures", StringComparison.Ordinal))
                         && standIn.RunningCount() <= 1);
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(
                    ex.Message + "\npane status, in order: " + string.Join(" -> ", statuses.Select(st => "\"" + st + "\""))
                    + "\nlast failed read of the open draft: " + (_lastOpenDraftReadError ?? "none")
                    + "\nprompts the stand-in received: " + standIn.Prompts().Count, ex);
            }

            Thread.Sleep(5000);
            string status = PaneControls.ReadStatus(opened.Window);
            OpenDraftReading kept = ReadOpenDraftWhileThePaneWrites(draft.EntryId) ?? written;
            _output.WriteLine($"the default in, then: pane status \"{status}\", signature pictures {kept.SignaturePictures} "
                + $"({kept.SignaturePicturesLinked} linked), {standIn.Prompts().Count} prompt(s) to the stand-in, the signature's text "
                + (string.Equals(opened.SignatureText, kept.SignatureText, StringComparison.Ordinal) ? "as it opened" : "not as it opened"));
            Assert.DoesNotContain("The AI chose the signature", status, StringComparison.Ordinal);
            Assert.Contains(byDefault.BodyMarker, kept.SignatureText, StringComparison.Ordinal);
            Assert.DoesNotContain(other.BodyMarker, kept.SignatureText, StringComparison.Ordinal);
            Assert.Equal(opened.SignaturePictures, kept.SignaturePictures);
            Assert.Contains(standIn.Prompts(), p => p.Contains("## Available Signatures", StringComparison.Ordinal)
                                                    && p.Contains(other.Name, StringComparison.Ordinal)
                                                    && p.Contains(byDefault.Name, StringComparison.Ordinal));

            // What putting it in over itself shows: "Select the best signature", answered with the same signature.
            IntPtr selectButton = WaitForWindow(
                "the pane's Select the best signature button",
                () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Select the best signature"));
            PaneControls.Click(selectButton);
            _ = WaitFor<bool?>(
                "the pane's word that it put the default in again through Select the best signature",
                () => PaneControls.ReadStatus(opened.Window).Contains("Applied signature \"" + byDefault.Name + "\"", StringComparison.Ordinal) ? true : null,
                applied => applied == true);

            // Read once the pane has said so, which it does once the signature and its pictures are in.
            OpenDraftReading again = WaitFor(
                "the draft once the pane put the default in again", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId), _ => true);
            bool sameText = string.Equals(again.SignatureText, kept.SignatureText, StringComparison.Ordinal);
            _output.WriteLine($"MEASURED the default put in over itself: its text {(sameText ? "the same" : "changed")}, pictures in it "
                + $"{kept.SignaturePictures} -> {again.SignaturePictures} ({kept.SignaturePicturesLinked} -> {again.SignaturePicturesLinked} linked), "
                + $"in the whole mail {kept.MailPictures} -> {again.MailPictures}, the mail's paragraphs {kept.MailParagraphs} -> {again.MailParagraphs}");
            if (!sameText)
            {
                _output.WriteLine("MEASURED before: " + Escaped(kept.SignatureText) + "\nMEASURED after:  " + Escaped(again.SignatureText));
            }
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test with the default");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveSelectSignatureOverAPersonsOwn()
    {
        using TestSignature first = TestSignature.Create(Marker, "K");
        using TestSignature second = TestSignature.Create(Marker, "L");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: second.Name, bodyAnswer: "No text was asked for " + Marker);
        string agentsText = "The agent's text " + Marker;
        string typed = "Typed in the signature " + Marker;

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-ownwords"),
            agentsText, display: true, signature: first.Name);
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(first.BodyMarker, StringComparison.Ordinal));
            IntPtr select = WaitForWindow(
                "the pane's Select the best signature button",
                () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Select the best signature"));

            // 1. A line typed right in front of the signature, which Word takes into it.
            PutInFrontOfTheSignature(draft, at => ((dynamic)at).InsertBefore(typed + "\r"));
            OpenDraftReading own = ReadOpenDraftWhileThePaneWrites(draft.EntryId)!;
            Assert.Contains(typed, own.SignatureText, StringComparison.Ordinal);
            PressTwice(own, second);

            // 2. A picture there. The signature that is in the draft now has one itself.
            standIn.AnswerSignaturesWith(first.Name);
            PutInFrontOfTheSignature(draft, at =>
            {
                object pictures = ((dynamic)at).InlineShapes;
                try
                {
                    ComObjects.Release(((dynamic)pictures).AddPicture(first.PicturePath, false, true));
                }
                finally
                {
                    ComObjects.Release(pictures);
                }
            });
            own = ReadOpenDraftWhileThePaneWrites(draft.EntryId)!;
            Assert.Equal(2, own.SignaturePictures);
            PressTwice(own, first);

            void PressTwice(OpenDraftReading before, TestSignature chosen)
            {
                _output.WriteLine("a person's own in the signature: \"" + Escaped(before.SignatureText) + "\", pictures " + before.SignaturePictures);
                int prompts = standIn.Prompts().Count;
                ClickOnceEnabled(select);
                _ = WaitFor<string>("the pane's word that the signature holds something else", () => PaneControls.ReadStatus(opened.Window),
                    st => st.Contains(DraftReplacement.SignatureQuestion, StringComparison.Ordinal));
                Thread.Sleep(1000); // no double-click any more, as in PressDraftNewEmailTwice
                OpenDraftReading kept = ReadOpenDraftWhileThePaneWrites(draft.EntryId)!;
                Assert.Equal(before.SignatureText, kept.SignatureText);
                Assert.Equal(before.SignaturePictures, kept.SignaturePictures);
                Assert.Equal(prompts, standIn.Prompts().Count);

                ClickOnceEnabled(select);
                OpenDraftReading replaced = WaitFor(
                    "the chosen signature in place of it", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                    r => r.SignatureText.Contains(chosen.BodyMarker, StringComparison.Ordinal)
                         && PaneControls.ReadStatus(opened.Window).Contains("Applied signature \"" + chosen.Name + "\"", StringComparison.Ordinal));
                Assert.DoesNotContain(typed, replaced.SignatureText, StringComparison.Ordinal);
                Assert.Equal(1, replaced.SignaturePictures);
                Assert.Contains(agentsText, replaced.DraftText, StringComparison.Ordinal);
                Assert.Equal(prompts + 1, standIn.Prompts().Count);
            }
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of a person's own words in the signature");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveRequestsThatBringNoAnswer()
    {
        using TestSignature signature = TestSignature.Create(Marker, "G");
        string body = "Stand-in new draft " + Marker + "\nIts second line.";
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: body);
        string agentsText = "The agent's text " + Marker;

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-stop"),
            agentsText, display: true, signature: "none");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.DraftText.Contains(agentsText, StringComparison.Ordinal));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);

            // 1. A request that takes its time, begun with a double click, whose second click must not land on Stop: the pane
            // counts, Stop has the keyboard, and Stop ends it: Claude Code does not listen here, so it goes, with what it started.
            // A screen reader hears what the pane says, and not every second how long it has been.
            using ScreenReaderEar ear = new(PaneControls.PaneOf(edit));
            standIn.Behave(StandInBehaviour.Silent);
            string counted = WaitForAWorkingRequest(standIn, opened.Window, edit, PaneControls.DoubleClickWithTheMouse);
            IntPtr stop = WaitForWindow("the pane's Stop button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Stop"));
            WaitForTheKeyboardOn(stop);
            PaneControls.ParkPointer();
            _output.WriteLine($"a request that takes its time: pane status \"{counted}\", {PaneControls.Describe(stop)}, {PaneControls.Describe(edit)}");
            Assert.True(PaneControls.IsVisible(stop), "Stop must show while a request runs");
            Assert.False(PaneControls.IsEnabled(edit), "no second request may be started over a running one");
            System.Diagnostics.Stopwatch ending = System.Diagnostics.Stopwatch.StartNew();
            PaneControls.Click(stop);
            _ = WaitFor<string>("the pane's word that it stopped", () => PaneControls.ReadStatus(opened.Window),
                st => st.Contains(ClaudeProgressText.Stopped, StringComparison.Ordinal));
            AssertNothingRuns(standIn, "Stop", ending);
            Assert.False(PaneControls.IsVisible(stop), "Stop must go once nothing runs");
            Assert.True(PaneControls.IsEnabled(edit), "the pane must take the next request");
            WaitForTheKeyboardOn(edit);
            IReadOnlyList<string> heard = ear.Heard();
            _output.WriteLine("a screen reader heard: " + string.Join(" | ", heard));
            Assert.Contains(heard, h => h.Contains(ClaudeProgressText.Stopped, StringComparison.Ordinal));
            Assert.InRange(heard.Where(h => h.Contains("Working...", StringComparison.Ordinal)).Distinct().Count(), 0, 1);
            Assert.Equal(opened.DraftText, ReadOpenDraftWhileThePaneWrites(draft.EntryId)?.DraftText);

            // What the add-in in Outlook started Claude Code with, as the program it started was given it.
            (string folder, IReadOnlyList<string> arguments) = Assert.Single(standIn.Calls());
            _output.WriteLine("Claude Code was given: " + string.Join(" ", arguments.Select(a => a.Length == 0 ? "\"\"" : a)) + "\nin " + folder);
            Assert.Equal(T1.ClaudeRequestTests.TheLine.Concat(new[] { "--model", "opus" }), arguments);
            Assert.StartsWith(ClaudeWorkFolder.Prepare(), folder, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Rewrite this mail. " + Marker, Assert.Single(standIn.Prompts()), StringComparison.Ordinal);

            // 2. A request that fails says why, and the draft stays.
            standIn.Behave(StandInBehaviour.Failing);
            ClickOnceEnabled(edit);
            string failed = WaitFor<string>("the pane's word that the request failed, and why", () => PaneControls.ReadStatus(opened.Window),
                st => st.Contains(ClaudeCliStandIn.FailureText, StringComparison.Ordinal));
            _output.WriteLine("a request that fails: pane status \"" + failed + "\"");
            AssertNothingRuns(standIn, "the failure", System.Diagnostics.Stopwatch.StartNew());
            Assert.Equal(opened.DraftText, ReadOpenDraftWhileThePaneWrites(draft.EntryId)?.DraftText);

            // 3. "Draft new email" on a draft that holds something: one press asks and takes the question back.
            standIn.Behave(StandInBehaviour.Answering);
            int before = standIn.Prompts().Count;
            IntPtr fresh = WaitForWindow("the pane's Draft new email button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Draft new email"));
            ClickOnceEnabled(fresh);
            _ = WaitForWindow("the question on the button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", DraftReplacement.Question));
            _ = WaitForWindow("the question taken back", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Draft new email"));
            Assert.Equal(before, standIn.Prompts().Count);

            ClickFromAnotherProgram(standIn, opened.Window, fresh, prompt);

            // And two presses replace it.
            PressDraftNewEmailTwice(standIn, opened.Window, fresh);
            OpenDraftReading replaced = WaitFor(
                "the new draft in place of the old", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                r => r.DraftText.Contains("Stand-in new draft", StringComparison.Ordinal));
            Assert.DoesNotContain(agentsText, replaced.DraftText, StringComparison.Ordinal);
            string asked = standIn.Prompts()[before];
            Assert.Contains("Rewrite this mail. " + Marker, asked, StringComparison.Ordinal);
            Assert.DoesNotContain(agentsText, asked, StringComparison.Ordinal);
            _output.WriteLine("\"Draft new email\": asked first, then replaced the draft, and sent nothing of the old one");
            AssertOnlyTheDraftsOwnRuns(standIn);

            // 4. The draft closes while Claude works: nobody waits for the answer, and nothing keeps running.
            standIn.Behave(StandInBehaviour.Silent);
            _ = WaitForAWorkingRequest(standIn, opened.Window, edit);
            ending = System.Diagnostics.Stopwatch.StartNew();
            Assert.True(LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker), "the draft's window must be open to be closed");
            AssertNothingRuns(standIn, "closing the draft", ending);
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of requests without an answer");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>
    /// The click with which a person comes back from another program counts: on "Draft new email", which asks and does
    /// nothing else, and in the instruction box, which has the keyboard after it. Office dropped it until 2026-12-29.
    /// Outlook's main window sometimes brings itself over the draft at that moment, once, and takes the click before the pane
    /// has it (runbook section 4.27). That click says nothing of the pane, so the test writes it down and clicks once more.
    /// </summary>
    private void ClickFromAnotherProgram(ClaudeCliStandIn standIn, IntPtr window, IntPtr fresh, IntPtr prompt)
    {
        using Q149ForegroundHolder other = new(alsoWatch: window);
        int asked = standIn.Prompts().Count;
        IntPtr clicked = IntPtr.Zero;
        long mark = 0;
        void Click(IntPtr control)
        {
            clicked = control;
            Assert.True(other.TakeForeground(), "the other program did not come to the front");
            Thread.Sleep(500);
            Assert.True(PaneControls.IsOnTop(control), "another window lies over the pane");
            mark = other.Mark();
            PaneControls.PressTheMouse(control);
            PaneControls.ParkPointer();
        }

        void Tell(string how) => _output.WriteLine($"a click from another program {how}, pressed after +{mark} ms: {StateOf(window, clicked)}, {PaneControls.WhatLiesOver(clicked)}, {standIn.Prompts().Count - asked} request(s) since. "
            + "What came to the front: " + string.Join(" | ", other.AwaySince(mark).Changes) + ". What Windows told of Outlook, the first 60:\n  " + string.Join("\n  ", other.ToldSince(mark).Take(60)));

        try
        {
            Click(fresh);
            if (WaitFor<bool?>(
                "the question on the button, or Outlook's main window over the draft",
                () => PaneControls.Find(window, "WindowsForms10.BUTTON", DraftReplacement.Question) != IntPtr.Zero ? false : OutlooksMainWindowIsInFront() ? true : null,
                _ => true) == true)
            {
                Tell("that Outlook's main window took, not the pane");
                Assert.True(Q149ForegroundHolder.BringForward(window), "the draft's window did not come to the front again");
                Click(fresh);
            }

            _ = WaitForWindow("the question on the button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", DraftReplacement.Question));
            WaitForTheKeyboardOn(fresh);
            Tell("on the button");
            _ = WaitForWindow("the question taken back", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Draft new email"));
            Click(prompt);
            WaitForTheKeyboardOn(prompt);
            Thread.Sleep(1000);
            Assert.Equal(prompt, Q149ForegroundHolder.KeyboardIsAt()); // Outlook does not give it back to the mail
            Tell("in the instruction box");
        }
        catch (Exception)
        {
            Tell("that did not do what it has to");
            throw;
        }
    }

    private bool OutlooksMainWindowIsInFront() =>
        OutlookWindowReadings.Take(Marker).Any(f => f.Kind == "main" && f.Handle == TestWin32.GetForegroundWindow());

    /// <summary>What the pane says, and where the keyboard and the front are: for a test's output.</summary>
    private static string StateOf(IntPtr window, IntPtr button) =>
        "the pane says \"" + PaneControls.ReadStatus(window) + "\", the button is " + PaneControls.Describe(button)
        + ", the keyboard is on " + PaneControls.Describe(Q149ForegroundHolder.KeyboardIsAt())
        + ", the draft's window is in front: " + (TestWin32.GetForegroundWindow() == window);

    private void DriveAWindowOpenBeforeTheAddIn()
    {
        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-before"),
            "The agent's text " + Marker, display: true, signature: "none");
        try
        {
            IntPtr window = WaitFor(
                "the draft's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker), r => r.Window != IntPtr.Zero).Window;
            IntPtr Pane() => PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft");
            _ = WaitForWindow("the pane of the add-in that runs", Pane);
            try
            {
                _ = WithAddIn(addIn => addIn.Connect = false);
                _ = WaitFor<bool?>("the pane to go with the add-in", () => Pane() == IntPtr.Zero ? true : null, gone => gone == true);
            }
            finally
            {
                _ = WithAddIn(addIn => addIn.Connect = true);
            }

            _ = WaitFor<bool?>("the add-in to answer again", () => WithAddIn(addIn => (object?)addIn.Object != null) ? true : null, up => up == true);
            _ = WaitForWindow("the pane, with nobody coming back to the window", Pane);
            Assert.True(ToggleReadsPressed(draft.EntryId), "the AI Assistant toggle must read pressed while that pane shows");
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test on a window from before the add-in");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>
    /// "Draft new email" on a mail with nothing in it but a signature with a picture: that is what a person opens, and it
    /// must start at once - the signature and its picture are not something it would replace.
    /// </summary>
    private void DriveANewDraftOverAnEmptyOne()
    {
        using TestSignature signature = TestSignature.Create(Marker, "H");
        string body = "Stand-in draft in an empty mail " + Marker;
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: body);

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-empty"),
            body: null, display: true, signature: signature.Name, bodyHtml: "<p>&nbsp;</p>");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the empty draft's compose window with its signature",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(signature.BodyMarker, StringComparison.Ordinal));
            _output.WriteLine($"an empty draft: its text \"{Escaped(opened.DraftText)}\", pictures in its signature {opened.SignaturePictures}");
            Assert.True(string.IsNullOrWhiteSpace(opened.DraftText), "the draft must be empty for this test: " + Escaped(opened.DraftText));
            Assert.True(opened.SignaturePictures >= 1, "its signature must hold a picture for this test");
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr fresh = WaitForWindow("the pane's Draft new email button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Draft new email"));
            PaneControls.SetText(prompt, "Write this mail. " + Marker);
            ClickOnceEnabled(fresh);
            _ = WaitFor(
                "the stand-in's draft after one press", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                r => r.DraftText.Contains("Stand-in draft in an empty mail", StringComparison.Ordinal));
            _output.WriteLine("\"Draft new email\" on an empty draft started on one press");
            AssertOnlyTheDraftsOwnRuns(standIn);
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test on an empty draft");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveTypingWhileClaudeWorks()
    {
        using TestSignature signature = TestSignature.Create(Marker, "J");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "No answer was chosen " + Marker);
        string agentsText = "The agent's text " + Marker;
        string[] typed = Enumerable.Range(1, 4).Select(n => $"Typed while Claude worked, {n} {Marker}").ToArray();
        string[] answers = Enumerable.Range(1, 6).Select(n => $"Answer {n} {Marker}").ToArray();
        const string incorporating = "Incorporating changes since the last AI call... ";

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-typing"),
            agentsText, display: true, signature: "none");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.DraftText.Contains(agentsText, StringComparison.Ordinal));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            standIn.Behave(StandInBehaviour.Holding);

            // 1. Two calls are overtaken by what is typed, and the third, during which the mail is only saved, is not.
            ClickOnceEnabled(edit);
            string first = WaitForCall(standIn, 1);
            Assert.Contains(agentsText, first, StringComparison.Ordinal);
            Assert.DoesNotContain("## Your Previous Answer", first, StringComparison.Ordinal);
            TypeAtTheStart(draft, typed[0]);
            standIn.Release(answers[0]);

            string second = WaitForCall(standIn, 2);
            string said = WaitFor<string>("the pane's word that it takes the changes in", () => PaneControls.ReadStatus(opened.Window),
                st => st.Contains(incorporating, StringComparison.Ordinal));
            // The conversation has its last answer, and is told that it was not used.
            AssertHolds(second, "your last answer was not used", typed[0], agentsText);
            Assert.DoesNotContain(answers[0], second, StringComparison.Ordinal);
            string between = AssertDraft(draft, holds: new[] { typed[0], agentsText }, not: new[] { answers[0] });
            _output.WriteLine($"typed during the first call: the answer stayed out, pane status \"{said}\", draft \"{Escaped(between)}\"");
            TypeAtTheStart(draft, typed[1]);
            standIn.Release(answers[1]);

            string third = WaitForCall(standIn, 3);
            AssertHolds(third, "your last answer was not used", typed[0], typed[1]);
            Assert.DoesNotContain(answers[1], third, StringComparison.Ordinal);
            Assert.True(LiveOutlookTestMailer.SaveOpenDraft(Hub, draft.EntryId, Marker), "the draft's window must be open to be saved");
            standIn.Release(answers[2] + "\n" + typed[0] + "\n" + typed[1]);
            OpenDraftReading done = WaitFor(
                "the third answer in the draft, and the pane's word that it chose the signature", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                r => r.DraftText.Contains(answers[2], StringComparison.Ordinal)
                     && PaneControls.ReadStatus(opened.Window).Contains("The AI chose the signature", StringComparison.Ordinal));
            _output.WriteLine("the third call was left alone, but for a save: draft \"" + Escaped(done.DraftText) + "\"");
            string finished = AssertDraft(draft, holds: new[] { answers[2], typed[0], typed[1] }, not: new[] { answers[0], answers[1], agentsText });
            Assert.Equal(3, BodyPrompts(standIn).Count);
            AssertOnlyTheDraftsOwnRuns(standIn);

            // 2. Stop in the second call of a request: the draft stays as the person has it, the typed text in it, and the
            // conversation goes on after it.
            ClickOnceEnabled(edit);
            _ = WaitForCall(standIn, 4);
            TypeAtTheStart(draft, typed[2]);
            standIn.Release(answers[3]);
            _ = WaitForCall(standIn, 5);
            _ = WaitFor<string>("the pane's word that it takes the changes in", () => PaneControls.ReadStatus(opened.Window),
                st => st.Contains(incorporating, StringComparison.Ordinal));
            System.Diagnostics.Stopwatch ending = System.Diagnostics.Stopwatch.StartNew();
            PaneControls.Click(WaitForWindow("the pane's Stop button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Stop")));
            _ = WaitFor<string>("the pane's word that it stopped", () => PaneControls.ReadStatus(opened.Window),
                st => st.Contains(ClaudeProgressText.Stopped, StringComparison.Ordinal));
            _output.WriteLine($"stopped {ending.Elapsed.TotalSeconds:F1} s after Stop");
            AssertOnlyTheDraftsOwnRuns(standIn);
            _ = Assert.Single(BodyProcesses(standIn));
            Assert.Equal(typed[2] + "\n" + finished, AssertDraft(draft, holds: new[] { typed[2], answers[2] }, not: new[] { answers[3] }));

            // 3. "Draft new email": what stood in the draft goes into neither call, what was typed after the press does.
            PressDraftNewEmailTwice(
                standIn, opened.Window, WaitForWindow("the pane's Draft new email button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Draft new email")));
            string anew = WaitForCall(standIn, 6);
            TypeAtTheStart(draft, typed[3]);
            standIn.Release(answers[4]);
            string anewAgain = WaitForCall(standIn, 7);
            AssertHolds(anewAgain, "your last answer was not used", typed[3], DraftRound.TypedIntoANewEmail);
            foreach (string old in new[] { typed[0], typed[2], answers[2], agentsText })
            {
                Assert.DoesNotContain(old, anew, StringComparison.Ordinal);
                Assert.DoesNotContain(old, anewAgain, StringComparison.Ordinal);
            }

            standIn.Release(answers[5] + "\n" + typed[3]);
            _ = WaitFor(
                "the new draft in place of the old", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                r => r.DraftText.Contains(answers[5], StringComparison.Ordinal));
            _ = AssertDraft(draft, holds: new[] { answers[5], typed[3] }, not: new[] { typed[2], answers[2], answers[4] });
            _output.WriteLine("\"Draft new email\": the second call had what was typed after the press, and nothing of the old draft");
            Assert.Equal(7, BodyPrompts(standIn).Count);

            // A new email is a conversation of its own, and the one about the old text is gone.
            Assert.Equal(2, BodyProcesses(standIn).Count);
            AssertOnlyTheDraftsOwnRuns(standIn);
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of typing while Claude works");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveANewDraftOverObjects()
    {
        using TestSignature signature = TestSignature.Create(Marker, "N");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "New opening\nNew end");
        const string gone = "Done. The old draft is gone, with 1 picture and 1 table in it; Ctrl+Z brings it back.";

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-new-draft"),
            body: null, display: true, signature: signature.Name,
            bodyHtml: "<p>Dear <b>all</b></p><ul><li>milk</li></ul><table border=\"1\"><tr><td>Item</td><td>Cost</td></tr></table><p>Old end</p>");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window with its signature",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(signature.BodyMarker, StringComparison.Ordinal));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr fresh = WaitForWindow("the pane's Draft new email button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Draft new email"));
            string old = string.Empty;
            InTheDraft(draft, document =>
            {
                OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => shapes.AddPicture(signature.PicturePath, false, true, at));
                old = OpenDraftDocument.Whole(document);
                _output.WriteLine("old:       " + old + ", first line " + LookOfTheFirstLine(document));
                Assert.NotEqual(PlainLine, LookOfTheFirstLine(document));
            });
            Assert.Contains("tables 1 ", old, StringComparison.Ordinal);

            // 1. Nothing but the new text is left of the draft, in the mail's own font, and one undo brings all of it back.
            PaneControls.SetText(prompt, "Write it again. " + Marker);
            PressDraftNewEmailTwice(standIn, opened.Window, fresh);
            WaitForThePanesWord(opened.Window, standIn, gone);
            string after = string.Empty;
            InTheDraft(draft, document =>
            {
                after = OpenDraftDocument.Whole(document);
                _output.WriteLine("new:       " + after + ", first line " + LookOfTheFirstLine(document));
                Assert.Equal(PlainLine, LookOfTheFirstLine(document));
            });
            Assert.Contains("tables 0 ", after, StringComparison.Ordinal);
            Assert.Contains("text \"New opening\\x0DNew end\\x0D", after, StringComparison.Ordinal);
            Assert.DoesNotContain("Old end", after, StringComparison.Ordinal);
            Assert.DoesNotContain("milk", after, StringComparison.Ordinal);
            Assert.All(BodyPrompts(standIn), asked => Assert.DoesNotContain("Old end", asked, StringComparison.Ordinal));
            InTheDraft(draft, document => Assert.True((bool)((dynamic)document).Undo(1)));
            InTheDraft(draft, document => Assert.Equal(old, OpenDraftDocument.Whole(document)));

            // 2. A picture put in after the press is the person's: Claude is told of it, and it is in the new draft.
            standIn.Behave(StandInBehaviour.Holding);
            int before = BodyPrompts(standIn).Count;
            PressDraftNewEmailTwice(standIn, opened.Window, fresh);
            _ = WaitForCall(standIn, before + 1);
            TypeAtTheStart(draft, "Look at this");
            InTheDraft(draft, document =>
            {
                OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) =>
                {
                    dynamic picture = shapes.AddPicture(signature.PicturePath, false, true, at);
                    picture.LockAspectRatio = 0;
                    picture.Width = 60;
                    picture.Height = 30;
                    return (object)picture;
                });
                old = OpenDraftDocument.Whole(document);
            });
            standIn.Release("Answer without it");
            string again = WaitForCall(standIn, before + 2);
            AssertHolds(again, "your last answer was not used", "[[picture:1 80x40]]Look at this", DraftRound.TypedIntoANewEmail);
            foreach (string left in new[] { "Old end", "milk", "Item | Cost", "Answer without it" })
            {
                Assert.DoesNotContain(left, again, StringComparison.Ordinal);
            }

            standIn.Release("New opening\n[[picture:1]]Look at this");
            WaitForThePanesWord(opened.Window, standIn, gone);
            InTheDraft(draft, document => after = OpenDraftDocument.Whole(document));
            _output.WriteLine("kept:      " + after);
            Assert.Equal(ShapesIn(old) - 1, ShapesIn(after));
            Assert.Contains("tables 0 ", after, StringComparison.Ordinal);
            Assert.Contains("text \"New opening\\x0D/Look at this\\x0D", after, StringComparison.Ordinal);
            Assert.DoesNotContain("Old end", after, StringComparison.Ordinal);
            InTheDraft(draft, document => Assert.True((bool)((dynamic)document).Undo(1)));
            InTheDraft(draft, document => Assert.Equal(old, OpenDraftDocument.Whole(document)));
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of a new draft over objects");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>A line without a list and without bold, as <see cref="LookOfTheFirstLine"/> says it.</summary>
    private const string PlainLine = "bold 0 list 0";

    private static string LookOfTheFirstLine(object document)
    {
        object line = ((dynamic)document).Paragraphs.Item(1).Range;
        try
        {
            return $"bold {(int)((dynamic)line).Bold} list {(int)((dynamic)line).ListFormat.ListType}";
        }
        finally
        {
            _ = Marshal.FinalReleaseComObject(line);
        }
    }

    /// <summary>The number of pictures in <see cref="OpenDraftDocument.Whole"/>.</summary>
    private static int ShapesIn(string whole) => int.Parse(whole.Split(' ')[1], System.Globalization.CultureInfo.InvariantCulture);

    private void DriveTypingInTheSelection()
    {
        using TestSignature signature = TestSignature.Create(Marker, "T");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "No answer was chosen");
        const string changed = "The user has also changed the text they had selected";

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-selection-typing"),
            body: null, display: true, signature: "none", bodyHtml: "<p>Line one</p><p>Line two of it</p>");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.DraftText.Contains("Line two of it", StringComparison.Ordinal));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr selection = WaitForWindow("the pane's Edit selection only button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit selection only"));
            PaneControls.SetText(prompt, "Say how many. " + Marker);
            standIn.Behave(StandInBehaviour.Holding);
            Select(draft, "two of");

            // 1. Typed inside the selected text: the answer to what it was stays out, the one to what it is goes over all of it.
            ClickOnceEnabled(selection);
            _ = WaitForCall(standIn, 1);
            InTheDraft(draft, document =>
            {
                object typed = ((dynamic)document).Range(OpenDraftDocument.Find(document, "two of").Start + 3, OpenDraftDocument.Find(document, "two of").Start + 3);
                ((dynamic)typed).InsertAfter(" or three");
                _ = Marshal.FinalReleaseComObject(typed);
            });
            standIn.Release("an answer to the old words");
            string again = WaitForCall(standIn, 2);
            AssertHolds(again, "two or three of", "your last answer was not used", changed);
            Assert.DoesNotContain("an answer to the old words", again, StringComparison.Ordinal);
            Assert.Contains("Line two or three of it", AssertDraft(draft, holds: new[] { "Line one" }, not: new[] { "an answer" }), StringComparison.Ordinal);
            standIn.Release("four of");
            WaitForThePanesWord(opened.Window, standIn, "Done!");
            Assert.Contains("Line four of it", AssertDraft(draft, holds: new[] { "Line one" }, not: new[] { "three" }), StringComparison.Ordinal);
            InTheDraft(draft, document => Assert.True((bool)((dynamic)document).Undo(1)));
            string typedIn = AssertDraft(draft, holds: new[] { "Line one", "Line two or three of it" }, not: Array.Empty<string>());
            _output.WriteLine("typed in the selection: the answer went over all of it, and one undo gave back \"" + Escaped(typedIn) + "\"");

            // 2. Deleted while Claude works: there is nothing left for the answer to replace.
            Select(draft, "three of");
            ClickOnceEnabled(selection);
            _ = WaitForCall(standIn, 3);
            InTheDraft(draft, document =>
            {
                (int start, int end) = OpenDraftDocument.Find(document, "three of");
                object deleted = ((dynamic)document).Range(start, end);
                ((dynamic)deleted).Delete();
                _ = Marshal.FinalReleaseComObject(deleted);
            });
            string left = AssertDraft(draft, holds: new[] { "Line one", "Line two or" }, not: new[] { "three" });
            standIn.Release("nowhere to go");
            WaitForThePanesWord(opened.Window, standIn, "The text you selected is no longer in the draft. Claude's answer was not put in, and the draft is as you have it.");
            Assert.Equal(left, AssertDraft(draft, holds: Array.Empty<string>(), not: new[] { "nowhere to go" }));
            Assert.Equal(3, standIn.Prompts().Count);
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of typing in the selection");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void Select(DraftOutcome draft, string words) => InTheDraft(draft, document =>
    {
        (int start, int end) = OpenDraftDocument.Find(document, words);
        OpenDraftDocument.Select(document, start, end);
    });

    /// <summary>The prompts for a draft's text, oldest first: the requests for a signature that follow one left out.</summary>
    private static IReadOnlyList<string> BodyPrompts(ClaudeCliStandIn standIn) =>
        standIn.Prompts().Where(p => !p.Contains("## Available Signatures", StringComparison.Ordinal)).ToList();

    /// <summary>The Claude Code processes that the requests for a draft's text went to, each once.</summary>
    private static IReadOnlyList<int> BodyProcesses(ClaudeCliStandIn standIn) =>
        standIn.Messages().Where(m => !m.Sent.Words.Contains("## Available Signatures", StringComparison.Ordinal)).Select(m => m.Process).Distinct().ToList();

    /// <summary>The prompt of a request's call, once it has come: the <paramref name="number"/>th for a draft's text.</summary>
    private static string WaitForCall(ClaudeCliStandIn standIn, int number) =>
        WaitFor("call " + number + " for the draft's text", () => BodyPrompts(standIn), calls => calls.Count >= number)[number - 1];

    private static void AssertHolds(string prompt, params string[] texts) =>
        Assert.All(texts, text => Assert.Contains(text, prompt, StringComparison.Ordinal));

    /// <summary>The open draft's text, after checking what it holds and what it does not.</summary>
    private string AssertDraft(DraftOutcome draft, string[] holds, string[] not)
    {
        string text = WaitFor("the open draft", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId), _ => true).DraftText;
        Assert.All(holds, held => Assert.Contains(held, text, StringComparison.Ordinal));
        Assert.All(not, absent => Assert.DoesNotContain(absent, text, StringComparison.Ordinal));
        return text;
    }

    /// <summary>A line typed above the text of the draft in its open window, as a person does it while Claude works.</summary>
    private void TypeAtTheStart(DraftOutcome draft, string line) =>
        Assert.True(
            LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, document =>
            {
                object start = ((dynamic)document).Range(0, 0);
                try
                {
                    ((dynamic)start).InsertBefore(line + "\r");
                }
                finally
                {
                    _ = Marshal.FinalReleaseComObject(start);
                }
            }),
            "no open window shows the draft");

    /// <summary>Work right in front of the draft's signature in its open window, where a person's cursor can stand.</summary>
    private void PutInFrontOfTheSignature(DraftOutcome draft, Action<object> put) =>
        Assert.True(
            LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, document =>
            {
                object bookmarks = ((dynamic)document).Bookmarks;
                object? at = null;
                try
                {
                    ((dynamic)bookmarks).ShowHidden = true;
                    at = ((dynamic)bookmarks).Item(ComposeDocument.SignatureBookmark).Range;
                    ((dynamic)at).SetRange(((dynamic)at).Start, ((dynamic)at).Start);
                    put(at);
                }
                finally
                {
                    ComObjects.Release(at);
                    ComObjects.Release(bookmarks);
                }
            }),
            "no open window shows the draft");

    /// <summary>
    /// The button pressed, and pressed again on its question once that is no double-click any more. A slow machine can let the question lapse between the two, so
    /// they are tried again until the request comes.
    /// </summary>
    private static void PressDraftNewEmailTwice(ClaudeCliStandIn standIn, IntPtr window, IntPtr fresh)
    {
        int before = standIn.Prompts().Count;
        for (int attempt = 0; attempt < 5 && standIn.Prompts().Count == before; attempt++)
        {
            ClickOnceEnabled(fresh);
            _ = WaitForWindow("the question on the button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", DraftReplacement.Question));
            Thread.Sleep(1000); // Windows' double-click time is 0.5 s unless a person changed it, 0.9 s at most
            ClickOnceEnabled(fresh);
            for (int look = 0; look < 30 && standIn.Prompts().Count == before; look++)
            {
                Thread.Sleep(200);
            }
        }
    }

    /// <summary>
    /// "Edit current draft" clicked, and the stand-in, silent, seen working: it and the process it started run, and the
    /// pane's line counts the time. That line.
    /// </summary>
    private static string WaitForAWorkingRequest(ClaudeCliStandIn standIn, IntPtr window, IntPtr edit, Action<IntPtr>? click = null)
    {
        ClickOnceEnabled(edit, click);
        try
        {
            _ = WaitFor("Claude Code and the process it started", () => standIn.RunningCount(), n => n == 2);
        }
        catch (TimeoutException ex)
        {
            throw new TimeoutException(ex.Message + "; " + StateOf(window, edit), ex);
        }

        return WaitFor<string>("the pane's running time, and what Claude Code said it was doing", () => PaneControls.ReadStatus(window),
            st => System.Text.RegularExpressions.Regex.IsMatch(st, @"Working\.\.\. (?:[1-9]\d* s|\d+ min \d+ s) \(thinking\)"));
    }

    /// <summary>A click on a button the pane has not switched back on yet would be lost.</summary>
    private static void ClickOnceEnabled(IntPtr button, Action<IntPtr>? click = null)
    {
        _ = WaitFor<bool?>("the button to be on: " + PaneControls.Describe(button), () => PaneControls.IsEnabled(button) ? true : null, on => on == true);
        (click ?? PaneControls.Click)(button);
    }

    private static void WaitForTheKeyboardOn(IntPtr control)
    {
        string wanted = PaneControls.Describe(control);
        _ = WaitFor<string>("the keyboard on " + wanted, () => PaneControls.Describe(Q149ForegroundHolder.KeyboardIsAt()), at => at == wanted);
    }

    private void AssertNothingRuns(ClaudeCliStandIn standIn, string after, System.Diagnostics.Stopwatch since)
    {
        _ = WaitFor("no Claude Code process after " + after, () => standIn.RunningCount(), n => n == 0);
        _output.WriteLine($"no Claude Code process {since.Elapsed.TotalSeconds:F1} s after {after}");
    }

    /// <summary>
    /// One Claude Code process runs: the one that keeps the conversation about the draft open for its next request. No
    /// choice of a signature follows any more that has not begun yet, so it is looked at twice.
    /// </summary>
    private void AssertOnlyTheDraftsOwnRuns(ClaudeCliStandIn standIn)
    {
        _ = WaitFor("one Claude Code process, the draft's own", () => standIn.RunningCount(), n => n == 1);
        Thread.Sleep(3000);
        _ = WaitFor("one Claude Code process, the draft's own, three seconds later", () => standIn.RunningCount(), n => n == 1);
        _output.WriteLine("one Claude Code process runs, the draft's own");
    }

    /// <summary>The draft closed and gone, and what the test leaves on screen, for the headless tests that count Outlook's windows after it.</summary>
    private void CloseAndDelete(DraftOutcome draft, string when)
    {
        LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
        TryDeleteArtifact(draft.EntryId);
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        PaneControls.ParkPointer();
        _output.WriteLine(UserVisibleWindows.List(when, UserVisibleWindows.Take(), OutlookAI.Core.Com.ComposeSurface.CountUserVisibleWindows()));
    }

    /// <summary>A signature's text for the output, every control character shown as its code: a field's marks among them.</summary>
    private static string Escaped(string text)
    {
        StringBuilder shown = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            _ = c == '\r' ? shown.Append("\\r") : c < ' ' ? shown.Append("\\u").Append(((int)c).ToString("X4", System.Globalization.CultureInfo.InvariantCulture)) : shown.Append(c);
        }

        return shown.ToString();
    }

    /// <summary>
    /// A test signature made the hub account's default for new mail, through manage_signature in the profile Outlook runs,
    /// until disposed: then both of the hub's defaults are put back exactly, and the Phase-4 fixture's registry snapshot
    /// holds the run to that.
    /// </summary>
    private sealed class HubNewMailDefault : IDisposable
    {
        private readonly RawRegistryValues _before;

        private HubNewMailDefault(RawRegistryValues before)
        {
            _before = before;
        }

        /// <summary>Null, said in <paramref name="output"/>, where the hub account is not in the running profile's account list: G1's rule.</summary>
        public static HubNewMailDefault? Set(LivePhase4Fixture fixture, string signature, ITestOutputHelper output)
        {
            string profile = fixture.VerifySession.GetProfileName();
            SignatureDefaultsRow? hub = fixture.HubSignatureRow(profile);
            if (hub == null)
            {
                fixture.Settings.RequireProductionPopulation("the hub account in the running profile's account list");
                output.WriteLine("PROVED NOTHING about the account's default: the hub account is not in the running profile's account list.");
                return null;
            }

            HubNewMailDefault set = new HubNewMailDefault(LivePhase4Fixture.CaptureDefaults(hub));
            try
            {
                fixture.SetDefaultSignature(signature, profile, hub.Account, "new");
            }
            catch
            {
                set.Dispose();
                throw;
            }

            return set;
        }

        public void Dispose() => _before.Restore();
    }

    /// <summary>
    /// The compose ribbon's AI Assistant toggle for the window showing <paramref name="entryId"/>, as its getPressed
    /// callback answers: the add-in's <c>IsAIAssistantPressed</c>, which hands the callback the window as Office does.
    /// </summary>
    private static bool ToggleReadsPressed(string entryId) => WithAddInAutomation(automation => (bool)automation.IsAIAssistantPressed(entryId));

    /// <summary>That window's toggle pressed, as a click presses it: the add-in's <c>ToggleAIAssistant</c>.</summary>
    private static void PressToggle(string entryId) => WithAddInAutomation(automation =>
    {
        automation.ToggleAIAssistant(entryId);
        return true;
    });

    /// <summary>The loaded add-in's automation object (COMAddIn.Object), handed to <paramref name="call"/>, every reference released after.</summary>
    private static T WithAddInAutomation<T>(Func<dynamic, T> call) => WithAddIn(addIn =>
    {
        object? automation = addIn.Object;
        try
        {
            Assert.True(automation != null, "the OutlookAI add-in answers with no automation object (COMAddIn.Object): it is not connected");
            return call(automation!);
        }
        finally
        {
            ComObjects.Release(automation);
        }
    });

    /// <summary>The add-in as Outlook lists it (COMAddIn), handed to <paramref name="call"/>, every reference released after.</summary>
    private static T WithAddIn<T>(Func<dynamic, T> call)
    {
        object app = OutlookAutomation.CreateApplication();
        object? addIns = null;
        object? addIn = null;
        try
        {
            addIns = ((dynamic)app).COMAddIns;
            addIn = ((dynamic)addIns).Item("OutlookAI");
            return call(addIn!);
        }
        finally
        {
            ComObjects.Release(addIn);
            ComObjects.Release(addIns);
            ComObjects.Release(app);
        }
    }

    /// <summary>The last read of the open draft that failed while the pane wrote it, for a timeout to name.</summary>
    private string? _lastOpenDraftReadError;

    /// <summary>How often the open draft is read for two readings that are the same.</summary>
    private const int MostReadings = 5;

    /// <summary>
    /// The open draft, read while the pane may be writing it. A read that fails on a COM error is "not yet",
    /// not a failure: the pane's signature write takes the signature's bookmark away for a moment, and "The
    /// requested member of the collection does not exist" is what a read then gets (OutlookAI-Indexed,
    /// 2026-11-18, at 51aba60, just after "Select the best signature" was clicked). So is one that could not tell what
    /// the draft holds, because the draft got shorter between two of its questions (OutlookAI-Unindexed3, 2026-12-30). A
    /// timeout names the last such error.
    /// </summary>
    private OpenDraftReading? ReadOpenDraftWhileThePaneWrites(string entryId)
    {
        try
        {
            // Each reading asks Outlook several things, and the pane can write between two of them: the pictures of before
            // then stand beside the text of after (2026-12-29). Two readings that are the same are one moment's.
            OpenDraftReading? last = null;
            for (int i = 0; i < MostReadings; i++)
            {
                OpenDraftReading? now = LiveOutlookTestMailer.ReadOpenDraft(Hub, entryId, Marker);
                if (now == null || now == last)
                {
                    return now;
                }

                last = now;
            }

            _lastOpenDraftReadError = "the draft was another one at each of " + MostReadings + " readings";
            return null;
        }
        catch (InvalidOperationException ex) when (ex.InnerException is COMException or InvalidOperationException)
        {
            _lastOpenDraftReadError = ex.InnerException.Message;
            return null;
        }
    }

    private static IntPtr WaitForWindow(string what, Func<IntPtr> find)
    {
        IntPtr? found = WaitFor<IntPtr?>(what, () => find() is IntPtr h && h != IntPtr.Zero ? h : null, h => h.HasValue);
        return found!.Value;
    }

    private static T WaitFor<T>(string what, Func<T?> read, Func<T, bool> done)
    {
        LiveWaitBudget wait = LiveWaitBudget.Of(PaneTimeout);
        T? last = default;
        while (true)
        {
            last = read();
            if (last != null && done(last))
            {
                return last;
            }

            if (!wait.HasTimeLeft)
            {
                throw new TimeoutException($"waited {PaneTimeout.TotalSeconds:F0} s for {what}; last seen: {last?.ToString() ?? "nothing"}");
            }

            Thread.Sleep(1000);
        }
    }

    private void TryDeleteArtifact(string entryId) => LiveDraftCleanup.DeleteItem(Hub, Marker, entryId);

    /// <summary>
    /// The pane's controls, found under the compose window by their Win32 class and caption - WinForms
    /// controls are real windows - and worked with the messages a person's typing and clicking send.
    /// </summary>
    internal static class PaneControls
    {
        private const uint WmSetText = 0x000C;
        private const uint BmClick = 0x00F5;

        /// <summary>The first child of <paramref name="window"/> whose class starts with <paramref name="classPrefix"/> and whose text is <paramref name="text"/> (any, when null).</summary>
        public static IntPtr Find(IntPtr window, string classPrefix, string? text)
        {
            IntPtr found = IntPtr.Zero;
            _ = TestWin32.EnumChildWindows(window, (child, _) =>
            {
                StringBuilder name = new StringBuilder(256);
                _ = NativeWindows.GetClassNameW(child, name, name.Capacity);
                if (!name.ToString().StartsWith(classPrefix, StringComparison.Ordinal))
                {
                    return true;
                }

                if (text != null && !string.Equals(ReadText(child), text, StringComparison.Ordinal))
                {
                    return true;
                }

                found = child;
                return false;
            }, IntPtr.Zero);
            return found;
        }

        /// <summary>The pane's status line, or empty: the WinForms label that is neither the title nor the version.</summary>
        public static string ReadStatus(IntPtr window)
        {
            List<string> labels = new List<string>();
            _ = TestWin32.EnumChildWindows(window, (child, _) =>
            {
                StringBuilder name = new StringBuilder(256);
                _ = NativeWindows.GetClassNameW(child, name, name.Capacity);
                if (name.ToString().StartsWith("WindowsForms10.STATIC", StringComparison.Ordinal))
                {
                    labels.Add(ReadText(child));
                }

                return true;
            }, IntPtr.Zero);
            return string.Join(" | ", labels.Where(l => l.Length > 0));
        }

        public static void SetText(IntPtr control, string text) => _ = SendMessageW(control, WmSetText, IntPtr.Zero, text);

        /// <summary>A control's class, text, and whether it is enabled and visible: for a test's output.</summary>
        public static string Describe(IntPtr control)
        {
            StringBuilder name = new StringBuilder(256);
            _ = NativeWindows.GetClassNameW(control, name, name.Capacity);
            return $"0x{control.ToInt64():X} {name} \"{ReadText(control)}\" enabled={IsWindowEnabled(control)} visible={NativeWindows.IsWindowVisible(control)}";
        }

        public static bool IsVisible(IntPtr control) => NativeWindows.IsWindowVisible(control);

        public static bool IsEnabled(IntPtr control) => IsWindowEnabled(control);

        public static void Click(IntPtr button) => _ = TestWin32.PostMessageW(button, BmClick, IntPtr.Zero, IntPtr.Zero);

        /// <summary>
        /// A click as a person's, in a window that is in front: unlike <see cref="Click"/>'s message it gives the button the
        /// keyboard.
        /// </summary>
        public static void ClickWithTheMouse(IntPtr button)
        {
            // A hint of Outlook's that lies there goes by itself. What does not fit in the pane is below its edge: Office LTSC 2021
            // opens a mail in a window too low for all of it on a test machine's screen (2026-12-30).
            for (int i = 0; i < 20; i++)
            {
                Assert.True(Q149ForegroundHolder.BringForward(Q149Native.GetAncestor(button, TopLevel)), "the button's window did not come to the front");
                Thread.Sleep(500);
                if (!IsInItsPane(button))
                {
                    // As its scroll bar does. InALowWindow_... shows that a person's wheel does it too.
                    _ = SendMessageW(PaneOf(button), WmVScroll, PageDown, IntPtr.Zero);
                    Thread.Sleep(200);
                }

                if (IsOnTop(button))
                {
                    PressTheMouse(button);
                    return;
                }
            }

            Assert.Fail("another window lies over the button: " + WhatLiesOver(button));
        }

        /// <summary>Scrolls the pane a control is in to its top, as its scroll bar does.</summary>
        public static void ScrollToTheTop(IntPtr control) => _ = SendMessageW(PaneOf(control), WmVScroll, ToTheTop, IntPtr.Zero);

        public static NativeWindows.RECT RectOf(IntPtr control)
        {
            Assert.True(NativeWindows.GetWindowRect(control, out NativeWindows.RECT place));
            return place;
        }

        /// <summary>The first line of its text that a text box shows, counted from 0.</summary>
        public static int FirstLineOf(IntPtr textBox) => (int)SendMessageW(textBox, EmGetFirstVisibleLine, IntPtr.Zero, IntPtr.Zero);

        /// <summary>The control that shows at a point of the screen.</summary>
        public static IntPtr At(int x, int y) => WindowFromPoint(new() { X = x, Y = y });

        /// <summary>Whether the pane shows the button's middle, and does not have to be scrolled to it.</summary>
        public static bool IsInItsPane(IntPtr button)
        {
            Assert.True(NativeWindows.GetWindowRect(PaneOf(button), out NativeWindows.RECT pane));
            NativeWindows.POINT middle = MiddleOf(button);
            return middle.Y >= pane.Top && middle.Y < pane.Bottom;
        }

        private const uint WmVScroll = 0x0115;
        private const uint EmGetFirstVisibleLine = 0x00CE;
        private static readonly IntPtr PageDown = 3;
        private static readonly IntPtr ToTheTop = 6;

        /// <summary>What a click on the button's middle would go to, and where the button, its pane and its window stand.</summary>
        public static string WhatLiesOver(IntPtr button)
        {
            NativeWindows.POINT middle = MiddleOf(button);
            IntPtr there = WindowFromPoint(middle);
            IntPtr itsWindow = Q149Native.GetAncestor(there, TopLevel);
            IntPtr window = Q149Native.GetAncestor(button, TopLevel);
            return NativeWindows.ClassNameOf(there) + " " + PlaceOf(there) + " in " + (itsWindow == window ? "the same window" : NativeWindows.ClassNameOf(itsWindow) + " " + PlaceOf(itsWindow))
                + "; the button " + PlaceOf(button) + ", its pane " + PlaceOf(PaneOf(button)) + ", its window " + PlaceOf(window);
        }

        private static string PlaceOf(IntPtr window) =>
            NativeWindows.GetWindowRect(window, out NativeWindows.RECT place) ? $"({place.Left},{place.Top})-({place.Right},{place.Bottom})" : "(gone)";

        /// <summary>Two such clicks on one place, whatever stands there at the second.</summary>
        public static void DoubleClickWithTheMouse(IntPtr button)
        {
            NativeWindows.POINT middle = MiddleOf(button);
            ClickWithTheMouse(button);
            Assert.True(TestInput.Click(middle.X, middle.Y), "Windows did not take the second click");
        }

        /// <summary>The click alone, wherever the button's window stands.</summary>
        public static void PressTheMouse(IntPtr button)
        {
            NativeWindows.POINT middle = MiddleOf(button);
            Assert.True(TestInput.Click(middle.X, middle.Y), "Windows did not take the click");
        }

        /// <summary>Whether a click on the button's middle goes to the button.</summary>
        public static bool IsOnTop(IntPtr button) => WindowFromPoint(MiddleOf(button)) == button;

        /// <summary>The window of its own, a mail's or a hint's, that a point of the screen shows.</summary>
        public static IntPtr TopLevelAt(int x, int y) => Q149Native.GetAncestor(WindowFromPoint(new() { X = x, Y = y }), TopLevel);

        /// <summary>The pane a control is in: the outermost window of Windows Forms around it.</summary>
        public static IntPtr PaneOf(IntPtr control)
        {
            IntPtr pane = control;
            for (IntPtr at = control; NativeWindows.ClassNameOf(at).StartsWith("WindowsForms10.", StringComparison.Ordinal); at = Q149Native.GetAncestor(at, Parent))
            {
                pane = at;
            }

            return pane;
        }

        private static NativeWindows.POINT MiddleOf(IntPtr button)
        {
            Assert.True(NativeWindows.GetWindowRect(button, out NativeWindows.RECT place));
            return new() { X = (place.Left + place.Right) / 2, Y = (place.Top + place.Bottom) / 2 };
        }

        private const uint Parent = 1;
        private const uint TopLevel = 2;

        /// <summary>
        /// Moves the pointer to the screen's bottom-left corner - Windows clamps the point to the screen - over the
        /// taskbar, where no Outlook window is: nothing of Outlook's is hovered, so none of its tooltips comes up.
        /// </summary>
        public static void ParkPointer() => _ = TestWin32.SetCursorPos(0, short.MaxValue);

        private static string ReadText(IntPtr window)
        {
            StringBuilder text = new StringBuilder(512);
            _ = TestWin32.GetWindowTextW(window, text, text.Capacity);
            return text.ToString();
        }

        [DllImport("user32.dll")]
        private static extern IntPtr WindowFromPoint(NativeWindows.POINT point);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessageW(IntPtr hWnd, uint msg, IntPtr wParam, string lParam);

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessageW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowEnabled(IntPtr hWnd);
    }
}
