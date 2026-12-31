// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A saved draft is the draft that was asked for (question 223 (a), 2026-12-28): one that reads back differently is an error
/// that names what differs (<see cref="DraftReadBack"/>); keys a person types in Outlook at that moment stay his; a draft that is open is changed in its window, which stays open with what a person typed
/// there; and an update that fails leaves that window as it was. No draft shows a window that was not asked for, the first in
/// an Outlook with no window included (<see cref="ComposeSurface.LoadWordUnseen"/>). T1 pins the comparisons and the order of
/// the steps; only Outlook can show that it stores, types and shows as they expect.
/// <para>In the lifecycle collection because it ends Outlook. Every draft is a tagged one in the hub (S2, S3).</para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LiveDraftAsAskedTests
{
    /// <summary>What a stop names as what did not run.</summary>
    internal const string Scenario = "drafts read back as asked";

    /// <summary>How long after a call the windows are watched: a window can show after the call returned.</summary>
    private const int SettleMs = 1_500;

    /// <summary>A key every 40 ms: a fast typist's pace, twice over.</summary>
    private const int TypingIntervalMs = 40;

    /// <summary>About twice as fast as Windows repeats a key that is held down, so that one falls in every gap of a call.</summary>
    private const int FastTypingIntervalMs = 15;

    /// <summary>The typing starts this long before each call.</summary>
    private const int TypingLeadMs = 400;

    /// <summary>The control number of the box that holds the To line in Outlook's compose window.</summary>
    private const int ToLine = 4117;

    /// <summary>
    /// A word that only the test signature has (<see cref="TestSignature.BodyMarker"/>): Word's HTML may break the signature's
    /// line between its words, and the marker at its end is in every text of the test's own.
    /// </summary>
    private const string SignatureWord = "testhandtekening";

    /// <summary>How long a start waits for Outlook's window (see <see cref="LiveDraftWindowPlaceTests"/>).</summary>
    private static readonly TimeSpan WindowBudget = TimeSpan.FromMinutes(10);

    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    /// <summary>
    /// Whether this test read or changed a draft's text in its window itself. Outlook crashes now and then in a later draft of
    /// the product's when somebody else's program looked into a signed one (runbook 4.15), so the tests after this one get
    /// another Outlook.
    /// </summary>
    private bool _lookedIntoAWindow;

    public LiveDraftAsAskedTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Hub;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void InAnOutlookWithNoWindow_TheFirstDraftOfEveryKindIsRight_AndNoneShowsAWindow()
    {
        SignatureDirectorySnapshot signatures = SignatureDirectorySnapshot.Capture();
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        using Q149ForegroundHolder person = new();
        try
        {
            string source = AMailToMyself("asked-source");
            string[] kinds = { "new", "reply", "replyall", "forward" };
            for (int i = 0; i < kinds.Length; i++)
            {
                string kind = kinds[i];
                NoWindow("a fresh Outlook for the first " + kind + " draft");

                // Every other time Windows lets any program take the foreground, as it does after a person has not touched the
                // keyboard for a while: a draft that asks for it then gets it.
                using Q149ForegroundLock? lockRunOut = i % 2 == 0
                    ? null
                    : Q149ForegroundLock.Set(person, 0, new Q149Attempt("ASKED", i), a => _output.WriteLine("lock read back: " + a.Get("lockReadBackMs")));
                string first = kind + (lockRunOut == null ? string.Empty : ", any program may take the foreground");
                DraftOutcome made = null!;
                Watched(person, "the first draft in this Outlook, " + first, () => made = Make(kind, source, "first", signature.Name));
                AssertIsWhatWasAsked(kind, made, Token(kind, "first"), SignatureWord);
                Assert.True(made.ComposeSurfacePromoted == null, "Word did not load unseen, so the draft's window was activated");

                DraftOutcome second = null!;
                Watched(person, "the second, " + kind, () => second = Make(kind, source, "second", signature.Name));
                AssertIsWhatWasAsked(kind, second, Token(kind, "second"), SignatureWord);

                string revised = Token(kind, "revised");
                Watched(person, "update_draft on the first, " + kind, () => Service.UpdateDraft(made.EntryId, body: "Herzien " + revised, display: false));
                string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, made.EntryId);
                AssertInOrder(kind, html, revised, SignatureWord);
                Assert.DoesNotContain(Token(kind, "first"), html, StringComparison.Ordinal);
            }
        }
        finally
        {
            CleanUp();
        }

        signatures.VerifyRealSignaturesUntouched();
    }

    /// <summary>
    /// The way left when an Outlook with no window refuses a draft's editor, or did not keep an edit: the next draft is made
    /// through its own window, activated for a moment, and the one after it shows nothing again.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void InAnOutlookWithNoWindowThatRefusedAnEditor_OneDraftIsMadeThroughItsWindow_AndTheNextShowsNothing()
    {
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        using Q149ForegroundHolder person = new();
        try
        {
            NoWindow("an Outlook that is told to have refused an editor");
            _ = RefusedAnEditor();
            DraftOutcome shown = Make("new", source: null, "refused", signature.Name);
            AssertIsWhatWasAsked("new", shown, Token("new", "refused"), SignatureWord);
            Assert.True(shown.ComposeSurfacePromoted == true, "the draft after a refused editor was not made through its window");

            DraftOutcome after = null!;
            Watched(person, "the draft after it", () => after = Make("new", source: null, "afterrefused", signature.Name));
            AssertIsWhatWasAsked("new", after, Token("new", "afterrefused"), SignatureWord);
        }
        finally
        {
            CleanUp();
        }
    }

    /// <summary>
    /// The same while a person works in Outlook's main window, where an editor is seldom refused: once the draft's window is
    /// hidden again, the main window has the keyboard. Until 2026-12-31 the window nobody saw kept it, and what was typed
    /// went nowhere (runbook section 4.27).
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void InAnOutlookThatRefusedAnEditorWhileItsWindowShows_ThatWindowHasTheKeyboardAgainAfterTheDraft()
    {
        try
        {
            Windowed();
            IntPtr main = OutlookWindowReadings.Take(_fixture.RunMarker).First(f => f.Visible && !f.Minimized && f.Kind == "main").Handle;
            ProcessStamp outlook = RefusedAnEditor();
            Assert.True(Q149ForegroundHolder.BringForward(main), "Outlook's main window did not come to the front");
            _ = Make("new", source: null, "windowed", signature: "none");
            Thread.Sleep(SettleMs);
            Assert.False(OutlookSessionRegistry.Default.TryRead()?.Find(outlook)?.DirectRefused, "the draft was not made through its window, so nothing was proved");
            Assert.Equal(main, TestWin32.GetForegroundWindow());
            Assert.NotEqual(IntPtr.Zero, Q149ForegroundHolder.KeyboardIsAt());
        }
        finally
        {
            CleanUp();
        }
    }

    /// <summary>
    /// The difference is made with a file of 21 MB, which Outlook does not take for an internet account ("bigger than the
    /// server allows"), and put right with a smaller one of that name. The other ways a draft can differ are T1's.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void ADraftThatIsNotWhatWasAsked_IsAnErrorThatNamesWhatDiffers_AndCanBePutRight()
    {
        string file = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + _fixture.RunMarker + ".txt");
        try
        {
            Windowed();
            File.WriteAllBytes(file, new byte[21 * 1024 * 1024]);
            int logged = AuditLines.Count(AuditLog.EffectiveLogPath);
            Exception? made = Record.Exception(() => MakeWith(file, "half"));
            _output.WriteLine("new_draft: " + (made == null ? "no error" : made.GetType().Name + ": " + made.Message));
            OperationOutcomeException error = Assert.IsType<OperationOutcomeException>(made);
            Assert.Equal(MutationOutcome.Applied, error.Outcome);
            Assert.Contains("What differs: " + DraftPart.Attachments + ".", error.Message, StringComparison.Ordinal);
            Match id = Regex.Match(error.Message, "entryId ([0-9A-Fa-f]{48,})");
            Assert.True(id.Success, "the error does not say which draft it is about");
            string line = TheLineAbout("new_draft_refused", id.Groups[1].Value, logged);
            Assert.Contains("reason=\"" + DraftNotAsAsked.Reason + "\"", line, StringComparison.Ordinal);

            // Both remedies the message names: update_draft with what is missing, and discard_draft.
            string draft = id.Groups[1].Value;
            File.WriteAllText(file, "half the size");
            _ = Assert.Single(Service.UpdateDraft(draft, attachments: new[] { file }, display: false).AttachmentsAdded ?? Array.Empty<string>());
            AssertInOrder("new", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft), Token("new", "half"), signature: null);
            Assert.Equal("discarded", Service.DiscardDraft(draft).Status);
        }
        finally
        {
            CleanUp();
            ScratchFiles.TryDeleteFile(file);
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void WhileAPersonTypesInOutlook_EveryDraftHasItsRecipientsAndItsTextAsAsked()
    {
        SignatureDirectorySnapshot signatures = SignatureDirectorySnapshot.Capture();
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        using Q149ForegroundHolder person = new();
        try
        {
            Windowed();
            string source = AMailToMyself("typing-source");
            IntPtr window = OutlookWindowReadings.Take(_fixture.RunMarker).First(f => f.Visible && !f.Minimized && f.Kind == "main").Handle;
            for (int round = 1; round <= 3; round++)
            {
                foreach (string kind in new[] { "new", "reply", "forward" })
                {
                    string label = "typing" + round.ToString(CultureInfo.InvariantCulture);
                    DraftOutcome draft = null!;
                    Typing(person, window, kind + " " + label, () => draft = Make(kind, source, label, signature.Name));
                    AssertIsWhatWasAsked(kind, draft, Token(kind, label), SignatureWord);

                    string revised = Token(kind, label + "revised");
                    UpdateDraftOutcome updated = null!;
                    Typing(person, window, "update_draft on " + kind + " " + label, () => updated = Service.UpdateDraft(draft.EntryId, body: "Herzien " + revised, display: false));
                    AssertRecipients(kind + " revised", updated.Recipients);
                    AssertInOrder(kind, LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId), revised, SignatureWord);
                }
            }
        }
        finally
        {
            CleanUp();
        }

        signatures.VerifyRealSignaturesUntouched();
    }

    /// <summary>
    /// The mail that is answered was written in Outlook too, so it has Outlook's own marks in it: one over its sender's
    /// signature, and one over the mail he answered. They are not the draft's: the new text and signature go above all of
    /// it, and every update leaves all of it.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AnAnswerToAMailWrittenInOutlook_KeepsItsSendersTextAndSignature()
    {
        SignatureDirectorySnapshot signatures = SignatureDirectorySnapshot.Capture();
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        try
        {
            string[] quoted = { "SENDERTEXT" + _fixture.RunMarker, "SENDERNAME" + _fixture.RunMarker, "FIRSTMAIL" + _fixture.RunMarker, QuoteToken };
            string source = AMailToMyself(
                "outlooks-own-marks",
                "<html><body><div class=WordSection1><p class=MsoNormal>Beste,</p><p class=MsoNormal>" + quoted[0] + "</p>"
                    + "<p class=MsoNormal><a name=\"_MailAutoSig\"><span style='mso-no-proof:yes'>" + quoted[1] + "</span></a></p>"
                    + "<p class=MsoNormal><a name=\"_MailOriginal\">" + quoted[2] + "</a></p>"
                    + "<p class=MsoNormal><span style='mso-bookmark:_MailOriginal'>" + quoted[3] + "</span></p></div></body></html>");
            string arrived = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, source);
            Assert.True(
                arrived.Contains("_MailAutoSig", StringComparison.Ordinal) && arrived.Contains("_MailOriginal", StringComparison.Ordinal),
                "the mail arrived without Outlook's marks, so nothing here was about them");
            foreach (string kind in new[] { "reply", "forward" })
            {
                foreach (string? name in new[] { signature.Name, "none" })
                {
                    string label = name == "none" ? "bare" : "signed";
                    string[] own = name == "none" ? Array.Empty<string>() : new[] { SignatureWord };
                    DraftOutcome draft = Make(kind, source, label, name);
                    string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId);
                    _output.WriteLine(kind + " " + label + ": marks " + string.Join(" ", Regex.Matches(html, "name=\"?(_Mail(?:AutoSig|Original))").Select(m => m.Groups[1].Value)));
                    AssertHasInOrder(kind + " " + label, html, new[] { Token(kind, label) }.Concat(own).Concat(quoted));

                    string revised = Token(kind, label + "revised");
                    _ = Service.UpdateDraft(draft.EntryId, body: "Herzien " + revised, display: false);
                    AssertHasInOrder(
                        kind + " " + label + ", its text replaced", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId),
                        new[] { revised }.Concat(own).Concat(quoted));

                    // The one that has none gets one, and the one that has it loses it.
                    _ = Service.UpdateDraft(draft.EntryId, signature: name == "none" ? signature.Name : "none", display: false);
                    AssertHasInOrder(
                        kind + " " + label + ", its signature changed", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId),
                        new[] { revised }.Concat(name == "none" ? new[] { SignatureWord } : Array.Empty<string>()).Concat(quoted));
                }
            }
        }
        finally
        {
            CleanUp();
        }

        signatures.VerifyRealSignaturesUntouched();
    }

    /// <summary>
    /// A reply that was started on a phone, in a browser or in another mail program has that program's mark on the quoted
    /// mail and none of Outlook's, and Word shows nothing of it: a new text is refused, and the draft stays as it is. That goes
    /// too for a draft whose window the person changed and Outlook saved, which has the HTML Word wrote.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AReplyStartedInAnotherMailProgram_KeepsTheMailItQuotes()
    {
        string? open = null;
        try
        {
            Windowed();
            foreach (string program in new[] { AsOutlooksApps, AsGmail, AsAppleMail })
            {
                string draft = open = AReplyStartedElsewhere("elsewhere", program);

                // One word each: Word puts a mark of its spelling check round one it does not know, and the full stop after that.
                void NoNewText(string when, params string[] text)
                {
                    string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft);
                    _output.WriteLine(when + ": " + Regex.Replace(html.Split("<body", 2)[^1], "\\s+", " "));
                    Exception refused = Assert.ThrowsAny<Exception>(() => Service.UpdateDraft(draft, body: "Herzien", display: false));
                    _output.WriteLine("  " + refused.GetType().Name + ": " + refused.Message);
                    Assert.Contains(DraftPart.Quote, refused.Message, StringComparison.Ordinal);
                    AssertHasInOrder(when, LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft), text.Append(QuoteToken));
                }

                NoNewText("as it came", "antwoord");
                Assert.Equal(new[] { "importance" }, Service.UpdateDraft(draft, importance: "high", display: true).Changed);
                NoNewText("open in its window", "antwoord");
                Assert.True(TypedInTheWindow(draft, " typed", "Zelf getypt. "), "no window shows the draft");
                NoNewText("typed in, and not saved", "antwoord");
                Assert.True(LiveOutlookTestMailer.SaveOpenDraft(Hub, draft, _fixture.RunMarker), "no window shows the draft");
                NoNewText("typed in, and saved", "getypt", "antwoord");
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft, _fixture.RunMarker);
                NoNewText("closed again", "getypt", "antwoord");
                open = null;
            }
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }
    }

    /// <summary>
    /// A draft the person has open belongs to him: the recipient, the subject and the text he typed there and did not save
    /// yet stay, and the draft is not called wrong for them. The first
    /// recipient is typed key by key into the To line of the window, as only a person's is.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void WhatAPersonTypedInTheDraftsOwnWindow_StaysInIt()
    {
        SignatureDirectorySnapshot signatures = SignatureDirectorySnapshot.Capture();
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        string? open = null;
        try
        {
            Windowed();
            open = Make("new", source: null, "open", signature.Name).EntryId;
            _ = Service.UpdateDraft(open, importance: "high", display: true);
            Assert.True(TypedInTheWindow(open, " typed once", "Zelf getypt. "), "no window shows the draft");
            TypeInTheToLine(open);

            // A new text takes the place of his, as it always did; his recipient and his subject stay.
            string revised = Token("new", "revised");
            UpdateDraftOutcome updated = Service.UpdateDraft(open, body: "Herzien " + revised, display: true);
            _output.WriteLine("the draft has: " + string.Join("; ", updated.Recipients!.Select(r => r.Kind + (IsTyped(r) ? " (typed)" : string.Empty))));
            Assert.Contains(updated.Recipients!, r => r.Kind == "to" && IsTyped(r));
            Assert.Equal(new[] { "cc", "to" }, updated.Recipients!.Where(r => !IsTyped(r)).Select(r => r.Kind).OrderBy(k => k, StringComparer.Ordinal));
            Assert.EndsWith(" typed once", updated.Subject, StringComparison.Ordinal);
            AssertInOrder("new", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, open), revised, SignatureWord);

            // The signature alone: his text stays too.
            Assert.True(TypedInTheWindow(open, " and twice", "Nogmaals zelfgetypt" + _fixture.RunMarker + ". "), "no window shows the draft");
            updated = Service.UpdateDraft(open, signature: "none", display: true);
            Assert.EndsWith(" typed once and twice", updated.Subject, StringComparison.Ordinal);
            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, open);
            AssertInOrder("new", html, "zelfgetypt" + _fixture.RunMarker, signature: null);
            AssertInOrder("new", html, revised, signature: null);
            Assert.DoesNotContain(SignatureWord, html, StringComparison.Ordinal);
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }

        signatures.VerifyRealSignaturesUntouched();
    }

    /// <summary>
    /// What a person types in the text of the draft's window is in no stored draft yet. So the draft is not thrown away then,
    /// a send shows the text he sees and says that he changed it, and with that saved the draft may go, its window with it.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void WhatAPersonTypesInTheDraftsWindow_HoldsADiscardBack_AndIsInWhatASendShows()
    {
        const string typed = "GETYPT ";
        string? open = null;
        try
        {
            Windowed();
            open = Make("new", source: null, "typed", signature: "none").EntryId;
            _ = Service.UpdateDraft(open, importance: "high", display: true);
            ClickInTheText(open);
            foreach (char key in typed)
            {
                Assert.True(TestInput.Type(key), "Windows did not take the key");
                Thread.Sleep(TypingIntervalMs);
            }

            Thread.Sleep(5 * TypingIntervalMs);
            Assert.StartsWith(typed, OpenNow(open).DraftText, StringComparison.Ordinal);
            _ = LiveOutlookTestMailer.WorkOnOpenDraftItem(
                Hub, open, _fixture.RunMarker, (item, _) => _output.WriteLine("typed; Outlook calls the mail saved: " + (bool)((dynamic)item).Saved));

            DraftRefusedException refused = Assert.Throws<DraftRefusedException>(() => Service.DiscardDraft(open));
            _output.WriteLine("discard_draft: " + refused.Reason + ": " + refused.Message);
            Assert.Equal("open_with_unsaved_changes", refused.Reason);
            Assert.StartsWith(typed, OpenNow(open).DraftText, StringComparison.Ordinal);

            SendOutcome preview = Service.Send(open);
            Assert.StartsWith(typed, preview.Body, StringComparison.Ordinal);
            Assert.Contains(MailService.WindowHeldChanges, preview.Warning, StringComparison.Ordinal);
            SendOutcome again = Service.Send(open);
            Assert.Equal(preview.ConfirmToken, again.ConfirmToken);
            Assert.DoesNotContain(MailService.WindowHeldChanges, again.Warning, StringComparison.Ordinal);

            _ = Service.DiscardDraft(open);
            for (int i = 0; i < 30 && LiveOutlookTestMailer.ReadOpenDraft(Hub, open, _fixture.RunMarker) != null; i++)
            {
                Thread.Sleep(500);
            }

            Assert.Null(LiveOutlookTestMailer.ReadOpenDraft(Hub, open, _fixture.RunMarker));
            open = null;
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }
    }

    /// <summary>
    /// The person types on in the text of the draft's window while an update replaces it. The update is made, or refused with
    /// the reason and the text of before in the window; the signature stays below it, whole and once, whichever it is.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AnUpdateWhileThePersonTypesInItsText_IsMadeOrRefused_AndTheSignatureStaysWhole()
    {
        const char key = 'q'; // in no text of the test's own
        const int rounds = 6;
        SignatureDirectorySnapshot signatures = SignatureDirectorySnapshot.Capture();
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        string? open = null;
        try
        {
            Windowed();
            open = Make("new", source: null, "typingon", signature.Name).EntryId;
            _ = Service.UpdateDraft(open, importance: "high", display: true);
            string stands = Token("new", "typingon");
            for (int round = 0; round < rounds; round++)
            {
                IntPtr window = ClickInTheText(open);
                string revised = Token("new", "round" + round.ToString(CultureInfo.InvariantCulture));
                Exception? failed = null;
                int typed = WhileTyping(key, window, () => failed = Record.Exception(
                    () => Service.UpdateDraft(open, body: "Herzien " + revised + ".\r\n\r\nTweede alinea.", display: false)));
                OpenDraftReading now = OpenNow(open);
                _output.WriteLine("round " + round.ToString(CultureInfo.InvariantCulture) + ", " + typed.ToString(CultureInfo.InvariantCulture) + " keys: "
                    + (failed == null ? "made" : ((failed as DraftRefusedException)?.Reason ?? failed.GetType().Name) + ": " + failed.Message)
                    + " | text: " + now.DraftText + " | signature: " + now.SignatureText);
                Assert.True(typed > 10, "nobody typed while the call ran");
                Assert.True(
                    failed is null or DraftRefusedException { Reason: "revision_not_applied" or DraftNotAsAsked.Reason }, "it failed in another way");
                AssertTheUserIsAskedAboutTheText(failed);

                // Not saved is taken back: the text of before stands there, with what the person typed.
                stands = failed is DraftRefusedException { Reason: "revision_not_applied" } ? stands : revised;
                string without = now.DraftText.Replace(key.ToString(), string.Empty, StringComparison.OrdinalIgnoreCase);
                Assert.Contains(stands, without, StringComparison.Ordinal);
                Assert.Equal(1, Regex.Count(without, "TXT"));
                Assert.Equal(1, Regex.Count(now.SignatureText.Replace(key.ToString(), string.Empty, StringComparison.OrdinalIgnoreCase), SignatureWord));
                Assert.DoesNotContain(SignatureWord, without, StringComparison.Ordinal);
            }
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }

        signatures.VerifyRealSignaturesUntouched();
    }

    /// <summary>
    /// A draft in the person's window whose text reads back differently: they may have typed the difference, so the answer has
    /// the assistant ask before it writes over that.
    /// </summary>
    private static void AssertTheUserIsAskedAboutTheText(Exception? failed)
    {
        if (failed?.Message.Contains("What differs: " + DraftPart.Text, StringComparison.Ordinal) == true)
        {
            Assert.Contains("ask the user before you replace the text", failed.Message, StringComparison.Ordinal);
        }
    }

    /// <summary>
    /// An update that is refused because the person types on takes back what it wrote, and never the update before it: the
    /// window holds the text of right before the call, or, when that cannot be reached, what the refused call wrote, and the
    /// message says which. The keys come so fast that one falls in every gap of the call. Until 2026-12-31 the undoing went on
    /// below the refused update, so that the window showed the text of before the one that was saved, or of before both.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AnUpdateRefusedAfterAnother_NeverBringsAnOlderTextBack()
    {
        const char key = 'q'; // in no text of the test's own
        const int rounds = 8;
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        string? open = null;
        List<string> wrong = new();
        int refused = 0;
        try
        {
            Windowed();
            open = Make("new", source: null, "refused", signature.Name).EntryId;
            _ = Service.UpdateDraft(open, importance: "high", display: true);
            for (int round = 0; round < rounds; round++)
            {
                string number = round.ToString(CultureInfo.InvariantCulture);
                string kept = Token("new", "kept" + number);
                string asked = Token("new", "asked" + number);
                _ = Service.UpdateDraft(open, body: "Bewaard " + kept + ".\r\n\r\nTweede alinea.", display: false);
                IntPtr window = ClickInTheText(open);
                string signed = OpenNow(open).SignatureText;
                Exception? failed = null;
                int typed = WhileTyping(
                    key, window, () => failed = Record.Exception(() => Service.UpdateDraft(open, body: "Herzien " + asked + ".\r\n\r\nTweede alinea.", display: false)),
                    FastTypingIntervalMs);
                OpenDraftReading now = OpenNow(open);
                _output.WriteLine("round " + number + ", " + typed.ToString(CultureInfo.InvariantCulture) + " keys: "
                    + (failed == null ? "made" : ((failed as DraftRefusedException)?.Reason ?? failed.GetType().Name) + ": " + failed.Message)
                    + " | text: " + now.DraftText + " | signature: " + now.SignatureText);
                Assert.True(typed > 10, "nobody typed while the call ran");
                Assert.True(
                    failed is null or DraftRefusedException { Reason: "revision_not_applied" or DraftNotAsAsked.Reason }, "it failed in another way");
                AssertTheUserIsAskedAboutTheText(failed);
                bool notMade = failed is DraftRefusedException { Reason: "revision_not_applied" };
                refused += notMade ? 1 : 0;
                string without = now.DraftText.Replace(key.ToString(), string.Empty, StringComparison.OrdinalIgnoreCase);
                bool partly = notMade && failed!.Message.Contains("still shows the change", StringComparison.Ordinal);
                if (!without.Contains(notMade && !partly ? kept : asked, StringComparison.Ordinal) || Regex.Count(without, "TXT") != 1
                    || (!partly && now.SignatureText != signed))
                {
                    wrong.Add(number);
                }
            }
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }

        Assert.True(refused > 0, "no update was refused, so nothing here says what a refusal leaves");
        Assert.True(wrong.Count == 0, "another text or signature than the message says stood in the window in round " + string.Join(", ", wrong));
    }

    /// <summary>
    /// What <see cref="OneUndoStep"/> counts on in Word: a step that fails takes back itself and nothing below it, also when it
    /// had written nothing yet, had changed no text, or when Word gives no undo record; and no mark of its own stays behind.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AStepThatFails_TakesBackItselfAlone_WithAnUndoRecordAndWithout()
    {
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        string? open = null;
        List<string> wrong = new();
        try
        {
            Windowed();
            open = Make("new", source: null, "onestep", signature.Name).EntryId;
            _ = Service.UpdateDraft(open, importance: "high", display: true);
            _ = Service.UpdateDraft(open, body: "Bewaard " + Token("new", "kept") + ".\r\n\r\nTweede alinea.", display: false);
            Assert.Equal(1, LiveOutlookTestMailer.WorkInTaggedWindows(Hub, _fixture.RunMarker, (inspector, _, _) =>
            {
                dynamic document = ((dynamic)inspector).WordEditor;
                string before = StateOf(document);
                foreach (bool record in new[] { true, false })
                {
                    foreach (string change in new[] { "nothing", "a bold word", "a new text" })
                    {
                        foreach (string? failure in new[] { "refused", null })
                        {
                            string made = before;
                            Func<string?> work = () =>
                            {
                                if (change == "a bold word")
                                {
                                    document.Range(0, 7).Bold = 1;
                                }
                                else if (change == "a new text")
                                {
                                    Assert.True(ComposeDocument.WriteDraftText((object)document, "Herzien.", DraftTextLayout.LineBreaks, true).Inserted);
                                }

                                made = StateOf(document, except: OneUndoStep.Mark); // which is in the draft until the step ends
                                return failure;
                            };
                            OneUndoStep.Outcome outcome = OneUndoStep.Run(record ? (object)document : new WithoutAnUndoRecord(document), "test", work);

                            string after = StateOf(document);
                            string what = (record ? "with" : "without") + " a record, " + change + ", " + (failure ?? "made");
                            _output.WriteLine(what + ": partly changed " + outcome.PartlyChanged + " | " + after);
                            if (outcome.Error != failure || outcome.PartlyChanged || after != (failure == null ? made : before)
                                || (change != "nothing" && made == before))
                            {
                                wrong.Add(what);
                            }

                            for (int i = 0; i < OneUndoStep.MostSteps && StateOf(document) != before; i++)
                            {
                                _ = document.Undo(1);
                            }

                            Assert.Equal(before, StateOf(document));
                        }
                    }
                }
            }));
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }

        Assert.True(wrong.Count == 0, "wrong: " + string.Join("; ", wrong));
    }

    /// <summary>A document's text, whether it is bold, and its marks, the hidden ones too.</summary>
    private static string StateOf(dynamic document, string? except = null)
    {
        dynamic marks = document.Bookmarks;
        marks.ShowHidden = true;
        List<string> names = new();
        for (int i = 1; i <= (int)marks.Count; i++)
        {
            dynamic mark = marks.Item(i);
            if ((string)mark.Name != except)
            {
                names.Add((string)mark.Name + " " + ((int)mark.Start).ToString(CultureInfo.InvariantCulture)
                    + "-" + ((int)mark.End).ToString(CultureInfo.InvariantCulture));
            }
        }

        return ((string)document.Content.Text).Replace('\r', '|').Replace('\v', '^') + " bold "
            + ((int)document.Content.Bold).ToString(CultureInfo.InvariantCulture) + " " + string.Join(", ", names);
    }

    /// <summary>Word's document with everything a step asks of it but the application, which has the undo record.</summary>
    public sealed class WithoutAnUndoRecord
    {
        private readonly dynamic _document;

        internal WithoutAnUndoRecord(object document) => _document = document;

        public object Application => throw new COMException("no undo record here", unchecked((int)0x800A1066));

        public object Content => _document.Content;

        public object Bookmarks => _document.Bookmarks;

        public object Range(int start, int end) => _document.Range(start, end);

        public bool Undo(int times) => _document.Undo(times);

        public bool Redo(int times) => _document.Redo(times);
    }

    /// <summary>
    /// A draft that is open is changed in its window: the window stays, shows the change at once and is saved, whether the
    /// caller asked to show the draft or not. Beside it stands an Outlook with a window of its own or one with none, where
    /// closing the draft's window ended Outlook (runbook 4.17). In the end the window is closed without saving, so what is
    /// read then is what the update itself saved.
    /// </summary>
    [Theory]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    [InlineData(true)]
    [InlineData(false)]
    public void AnUpdateToADraftThatIsOpen_IsMadeInItsWindow_WhichStaysOpen(bool outlookHasAWindow)
    {
        const int showMinimizedNoActivate = 7; // SW_SHOWMINNOACTIVE
        SignatureDirectorySnapshot signatures = SignatureDirectorySnapshot.Capture();
        using TestSignature signature = TestSignature.Create(_fixture.RunMarker);
        string? open = null;
        IReadOnlyList<int> outlook = Array.Empty<int>();
        try
        {
            if (outlookHasAWindow)
            {
                Windowed();
            }
            else
            {
                NoWindow("an Outlook whose only window is the draft's");
            }

            outlook = LiveOutlookRestart.OutlookProcessIds();
            open = Make("new", source: null, "inwindow", signature.Name).EntryId;
            Assert.True(Service.UpdateDraft(open, importance: "high", display: true).Displayed, "the draft did not show");
            Assert.True(TypedInTheWindow(open, " typed", "Zelf getypt. "), "no window shows the draft");
            IntPtr window = OpenNow(open).Window;

            string revised = Token("new", "revised");
            UpdateDraftOutcome updated = Service.UpdateDraft(open, body: "Herzien " + revised, display: false);
            Assert.True(updated.Displayed, "the draft is open, and the answer says it is not shown");
            Assert.EndsWith(" typed", updated.Subject, StringComparison.Ordinal);
            OpenDraftReading now = OpenNow(open);
            Assert.Equal(window, now.Window);
            Assert.Contains(revised, now.DraftText, StringComparison.Ordinal);
            Assert.DoesNotContain("Zelf getypt", now.DraftText, StringComparison.Ordinal);
            Assert.Contains(SignatureWord, now.SignatureText, StringComparison.Ordinal);

            // Without a text: the window is not brought forward either, unless the draft is to be shown.
            _ = NativeWindows.ShowWindow(window, showMinimizedNoActivate);
            _ = Service.UpdateDraft(open, importance: "low", display: false);
            Assert.True(NativeWindows.IsIconic(window), "an update that shows nothing brought the draft's window up");
            string subject = LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, "inwindow changed");
            updated = Service.UpdateDraft(open, subject: subject, display: true);
            Assert.True(updated.Displayed && !NativeWindows.IsIconic(window), "the draft's minimized window did not come up");
            Assert.Equal(window, OpenNow(open).Window);

            Assert.Equal(outlook, LiveOutlookRestart.OutlookProcessIds());
            Assert.True(LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker), "no window shows the draft");
            _output.WriteLine("the draft's window closed; Outlook " + (LiveOutlookRestart.EndedWithItsLastWindow() ? "ended with it" : "runs on"));
            Windowed();
            ReadOutcome stored = Service.Read(open);
            Assert.Equal(subject, stored.Subject);
            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, open);
            AssertInOrder("new", html, revised, SignatureWord);
            Assert.DoesNotContain("getypt", html, StringComparison.Ordinal);
            open = null;
        }
        finally
        {
            if (open != null && LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker))
            {
                _ = LiveOutlookRestart.EndedWithItsLastWindow();
            }

            CleanUp();
        }

        signatures.VerifyRealSignaturesUntouched();
    }

    /// <summary>
    /// A reply that is written in the reading pane has no window of its own, and Outlook saves it to Drafts by itself. An update
    /// is made where it stands, one undo takes it back there, and it stays in the pane, also when it is to be shown.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AnUpdateToAReplyInTheReadingPane_IsMadeThere_AndLeavesItThere()
    {
        ReadingPaneReply? begun = null;
        try
        {
            string source = AMailToMyself("reading pane");
            _lookedIntoAWindow = true;
            begun = LiveOutlookTestMailer.ReplyInReadingPane(Hub, source, _fixture.RunMarker, out string tried);
            if (begun == null)
            {
                _output.WriteLine(LiveOutlookTestMailer.NoReplyInReadingPane + tried);
                return;
            }

            _output.WriteLine("begun by " + begun.Begun);
            InTheReadingPane((_, document) => ((dynamic)document).Range(0, 0).InsertBefore("Zelf getypt. "));
            string open = LiveOutlookTestMailer.SaveReadingPaneReply(Hub, _fixture.RunMarker);

            string revised = Token("reply", "readingpane");
            UpdateDraftOutcome updated = Service.UpdateDraft(open, body: "Herzien " + revised, display: false);
            Assert.True(updated.Displayed, "the reply stands in the reading pane, and the answer says it is not shown");
            InTheReadingPane((item, document) =>
            {
                Assert.Equal(open, (string)((dynamic)item).EntryID);
                string now = OpenDraftDocument.Whole(document);
                _output.WriteLine("in the pane: " + now);
                Assert.Contains(revised, now, StringComparison.Ordinal);
                Assert.Contains(QuoteToken, now, StringComparison.Ordinal);
                Assert.DoesNotContain("Zelf getypt", now, StringComparison.Ordinal);
                Assert.True((bool)((dynamic)document).Undo(1));
                Assert.Contains("Zelf getypt", OpenDraftDocument.Whole(document), StringComparison.Ordinal);
                Assert.True((bool)((dynamic)document).Redo(1));
                Assert.Equal(now, OpenDraftDocument.Whole(document));
            });

            string subject = "RE: " + LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, "reading pane changed");
            updated = Service.UpdateDraft(open, subject: subject, display: true);
            Assert.True(updated.Displayed);
            InTheReadingPane((item, document) =>
            {
                Assert.Equal(subject, (string)((dynamic)item).Subject);
                Assert.Contains(revised, OpenDraftDocument.Whole(document), StringComparison.Ordinal);
            });
            Assert.Equal(0, LiveOutlookTestMailer.WorkInTaggedWindows(Hub, _fixture.RunMarker, (_, _, _) => { }));

            // Read once the reply is gone from the screen, closed without saving: what is there then is what the updates saved.
            LiveOutlookTestMailer.LeaveReadingPane(Hub, _fixture.RunMarker, begun);
            begun = null;
            Assert.Equal(subject, Service.Read(open).Subject);
            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, open);
            AssertInOrder("reply", html, revised, signature: null);
            Assert.DoesNotContain("getypt", html, StringComparison.Ordinal);
        }
        finally
        {
            if (begun != null)
            {
                LiveOutlookTestMailer.LeaveReadingPane(Hub, _fixture.RunMarker, begun);
            }

            CleanUp();
        }
    }

    private void InTheReadingPane(Action<object, object> work) =>
        Assert.True(LiveOutlookTestMailer.WorkInReadingPane(Hub, _fixture.RunMarker, work), "the reply must stand in the reading pane");

    /// <summary>
    /// What the person typed in the draft's open window since it was last saved is nowhere else, so an update that is refused
    /// leaves the window as it was, and the next one that is not refused saves what he typed. The draft is a reply that was
    /// started in another mail program, whose quoted mail Word does not show.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AnUpdateThatIsRefused_LeavesTheDraftsWindowOpen_WithWhatWasTypedThere()
    {
        string? open = null;
        try
        {
            Windowed();
            open = AReplyStartedElsewhere("refused", AsGmail);
            _ = Service.UpdateDraft(open, importance: "high", display: true);
            Assert.True(TypedInTheWindow(open, " typed", "Zelf getypt. "), "no window shows the draft");

            string revised = Token("new", "revised");
            Exception refused = Assert.ThrowsAny<Exception>(() => Service.UpdateDraft(open, body: "Herzien " + revised, display: false));
            _output.WriteLine("update_draft: " + refused.GetType().Name + ": " + refused.Message);
            Assert.Contains(DraftPart.Quote, refused.Message, StringComparison.Ordinal);
            OpenDraftReading still = OpenNow(open);
            Assert.StartsWith("Zelf getypt. ", still.DraftText, StringComparison.Ordinal);
            Assert.DoesNotContain(revised, still.DraftText, StringComparison.Ordinal);

            Assert.EndsWith(" typed", Service.UpdateDraft(open, importance: "low", display: false).Subject, StringComparison.Ordinal);
            AssertHasInOrder("refused", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, open), new[] { "getypt", "antwoord", QuoteToken });
        }
        finally
        {
            if (open != null)
            {
                _ = LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, open, _fixture.RunMarker);
            }

            CleanUp();
        }
    }

    /// <summary>How Outlook on the web and on a phone, Gmail, and Apple Mail and Thunderbird write a mail they quote, where <c>{0}</c> stands.</summary>
    private const string AsOutlooksApps =
        "<hr style=\"display:inline-block;width:98%\"><div id=\"divRplyFwdMsg\" dir=\"ltr\"><b>From:</b> A. Sender</div><div>{0}</div>";

    private const string AsGmail =
        "<br><div class=\"gmail_quote gmail_quote_container\"><div dir=\"ltr\" class=\"gmail_attr\">On Monday, A. Sender wrote:<br></div>"
        + "<blockquote class=\"gmail_quote\" style=\"margin:0px 0px 0px 0.8ex;border-left:1px solid rgb(204,204,204);padding-left:1ex\">"
        + "<div dir=\"ltr\">{0}</div></blockquote></div>";

    private const string AsAppleMail = "<div><br><blockquote type=\"cite\"><div>On Monday, A. Sender wrote:</div><br><div>{0}</div></blockquote></div>";

    /// <summary>A saved reply of another mail program: its text, and the mail it answers, quoted as that <paramref name="program"/> does.</summary>
    private string AReplyStartedElsewhere(string label, string program)
    {
        string draft = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
            Hub, "Re: " + LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, label), "Mijn antwoord.", Array.Empty<string>());
        LiveOutlookTestMailer.SetDraftHtmlBody(
            Hub, draft, _fixture.RunMarker,
            "<html><body><div>Mijn antwoord.</div>" + program.Replace("{0}", QuoteToken, StringComparison.Ordinal) + "</body></html>");
        return draft;
    }

    /// <summary>Whether this is the recipient <see cref="TypeInTheToLine"/> typed.</summary>
    private static bool IsTyped(RecipientView recipient) =>
        recipient.Name?.Contains(Q149ForegroundHolder.TypedKey, StringComparison.Ordinal) == true;

    /// <summary>Clicks behind what stands in the To line of the draft's open window and types a name there, as a person does.</summary>
    private void TypeInTheToLine(string draft)
    {
        _ = ClickIn(draft, "To line", box => GetDlgCtrlID(box) == ToLine, place => (place.Right - 6, (place.Top + place.Bottom) / 2));
        for (int i = 0; i < 3; i++)
        {
            Thread.Sleep(5 * TypingIntervalMs);
            Assert.True(TestInput.Type(Q149ForegroundHolder.TypedKey), "Windows did not take the key");
        }

        Thread.Sleep(5 * TypingIntervalMs);
    }

    /// <summary>Clicks in the text of the draft's open window and goes to its start, and returns the window.</summary>
    private IntPtr ClickInTheText(string draft)
    {
        const ushort control = 0x11;
        const ushort home = 0x24;
        IntPtr window = ClickIn(
            draft, "text", box => NativeWindows.ClassNameOf(box) == "_WwG", place => ((place.Left + place.Right) / 2, (place.Top + place.Bottom) / 2));
        Thread.Sleep(5 * TypingIntervalMs);
        Assert.True(TestInput.Press(control, home), "Windows did not take the keys");
        Thread.Sleep(5 * TypingIntervalMs);
        return window;
    }

    /// <summary>Clicks in one of the boxes of the draft's open window, with that window before every other, and returns the window.</summary>
    private IntPtr ClickIn(string draft, string what, Func<IntPtr, bool> isIt, Func<NativeWindows.RECT, (int X, int Y)> where)
    {
        IntPtr window = OpenNow(draft).Window;
        List<string> boxes = new();
        IntPtr box = IntPtr.Zero;
        _ = TestWin32.EnumChildWindows(
            window,
            (child, _) =>
            {
                if (NativeWindows.IsWindowVisible(child))
                {
                    boxes.Add(NativeWindows.ClassNameOf(child) + " " + GetDlgCtrlID(child).ToString(CultureInfo.InvariantCulture));
                    box = isIt(child) ? child : box;
                }

                return true;
            },
            IntPtr.Zero);
        Assert.True(box != IntPtr.Zero, "the draft's window has no " + what + " where it is looked for; it has " + string.Join(", ", boxes));
        Assert.True(NativeWindows.GetWindowRect(box, out NativeWindows.RECT place), "Windows does not say where the " + what + " is");
        Assert.True(Q149ForegroundHolder.BringForward(window), "the draft's window did not come to the foreground, so nobody could type in it");
        (int x, int y) = where(place);
        Assert.True(TestInput.Click(x, y), "Windows did not take the click");
        return window;
    }

    /// <summary>
    /// One call with a person typing <paramref name="key"/> in <paramref name="window"/> all the while, and how many keys that
    /// were. None goes out while another window has the foreground.
    /// </summary>
    private static int WhileTyping(char key, IntPtr window, Action call, int intervalMs = TypingIntervalMs)
    {
        int typed = 0;
        using ManualResetEventSlim stop = new(false);
        Thread typist = new(() =>
        {
            while (!stop.Wait(intervalMs))
            {
                if (TestWin32.GetForegroundWindow() == window && TestInput.Type(key))
                {
                    typed++;
                }
            }
        })
        { IsBackground = true };
        typist.Start();
        try
        {
            Thread.Sleep(TypingLeadMs);
            call();
            Thread.Sleep(TypingLeadMs);
        }
        finally
        {
            stop.Set();
            typist.Join();
        }

        return typed;
    }

    [DllImport("user32.dll")]
    private static extern int GetDlgCtrlID(IntPtr window);

    /// <summary>What the draft's open window holds now.</summary>
    private OpenDraftReading OpenNow(string draft)
    {
        _lookedIntoAWindow = true;
        OpenDraftReading? open = LiveOutlookTestMailer.ReadOpenDraft(Hub, draft, _fixture.RunMarker);
        Assert.True(open != null, "no window shows the draft");
        return open!;
    }

    /// <summary>True once the draft's window was there to type in: a call returns before its window is up.</summary>
    private bool TypedInTheWindow(string draft, string subject, string text)
    {
        _lookedIntoAWindow = true;
        for (int i = 0; i < 20; i++)
        {
            if (LiveOutlookTestMailer.ChangeOpenDraftWithoutSaving(Hub, draft, _fixture.RunMarker, subject, text))
            {
                return true;
            }

            Thread.Sleep(500);
        }

        return false;
    }

    /// <summary>
    /// The read-back counts recipients, so an address asked for twice is a draft it must not call wrong, whatever Outlook
    /// makes of the second one.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "LocalSignatures")]
    public void AnAddressAskedForTwice_IsNoDraftThatWasNotKept()
    {
        try
        {
            string hub = LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
            string twice = hub + "; " + hub;
            DraftOutcome draft = Service.NewDraft(
                hub, twice, cc: hub, LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, "twice"), body: Token("new", "twice"), display: false);
            _output.WriteLine("asked: to to cc; the draft has: " + string.Join(" ", draft.Recipients!.Select(r => r.Kind)));
            UpdateDraftOutcome updated = Service.UpdateDraft(draft.EntryId, cc: twice, display: false);
            _output.WriteLine("asked: to to cc cc; the draft has: " + string.Join(" ", updated.Recipients!.Select(r => r.Kind)));
        }
        finally
        {
            CleanUp();
        }
    }

    /// <summary>
    /// One call with a person in a program of his own, and Outlook's windows watched from outside: none may show, not for a
    /// frame. For how long the keyboard was not his is reported, not asserted.
    /// </summary>
    private void Watched(Q149ForegroundHolder person, string step, Action call)
    {
        int outlook = Assert.Single(LiveOutlookRestart.OutlookProcessIds());
        _ = person.TakeForeground();
        long mark = person.Mark();
        using Q149WindowWatch watch = new(outlook);
        call();
        Thread.Sleep(SettleMs);
        (long announced, string[] changes, long away, _) = person.AwaySince(mark);
        _output.WriteLine(step + ": " + watch.Shows.ToString(CultureInfo.InvariantCulture) + " window(s) shown; the person's program not in front for "
            + away.ToString(CultureInfo.InvariantCulture) + " ms, asked every 10 ms; by what Windows announced " + announced.ToString(CultureInfo.InvariantCulture) + " ms"
            + (changes.Length == 0 ? string.Empty : " (" + string.Join("; ", changes) + ")"));
        Assert.True(watch.Shows == 0, step + ": Outlook showed a window: " + string.Join("; ", watch.Events));
    }

    /// <summary>One call with a person typing in <paramref name="window"/>, one of Outlook's own.</summary>
    private void Typing(Q149ForegroundHolder person, IntPtr window, string step, Action call)
    {
        Assert.True(Q149ForegroundHolder.BringForward(window), step + ": Outlook's window did not come to the foreground, so nobody could type in it");
        int typed = 0;
        person.StartTyping(TypingIntervalMs, window);
        try
        {
            Thread.Sleep(TypingLeadMs);
            call();
            Thread.Sleep(TypingLeadMs);
        }
        finally
        {
            (int Sent, int ToHolder, int Skipped, int Failed, string? SkippedTo)? keys = person.StopTyping();
            _output.WriteLine(step + ": " + (keys?.Sent ?? 0).ToString(CultureInfo.InvariantCulture) + " keys typed, "
                + (keys?.Skipped ?? 0).ToString(CultureInfo.InvariantCulture) + " held back for " + (keys?.SkippedTo ?? "nobody"));
            typed = keys?.Sent ?? 0;
        }

        Assert.True(typed > 0, step + ": nobody typed while the call ran, so nothing here says where his keys go");
    }

    /// <summary>A draft through the product: tagged, in the hub, to nobody but the hub, and shown to nobody.</summary>
    private DraftOutcome Make(string kind, string? source, string label, string? signature)
    {
        string html = "<p>Geachte <strong>heer</strong>,</p><p>" + Token(kind, label) + "</p>";
        string hub = LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, kind + "_draft");
        return kind switch
        {
            "new" => Service.NewDraft(hub, hub, cc: null, LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, label), body: null, display: false, signature: signature, bodyHtml: html),
            "forward" => Service.ForwardDraft(source!, body: null, to: hub, display: false, signature: signature, bodyHtml: html),
            _ => Service.ReplyDraft(source!, body: null, replyAll: kind == "replyall", display: false, signature: signature, bodyHtml: html),
        };
    }

    /// <summary>A new draft with a file, as <see cref="Make"/> makes one without.</summary>
    private void MakeWith(string file, string label)
    {
        string hub = LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        _ = Service.NewDraft(
            hub, hub, cc: null, LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, label), body: Token("new", label), display: false, attachments: new[] { file });
    }

    /// <summary>One word, so Word's HTML cannot break it over two lines.</summary>
    private string Token(string kind, string label) => ("TXT" + kind + label).Replace("-", string.Empty, StringComparison.Ordinal) + _fixture.RunMarker;

    private string QuoteToken => "QUOTE" + _fixture.RunMarker;

    private void AssertIsWhatWasAsked(string kind, DraftOutcome draft, string text, string? signature)
    {
        Assert.Equal("wordEditor", draft.BodyPlacement);
        AssertRecipients(kind, draft.Recipients);
        AssertInOrder(kind, LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId), text, signature);
    }

    private void AssertRecipients(string what, IReadOnlyList<RecipientView>? recipients)
    {
        RecipientView only = Assert.Single(recipients ?? Array.Empty<RecipientView>());
        Assert.True(
            only.Kind == "to" && only.Address?.Contains(Hub, StringComparison.OrdinalIgnoreCase) == true,
            what + ": the draft is not to the hub alone");
    }

    /// <summary>The text, then the signature, then the quoted mail, each there once; and none of the typed keys.</summary>
    private void AssertInOrder(string kind, string html, string text, string? signature)
    {
        List<string> parts = new() { text };
        if (signature != null)
        {
            parts.Add(signature);
        }

        if (kind != "new")
        {
            parts.Add(QuoteToken);
        }

        AssertHasInOrder(kind, html, parts);
        string key = Q149ForegroundHolder.TypedKey.ToString();
        Assert.True(
            !html.Contains(key, StringComparison.Ordinal) && !html.Contains("&curren;", StringComparison.OrdinalIgnoreCase) && !html.Contains("&#164;", StringComparison.Ordinal),
            kind + ": a key the person typed in Outlook is in the draft's text");
    }

    /// <summary>Each part once, in this order: the text, the signature, and what is quoted.</summary>
    private static void AssertHasInOrder(string what, string html, IEnumerable<string> parts)
    {
        int at = html.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
        int number = 0;
        foreach (string part in parts)
        {
            number++;
            int found = html.IndexOf(part, StringComparison.Ordinal);
            Assert.True(found > at, what + ": part " + number.ToString(CultureInfo.InvariantCulture) + " of text, signature, quote is missing or out of order");
            Assert.True(html.IndexOf(part, found + 1, StringComparison.Ordinal) < 0, what + ": part " + number.ToString(CultureInfo.InvariantCulture) + " is there twice");
            at = found;
        }
    }

    /// <summary>The one line the log got about this draft since it held <paramref name="skip"/> lines.</summary>
    private static string TheLineAbout(string operation, string entryId, int skip)
    {
        return Assert.Single(
            AuditLines.After(AuditLog.EffectiveLogPath, skip),
            l => l.Contains(" op=" + operation + " ", StringComparison.Ordinal) && l.Contains("entryId=\"" + entryId + "\"", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// A mail of this run's from the hub to itself, arrived in its Inbox: what the replies and forwards are made from. With
    /// <paramref name="html"/> as its text, or else a line, <see cref="QuoteToken"/> and another.
    /// </summary>
    private string AMailToMyself(string label, string? html = null)
    {
        Windowed();
        string subject = LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, label);
        DateTime sent = LiveOutlookTestMailer.SendSelfMailWithAttachments(
            Hub, subject, html ?? "The mail that is answered.\r\n" + QuoteToken + "\r\nIts last line.", attachmentPaths: null, html: html != null);
        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);
        return LiveInboxArrival.WaitFor(session, Hub, subject, sent).EntryId;
    }

    private void Windowed()
    {
        Assert.True(
            LiveOutlookRestart.EnsureWindowed(_fixture.Settings, Scenario, _output.WriteLine, WindowBudget),
            "the start stood aside for a person at the keyboard - nothing was proved");
    }

    /// <summary>Tells OutlookAI that this Outlook refused a draft's editor, so that the next draft is made through its own window.</summary>
    private static ProcessStamp RefusedAnEditor()
    {
        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false);
        Assert.True(session.RegisteredOutlook != null, "OutlookAI does not know which Outlook it is in");
        ProcessStamp outlook = session.RegisteredOutlook!.Value;
        ComposeSurface.DirectEditNotKept(new DraftEditorGate(OutlookSessionRegistry.Default, outlook));
        return outlook;
    }

    private void NoWindow(string step)
    {
        Assert.True(LiveOutlookRestart.Stop(_fixture.Settings, Scenario, _output.WriteLine), "the stop stood aside for a person at the keyboard - nothing was proved");
        LiveOutlookRestart.StartWithNoWindow(Service, step, _output.WriteLine);
    }

    /// <summary>Leaves an Outlook with its window, as the tests after this one find it, and none of this collection's items (S3).</summary>
    private void CleanUp()
    {
        try
        {
            // An Outlook that ended during the test is started again here, which nobody does with a person at the keyboard, and
            // the keys a test typed count as one's.
            LiveOutlookRestart.WaitUntilNobodyIsAtTheKeyboard();
            if (_lookedIntoAWindow)
            {
                Assert.NotNull(LiveOutlookRestart.Restart(_fixture.Settings, Scenario, _output.WriteLine, WindowBudget));
            }
            else
            {
                Windowed();
            }
        }
        finally
        {
            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                Hub, _fixture.RunMarker, window: TimeSpan.FromSeconds(60), stableFor: TimeSpan.FromSeconds(10));
            _output.WriteLine("cleanup: " + deleted.ToString(CultureInfo.InvariantCulture) + " tagged item(s) of this collection deleted (stable zero)");
        }
    }
}
