// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>A request: what Claude is given of the mail, the clock and Stop while it runs, and its answer put in the draft.</summary>
    public partial class AITaskPane
    {
        /// <summary>Ends the request that runs, or null while none does. Only the UI thread sets it.</summary>
        private CancellationTokenSource _stop;

        /// <summary>
        /// What had the keyboard when an action began, or null: it is off while the action runs, and a control that is off has no
        /// keyboard. Stop has it meanwhile, and it comes back here at the end.
        /// </summary>
        private Control _pressed;

        /// <summary>When the press came that began that action: <see cref="PressedAt"/>.</summary>
        private TimeSpan _beganAt;

        /// <summary>Whether the last request ended because the person pressed Stop.</summary>
        private bool _stoppedByPerson;

        /// <summary>
        /// How long the running request has been going, what Claude Code last said it was doing, which pictures and
        /// attachments went along, and whether it is asked again because the person went on working in the draft.
        /// </summary>
        private readonly Stopwatch _requestClock = new Stopwatch();
        private volatile string _requestDetail;
        private volatile string _requestFiles;
        private bool _incorporating;

        /// <summary>The answer of the last call, which goes in when the draft was not touched meanwhile.</summary>
        private ClaudeRun _answered;

        /// <summary>That the request went without the pictures and attachments because Windows did not say whether they may go, or null.</summary>
        private volatile string _filesNotice;
        private readonly System.Windows.Forms.Timer _requestTimer;

        /// <summary>
        /// The conversation with Claude about the draft in this window and what goes with it; null until the first request.
        /// Only the UI thread sets it.
        /// </summary>
        private DraftSession _session;

        private bool _isProcessing;

        /// <summary>
        /// Runs one edit. <paramref name="actionLabel"/> is the whole instruction, and what the next request is told was asked, so
        /// that a prompt edited later cannot change that. With <paramref name="selectionOnly"/> the answer takes the place of the
        /// selected text and nothing else in the mail changes, its signature neither. An edit gives Claude the pictures and
        /// attachments of the draft too, unless the person switched that off, before the request or while it runs; a new email
        /// (<paramref name="startsOver"/>) starts from nothing, and what stood in the draft is not what it is about.
        /// </summary>
        private async Task ProcessAction(string actionLabel, bool selectionOnly = false, bool startsOver = false)
        {
            DraftSelection selection = null;
            DraftSession session = null;
            bool withFiles = false;
            DraftRound first = null;
            string said = null;
            bool bodyWritten = await RunDocumentActionAsync(
                "ProcessAction(" + actionLabel + ")",
                ready: () =>
                {
                    _filesNotice = null;
                    withFiles = !startsOver && MayHaveFiles();
                    session = _session ?? (_session = ClaudeService.NewSession());
                    ShowStatus("Processing...", false);
                    return true;
                },
                read: doc =>
                {
                    if (selectionOnly)
                    {
                        selection = DraftSelection.Take(doc, out string refusal);
                        if (selection == null)
                        {
                            ShowStatus(refusal, true);
                            return false;
                        }
                    }

                    // A selection is the person's own choice of what may change; the whole draft is not.
                    if (selection == null && WithTheMail(item => UnmarkedDraft.QuoteIsNotTold(doc, item)))
                    {
                        ShowStatus(UnmarkedDraft.NoNewText, true);
                        return false;
                    }

                    string whyNot = selection == null ? ComposeDocument.WhyNoAnswerGoesIn(doc, startsOver) : null;
                    if (whyNot != null)
                    {
                        // Said now, and not after the minutes an answer takes.
                        ShowStatus(DraftWriteReport.Nothing.Explain(whyNot), true);
                        return false;
                    }

                    // With its pictures and attachments it takes longer, and is read under the running clock and Stop.
                    if (!withFiles)
                        first = DraftRound.First(ReadDraftVersion(doc, selection, null), startsOver);
                    return true;
                },
                // One request to the person, however many calls it takes: one Stop, one running time. The answer goes in when nobody
                // touched the draft while it was made; else the AI gets the draft as it stands and what changed.
                run: doc => RunRequestAsync(async (stop, progress) =>
                {
                    Func<DraftVersion> read = () =>
                    {
                        selection?.ReadAgain(doc);
                        withFiles = withFiles && MayHaveFiles();
                        return ReadDraftVersion(doc, selection, withFiles ? session : null);
                    };
                    if (first == null)
                    {
                        progress(ClaudeProgressText.Reads);
                        session.BeginReading();
                        DraftVersion draft = await DraftSession.ReadAsync(
                            InvokeOnUI, MailIsFree, () => WithTheMail(item => session.ReadFilesAhead(doc, item)), read, stop);
                        if (draft == null)
                            return false;
                        first = DraftRound.First(draft, startsOver);
                    }

                    return await DraftRound.RunAsync(
                        first,
                        ask: round => AskForDraftAsync(session, actionLabel, round, stop, progress),
                        onOutlooksThread: InvokeOnUI,
                        isFree: MailIsFree,
                        waits: SayTheAnswerWaits,
                        read: read,
                        put: (round, answer) => PutAnswerIntoDraft(session, doc, actionLabel, round, answer, selection, out said),
                        stop);
                }));

            selection?.Dispose();
            if (bodyWritten && !selectionOnly)
                await ChooseSignatureAutomaticallyAsync(first.Draft.Signature, said);
        }

        /// <summary>
        /// Whether Claude may have the draft's pictures and attachments at this moment: read anew before they are read and before
        /// they go, so that a No holds from the moment it is given. Where Windows does not tell it is No too, and the person hears
        /// that. Called on both threads.
        /// </summary>
        private bool MayHaveFiles()
        {
            bool? may = ClaudeService.GiveDraftFiles;
            if (may == null)
                _filesNotice = DraftSession.FilesSettingNotRead;
            return may == true;
        }

        /// <summary>
        /// What a request is given from the draft, read anew for every call: kept from an earlier one, it could be of another mail
        /// in the same window. A selection is read again too: what is typed in it meanwhile is a change like another.
        /// </summary>
        /// <param name="filesFor">The session whose request gets the pictures and attachments as well; null for none.</param>
        private DraftVersion ReadDraftVersion(object doc, DraftSelection selection, DraftSession filesFor)
        {
            return new DraftVersion(
                ComposeDocument.ReadDraftText(doc),
                ComposeDocument.ReadSignatureText(doc),
                filesFor == null ? ComposeDocument.ReadThreadText(doc) : filesFor.ReadThread(doc),
                selection?.Text,
                filesFor == null ? null : WithTheMail(item => filesFor.ReadFiles(doc, item)),
                selection == null ? WithTheMail(item => item == null ? null : _title.Read(MailTitle.Read(item, MailWindow))) : null);
        }

        /// <summary>One call of an edit's request, with what the pane says while it runs.</summary>
        private async Task<string> AskForDraftAsync(
            DraftSession session, string actionLabel, DraftRound round, CancellationToken stop, Action<string> progress)
        {
            _incorporating = round.PreviousAnswer != null;
            _requestDetail = null;
            _requestFiles = null;
            ShowProgress();
            _requestTimer.Start();
            DebugLog("Sending to Claude", extra:
                $"draftText ({round.Draft.Text.Length} chars), sigText ({round.Draft.Signature.Length} chars), "
                + $"threadText ({round.Draft.Thread.Length} chars), {round.Changes.Count} change(s) since the last call");

            ClaudeRun run = await ClaudeService.EditAsync(session, actionLabel, round, MayHaveFiles, stop, progress, files =>
            {
                // Said before they go, and it stays in the line while Claude works.
                _requestFiles = files;
                InvokeOnUI(ShowProgress);
            });
            _answered = run;
            string result = run.Answer.Text;

            DebugLog("Claude returned", extra: $"result ({result.Length} chars): {TextCut.Start(result, DebugTextExcerptChars, "...")}");
            return result;
        }

        private void SayTheAnswerWaits()
        {
            _requestTimer.Stop();
            ShowStatus(ClaudeProgressText.WaitsForOutlook, false);
        }

        /// <summary>
        /// The one place an edit's answer goes into the draft: the text, the turn the next request is told about, and
        /// the pane's word that it is done. On the UI thread, in one go with the look that the draft is still the one
        /// the answer was made for; false, having said why, when the text did not go in.
        /// </summary>
        private bool PutAnswerIntoDraft(
            DraftSession session, object doc, string actionLabel, DraftRound round, string answer, DraftSelection selection, out string said)
        {
            // From here the status line says how it ended, and the clock has nothing more to add.
            _requestTimer.Stop();
            if (!WriteAnswerToDocument(answer, doc, actionLabel, round, selection, out said))
                return false;

            session.Edited(actionLabel, round, answer);

            said = WithModelWarning(said, _answered);
            foreach (string notice in new[] { _answered.FileNotice, _filesNotice })
            {
                if (notice != null)
                    said += " " + notice;
            }

            ShowStatus(said, false);
            return true;
        }

        /// <summary>The same, and that another model may have answered than the one that was chosen, when the person does not know that yet.</summary>
        private static string WithModelWarning(string said, ClaudeRun run)
        {
            string warning = ClaudeService.ModelWarningToShow(run);
            return warning == null ? said : said.TrimEnd('!', '.') + " - " + warning;
        }

        /// <summary>
        /// What every AI action of the pane runs in: one at a time, with the controls off meanwhile. <paramref name="ready"/> comes
        /// before the mail's document is asked for. <paramref name="read"/> reads that document, which is held until the end, so that
        /// the answer goes into the one that was read. <paramref name="run"/> asks, and puts the answer in. Each of them ends the
        /// action by returning false, having said why; a failure is shown in the status line. True when the answer went in.
        /// </summary>
        private async Task<bool> RunDocumentActionAsync(
            string name, Func<bool> ready, Func<object, bool> read, Func<object, Task<bool>> run)
        {
            if (_isProcessing) return false;
            ResetDraftQuestion();
            _isProcessing = true;
            object preAsyncDoc = null;
            bool applied = false;
            _pressed = ContainsFocus ? ActiveControl : null;
            _beganAt = PressedAt;
            try
            {
                SetUIEnabled(false);
                if (!ready())
                    return false;

                object doc = null;
                try
                {
                    doc = GetWordDocument();
                    if (doc == null)
                    {
                        ShowStatus(NoMailText, true);
                        return false;
                    }

                    DebugLog(name + " BEFORE read", doc);
                    if (!read(doc))
                        return false;
                    preAsyncDoc = doc;
                    doc = null;
                }
                finally
                {
                    ThisAddIn.ReleaseCom(doc);
                }

                applied = await run(preAsyncDoc);
            }
            catch (OperationCanceledException ex)
            {
                // Stopped because the draft closed or another mail came: this pane has nobody to tell.
                if (_stoppedByPerson)
                    InvokeOnUI(() => ShowStatus(ex.Message, false));
            }
            catch (Exception ex)
            {
                InvokeOnUI(() =>
                {
                    string msg = ex.InnerException != null ? ex.InnerException.Message : ex.Message;
                    ShowStatus(msg, true);
                });
            }
            finally
            {
                // Also when the pane went during the request: the document must not stay held, nor the controls off.
                ThisAddIn.ReleaseCom(preAsyncDoc);
                _isProcessing = false;
                if (!_disposed && !IsDisposed)
                {
                    SetUIEnabled(true);
                    _pressed?.Focus();
                    ScrollControlIntoView(lblStatus);
                }
                _pressed = null;
            }

            return applied;
        }

        // === The running request: its clock, its Stop, its end ===

        /// <summary>
        /// Runs one request with the Stop button and the running time on, whatever number of calls it makes. The signature
        /// choice that follows a body the pane wrote has no line of its own to show the time on, and stays under Stop all
        /// the same.
        /// </summary>
        private async Task<T> RunRequestAsync<T>(
            Func<CancellationToken, Action<string>, Task<T>> request, bool showsProgress = true)
        {
            StopRequest();
            var stop = new CancellationTokenSource();
            _stop = stop;
            _stoppedByPerson = false;
            _incorporating = false;
            _requestDetail = null;
            _requestFiles = null;
            _requestClock.Restart();
            btnStop.Visible = true;
            btnStop.Enabled = true;
            if (showsProgress)
            {
                if (_pressed != null)
                    btnStop.Focus();
                ShowProgress();
                _requestTimer.Start();
            }

            try
            {
                return await request(stop.Token, detail => _requestDetail = detail);
            }
            finally
            {
                InvokeOnUI(() =>
                {
                    if (_stop != stop)
                        return;
                    _stop = null;
                    _requestTimer.Stop();
                    // The person went on in the mail meanwhile, also after Stop, and the keyboard stays there.
                    if (!ContainsFocus)
                        _pressed = null;
                    btnStop.Visible = false;
                });
                stop.Dispose();
            }
        }

        private void ShowProgress()
        {
            // A request that is being ended has nothing more to say: the mail in the pane may be another one by now.
            if (_stop != null && !_stop.IsCancellationRequested && !_disposed && !IsDisposed)
                ShowStatus(ClaudeProgressText.Working(_requestClock.Elapsed, _requestDetail, _incorporating, _requestFiles), false, spoken: false);
        }

        /// <summary>
        /// Ends the request that runs, if one does. It only says so: the process is ended on the request's own thread,
        /// so Outlook's never waits.
        /// </summary>
        internal void StopRequest()
        {
            CancellationTokenSource stop = _stop;
            if (stop == null)
                return;
            try { stop.Cancel(); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>
        /// Ends what runs because its reply left the reading pane. True when that was a request whose answer now goes
        /// nowhere; the choice of a signature for an answer that is in the reply already is none.
        /// </summary>
        internal bool EndRequestWithItsReply()
        {
            bool ran = _isProcessing && _stop != null && !_stop.IsCancellationRequested;
            StopRequest();
            EndSession();
            return ran;
        }

        /// <summary>
        /// Ends the conversation about this draft, and the request it is at. It returns at once; the next request begins a
        /// new one, which is told and given everything.
        /// </summary>
        private void EndSession()
        {
            _session?.Dispose();
            _session = null;
        }

        /// <summary>Tells the person what became of it (<see cref="RequestLeftBehind"/>).</summary>
        internal void SayTheRequestLeft()
        {
            if (!_disposed && !IsDisposed)
                ShowStatus(ClaudeProgressText.LeftWithItsReply, true);
        }

        private void btnStop_Click(object sender, EventArgs e)
        {
            // The second click of a double click on the button that began it: in a low window the pane scrolls to Stop, which
            // can come to stand under the pointer.
            if (PressedAt - _beganAt <= TimeSpan.FromMilliseconds(SystemInformation.DoubleClickTime))
                return;
            btnStop.Enabled = false;
            _stoppedByPerson = true;
            _requestTimer.Stop();
            ShowStatus("Stopping...", false);
            StopRequest();
        }

        /// <summary>
        /// Puts the AI's answer in the draft: in place of <paramref name="selection"/>, or without one in place of all the text
        /// above the signature and the quoted mail. Pictures, tables and other objects stay unless the answer takes one out, which
        /// <paramref name="done"/> then says. A new draft takes the place of all that was there when its button was pressed. One
        /// step for Ctrl+Z, and a write that fails is taken back. The title the answer names goes in after the text, and an answer
        /// that is a title alone leaves the text as it is.
        /// </summary>
        private bool WriteAnswerToDocument(
            string answer, object doc, string request, DraftRound round, DraftSelection selection, out string done)
        {
            done = null;
            try
            {
                DraftAnswer read = round.StartsOver
                    ? DraftAnswer.ReadNew(answer, sent: round.Draft.Text, request)
                    : DraftAnswer.Read(answer, sent: round.Draft.Selected ?? round.Draft.Text, request);
                if (read.IsTitleAlone)
                {
                    if (round.StartsOver)
                    {
                        ShowStatus("Claude wrote a title and no text. Your draft is as it was; try again.", true);
                        return false;
                    }

                    done = read.Done(DraftWriteReport.TextStays, PutTitle(round.Draft.Title, read.Title));
                    return true;
                }

                DebugLog("WriteDraft BEFORE", doc);
                (bool written, string error) = read.PutIn(doc, selection, out DraftWriteReport report);
                DebugLog("WriteDraft AFTER", doc);
                if (written)
                {
                    done = read.Done(report, PutTitle(round.Draft.Title, read.Title));
                    return true;
                }

                Debug.WriteLine("WriteAnswerToDocument: " + error);
                ShowStatus(report.Explain(error), true);
                return false;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex) || ex is InvalidOperationException)
            {
                Debug.WriteLine("WriteAnswerToDocument error: " + ex.Message);
                ShowStatus("Could not update email: " + ex.Message, true);
                return false;
            }
        }

        /// <summary>
        /// Gives the mail the title <paramref name="named"/> in an answer to a request that was given
        /// <paramref name="given"/>, and returns what the pane says of it; null when the title stays, and for a request about
        /// a selection, which is given none.
        /// </summary>
        private string PutTitle(DraftTitle given, string named) =>
            given == null ? null : WithTheMail(item => item == null ? null : _title.Put(item, given, named, MailWindow));
    }
}
