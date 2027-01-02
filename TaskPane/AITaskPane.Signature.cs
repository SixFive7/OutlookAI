// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>The signature of the mail: "Select the best signature", and the AI's own choice after it wrote the text.</summary>
    public partial class AITaskPane
    {
        /// <summary>How much of an unusable answer the status line quotes.</summary>
        private const int AnswerExcerptChars = 60;

        private const string SignaturesNotRead = "The signatures in Outlook could not be read.";

        /// <summary>"Select the best signature" on a signature with something of the person's own: asked in the status line, as long as it says so.</summary>
        private readonly DraftReplacement _signatureReplacement =
            new DraftReplacement(TimeSpan.FromMilliseconds(SystemInformation.DoubleClickTime), stands: TimeSpan.MaxValue);

        // "Select the best signature" is off without one.
        private bool _signaturesAvailable;

        /// <summary>
        /// What the signature region held when this pane last put a signature in, and that signature's name. A region that reads
        /// otherwise now was changed by the person, and stays. Null until the pane has put one in this mail.
        /// </summary>
        private string _signatureRegionWhenPut;
        private string _signatureNamePut;

        /// <summary>One automatic choice at a time.</summary>
        private bool _autoSignatureBusy;

        /// <summary>
        /// The signature button is enabled only while at least one signature is installed; looked at when the pane is
        /// built and when it is reused. A folder that cannot be read holds none, and must not keep the pane from opening.
        /// </summary>
        private void RefreshSignatureAvailability()
        {
            try
            {
                _signaturesAvailable = SignatureCatalog.AnySignature();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AnySignature: " + ex.Message);
                _signaturesAvailable = false;
            }
            btnSelectSignature.Enabled = _signaturesAvailable && !_isProcessing;
        }

        private async void btnSelectSignature_Click(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            try { await ProcessSelectSignature(); }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        // === Select the best signature ===

        /// <summary>
        /// Has the AI pick the best of the signatures the sending account can use, from the draft, the quoted mails and the
        /// recipients, and puts it in. With one of them there is nothing to choose and no AI call. A signature with something of the
        /// person's own in it goes on a second press only.
        /// </summary>
        private async Task ProcessSelectSignature()
        {
            SignatureCandidates available = null;
            string draftText = null;
            string threadText = null;
            string region = null;
            await RunDocumentActionAsync(
                "SelectSignature",
                ready: () =>
                {
                    available = ReadSignatureCandidates();
                    string whyNone = available == null ? SignaturesNotRead : available.WhyNone;
                    if (whyNone == null)
                        return true;
                    RefreshSignatureAvailability();
                    ShowStatus(whyNone, true);
                    return false;
                },
                read: doc =>
                {
                    region = ComposeDocument.ReadSignatureText(doc);
                    if (region.Length == 0 && WithTheMail(item => UnmarkedDraft.QuoteIsNotTold(doc, item)))
                    {
                        ShowStatus(UnmarkedDraft.NoSignature, true);
                        return false;
                    }
                    if (!MayReplaceSignature(region, available.Installed))
                        return false;
                    draftText = ComposeDocument.ReadDraftText(doc);
                    threadText = ComposeDocument.ReadThreadText(doc);
                    return true;
                },
                run: async doc =>
                {
                    string recipientsText = GetRecipientSummary();
                    return await RunRequestAsync(async (stop, progress) =>
                    {
                        IReadOnlyList<SignatureInfo> signatures = available.Usable;
                        SignatureInfo chosen = signatures[0];
                        ClaudeRun answer = null;
                        if (signatures.Count > 1)
                        {
                            ShowStatus("Selecting the best signature...", false);
                            answer = await ClaudeService.SelectSignatureAsync(
                                signatures, draftText, threadText, recipientsText, stop, progress);
                            chosen = SignatureAutoChoice.FindNamed(signatures, answer.Answer.Text);
                            if (chosen == null)
                            {
                                string shown = TextCut.Start(answer.Answer.Text ?? "", AnswerExcerptChars, "...");
                                InvokeOnUI(() =>
                                {
                                    _requestTimer.Stop();
                                    ShowStatus("Claude answered \"" + shown + "\", which matches none of the signatures this account can use.", true);
                                });
                                return false;
                            }
                        }

                        bool applied = false;
                        await WhenOutlookIsFree.RunAsync(
                            InvokeOnUI, MailIsFree, SayTheAnswerWaits,
                            () => ComposeDocument.ReadSignatureText(doc),
                            now =>
                            {
                                // From here the status line says how it ended.
                                _requestTimer.Stop();
                                SignatureCandidates current = ReadSignatureCandidates();
                                SignatureInfo usable = current?.Find(chosen);
                                if (usable == null)
                                {
                                    ShowStatus(current == null ? SignaturesNotRead
                                        : "The account that sends this mail cannot use the signature \"" + chosen.Name + "\" any more. Nothing was changed.", true);
                                    return;
                                }
                                if (SignatureAutoChoice.ChangedByPerson(now, region) && !MayReplaceSignature(now, current.Installed))
                                    return;
                                if (!ApplySignatureToDocument(doc, usable.PreferredFilePath))
                                    return;

                                // The person asked for it, but the AI chose it: a later automatic choice may still change it.
                                RememberSignature(doc, chosen.Name);
                                ShowStatus(WithModelWarning("Applied signature \"" + chosen.Name + "\".", answer), false);
                                applied = true;
                            },
                            stop);
                        return applied;
                    });
                });
        }

        /// <summary>
        /// Whether the signature may go: at once when it is a signature and nothing else, whoever chose it, else on a second press.
        /// Word takes what is typed right in front of the signature into it, so it can hold a paragraph of the mail.
        /// </summary>
        private bool MayReplaceSignature(string region, IReadOnlyList<SignatureInfo> signatures)
        {
            // Only a question that can still be read is answered.
            if (!lblStatus.Visible || lblStatus.Text != DraftReplacement.SignatureQuestion)
                _signatureReplacement.Reset();
            bool nothingElse = SignatureAutoChoice.IsNothingButASignature(region, _signatureRegionWhenPut, _signatureNamePut, signatures);
            if (_signatureReplacement.Press(PressedAt, new DraftContent(nothingElse ? null : region, 0, 0)))
                return true;

            ShowStatus(DraftReplacement.SignatureQuestion, true);
            return false;
        }

        /// <summary>
        /// Puts the chosen signature in: in place of the one that is there, else above the quoted mail, else at the end. It is one
        /// step for Ctrl+Z, apart from the text's.
        /// </summary>
        private bool ApplySignatureToDocument(object capturedDoc, string signatureFilePath)
        {
            if (capturedDoc == null)
            {
                ShowStatus(NoMailText, true);
                return false;
            }

            DebugLog("ApplySignature BEFORE", capturedDoc);
            var applied = ComposeDocument.ApplySignatureAsOneStep(capturedDoc, signatureFilePath, out bool partlyChanged);
            DebugLog("ApplySignature AFTER", capturedDoc);

            if (applied.Applied)
                return true;

            DebugLog("ApplySignature failed", extra: applied.Error);
            if (partlyChanged)
                ShowStatus("The signature did not go in as it should (" + applied.Error + "). Check it before you send the mail.", true);
            else if (applied.Error == ComposeDocument.SignatureFileMissing)
                ShowStatus("The signature's file no longer exists.", true);
            else if (applied.Error == ComposeDocument.SignatureFileEmpty)
                ShowStatus("The signature file inserted no content.", true);
            else
                ShowStatus("The signature could not be put in. Click in the text of the mail and try again.", true);
            return false;
        }

        // === The AI's own choice of a signature ===

        /// <summary>
        /// After the pane wrote the text, and only then: the AI chooses among the signatures the sending account can use, and its
        /// choice goes in, in place of the draft's, whoever chose that, or where there is none. Only with the tick box on, and when
        /// <see cref="SignatureAutoChoice.Plan"/> leaves a choice. A signature the person changed since the pane last put one in, or
        /// since this action began, stays, also when they did so while the AI chose. Never shown as an error: nobody asked for it.
        /// </summary>
        /// <param name="regionAtActionStart">The signature region's text when this action read the draft.</param>
        /// <param name="said">What the pane said of the text it wrote, which has to stay readable.</param>
        private async Task ChooseSignatureAutomaticallyAsync(string regionAtActionStart, string said)
        {
            if (_disposed || IsDisposed || _autoSignatureBusy || !ClaudeService.AutoChooseSignature)
                return;

            // A change by the person shows against this: what the pane last put in, else what was there as this action began.
            string before = _signatureRegionWhenPut ?? regionAtActionStart;
            _autoSignatureBusy = true;
            try
            {
                IReadOnlyList<SignatureInfo> candidates;
                string draftText;
                string threadText;
                object doc = GetWordDocument();
                if (doc == null)
                    return;
                try
                {
                    string region = ComposeDocument.ReadSignatureText(doc);
                    SignatureCandidates available = ReadSignatureCandidates();
                    if (available == null)
                        return;
                    SignatureAutoChoicePlan plan = SignatureAutoChoice.Plan(
                        true, available, region.Length > 0, !SignatureAutoChoice.MayBeReplaced(region, before, _signatureNamePut, available.Installed));
                    DebugLog("Automatic signature: " + plan.Outcome);
                    if (plan.Outcome != SignatureAutoChoiceOutcome.Choose)
                        return;
                    candidates = plan.Candidates;
                    draftText = ComposeDocument.ReadDraftText(doc);
                    threadText = ComposeDocument.ReadThreadText(doc);
                }
                finally
                {
                    ThisAddIn.ReleaseCom(doc);
                }

                // One signature to add to a draft that has none needs no choice, but it is put in like a chosen one, under
                // Stop: a reply that goes away takes what is on its way to it along.
                string recipientsText = GetRecipientSummary();
                await RunRequestAsync(async (stop, progress) =>
                {
                    SignatureInfo chosen = candidates[0];
                    ClaudeRun answer = null;
                    if (candidates.Count > 1)
                    {
                        answer = await ClaudeService.SelectSignatureAsync(
                            candidates, draftText, threadText, recipientsText, stop, progress);
                        chosen = SignatureAutoChoice.FindNamed(candidates, answer.Answer.Text);
                        DebugLog("Automatic signature, the AI answered", extra: chosen == null ? "nothing on the list" : chosen.Name);
                    }

                    // It waits without a word: "Done!" stands there for the text, and nobody asked for this.
                    return chosen != null && await WhenOutlookIsFree.RunAsync(
                        InvokeOnUI, MailIsFree, () => { }, ReadDocumentAndSignature,
                        now => PutAutomaticSignature(now.Document, now.Region, chosen, before, said, answer), stop);
                }, showsProgress: false);
            }
            catch (OperationCanceledException)
            {
                if (_stoppedByPerson)
                    InvokeOnUI(() => ShowStatus("Stopped. The text is in your draft; its signature is unchanged.", false));
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Automatic signature: " + ex.Message);
            }
            finally
            {
                _autoSignatureBusy = false;
            }
        }

        /// <summary>The mail's document, to be released, and what its signature region holds; null when there is none.</summary>
        private (object Document, string Region) ReadDocumentAndSignature()
        {
            object doc = GetWordDocument();
            try
            {
                return (doc, doc == null ? "" : ComposeDocument.ReadSignatureText(doc));
            }
            catch
            {
                ThisAddIn.ReleaseCom(doc);
                throw;
            }
        }

        /// <summary>
        /// Puts the automatic choice in, unless it is there already, or while the AI chose the person changed the signature, chose
        /// another account to send from or switched this off. Releases <paramref name="doc"/>.
        /// </summary>
        private void PutAutomaticSignature(object doc, string region, SignatureInfo chosen, string before, string said, ClaudeRun answer)
        {
            if (doc == null)
                return;
            try
            {
                SignatureCandidates current = ClaudeService.AutoChooseSignature ? ReadSignatureCandidates() : null;
                SignatureInfo usable = current?.Find(chosen);
                if (usable == null || !SignatureAutoChoice.GoesIn(usable, region, before, _signatureNamePut, current.Installed))
                    return;
                if (ApplySignatureToDocument(doc, usable.PreferredFilePath))
                {
                    RememberSignature(doc, chosen.Name);
                    ShowStatus(WithModelWarning(DraftAnswer.WithSignature(said, chosen.Name), answer), false);
                }
            }
            finally
            {
                ThisAddIn.ReleaseCom(doc);
            }
        }

        /// <summary>What the signature region holds now that this pane put <paramref name="name"/> there.</summary>
        private void RememberSignature(object doc, string name)
        {
            try
            {
                _signatureRegionWhenPut = ComposeDocument.ReadSignatureText(doc);
                _signatureNamePut = name;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                _signatureRegionWhenPut = null;
                _signatureNamePut = null;
            }
        }

        /// <summary>The signatures the draft's sending account can use, by the rule of the mail server's drafts. Null when they cannot be read.</summary>
        private SignatureCandidates ReadSignatureCandidates()
        {
            object item = null;
            object account = null;
            try
            {
                item = GetCurrentMailItem();
                SignatureSendingAccount sending = null;
                if (item != null)
                {
                    try
                    {
                        account = ((dynamic)item).SendUsingAccount;
                        if (account != null)
                            sending = new SignatureSendingAccount(
                                (string)((dynamic)account).SmtpAddress, (string)((dynamic)account).DisplayName);
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex)) { }
                }

                return SignatureSelector.Candidates(SignatureEnvironment.ReadCurrent(), sending);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Signature candidates: " + ex.Message);
                return null;
            }
            finally
            {
                ThisAddIn.ReleaseCom(account);
                ThisAddIn.ReleaseCom(item);
            }
        }

        /// <summary>The mail's recipients for the AI, one "Name &lt;address&gt;" a line.</summary>
        private string GetRecipientSummary()
        {
            object item = null;
            try
            {
                item = GetCurrentMailItem();
                if (item == null) return "";

                var sb = new StringBuilder();
                foreach (var recipient in MailRecipients.Read(item))
                {
                    string name = recipient.Name;
                    string address = recipient.Address;
                    if (string.IsNullOrWhiteSpace(name) && string.IsNullOrWhiteSpace(address))
                        continue;

                    if (sb.Length > 0) sb.AppendLine();
                    sb.Append(name ?? "");
                    if (!string.IsNullOrWhiteSpace(address) && !string.Equals(address, name, StringComparison.OrdinalIgnoreCase))
                        sb.Append(" <").Append(address).Append(">");
                }

                return sb.ToString();
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return "";
            }
            finally
            {
                ThisAddIn.ReleaseCom(item);
            }
        }
    }
}
