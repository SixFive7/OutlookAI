// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Writing a draft's text in Word's editor, and reading back what was stored.
    public sealed partial class OutlookComSession
    {
        /// <summary>What <see cref="ReviseHeldDocument"/> is to write in a draft.</summary>
        private sealed class DraftToWrite
        {
            /// <summary>The new text; null leaves the one that is there.</summary>
            internal ComDraftBody? Body { get; init; }

            /// <summary>The signature that is put in; null for none.</summary>
            internal ComSignatureOverride? Signature { get; init; }

            /// <summary>
            /// Whether that is the account's default one. Without a file, or when Outlook has put it in already, it is left
            /// out and that is no failure.
            /// </summary>
            internal bool SignatureIsAccountDefault { get; init; }

            /// <summary>Whether the signature that is there goes.</summary>
            internal bool RemoveSignature { get; init; }

            /// <summary>
            /// Whether this is a reply or forward that Outlook has just made, in which nobody has written anything yet.
            /// </summary>
            internal bool JustDerived { get; init; }

            /// <summary>What the draft was before an update; null for a draft that is being made.</summary>
            internal DraftBefore? Stored { get; init; }

            /// <summary>Outlook's main window when the user has the draft open in its reading pane; null otherwise.</summary>
            internal object? MainWindow { get; init; }
        }

        /// <summary>What came of it. What was not reached is as in a new one.</summary>
        private sealed class WrittenDraft
        {
            /// <summary>Why nothing was written; null when it was written and saved.</summary>
            internal string? Error { get; private set; }

            /// <summary>Whether a save had begun: only before it is a failure sure to have left the draft as it was.</summary>
            internal bool SaveStarted { get; set; }

            /// <summary>What an update found in the open document, before it wrote there.</summary>
            internal DraftAsOpened? Opened { get; set; }

            internal bool OutlookPutInTheSignature { get; set; }

            internal bool AccountDefaultApplied { get; set; }

            internal bool SignatureRemoved { get; set; }

            /// <summary>Whether Outlook showed no window, and one was activated for the editor and hidden again.</summary>
            internal bool PromotedWindowless { get; set; }

            internal DraftWriteReport Objects { get; set; } = DraftWriteReport.Nothing;

            internal WrittenDraft Failed(string error)
            {
                Error = error;
                return this;
            }
        }

        /// <summary>
        /// Writes a text and a signature in a draft through Word's editor. Every draft goes through here: update_draft
        /// calls it, and the creators through <see cref="ComposeReopened"/>. In order: get the one inspector and its
        /// editor, mark a quoted mail and a signature that Outlook left unmarked, refuse an update when the editor does
        /// not show where one of them is (<see cref="DraftBefore.NotShownIn"/>), write, save, and read the draft again
        /// to see whether the edit was kept (<see cref="DraftEdit.WasKept"/>).
        /// <para>
        /// When anything fails before the save, the inspector is closed without saving, so that no half-written text
        /// reaches the draft. That does not hold when the process is ended meanwhile, because no <c>finally</c> runs
        /// then.
        /// </para>
        /// <para>
        /// A window that the user has the draft open in is never closed. The edit is one change there, which the user's
        /// Ctrl+Z takes back (<see cref="OneUndoStep"/>), and which is taken back here after a failure, because what the
        /// user typed since the last save is nowhere else. The same goes for a reply in the reading pane of <see cref="DraftToWrite.MainWindow"/>,
        /// which has no inspector (<see cref="OpenDraftWindow.InReadingPane"/>).
        /// </para>
        /// </summary>
        private WrittenDraft ReviseHeldDocument(object draftObject, DraftToWrite asked)
        {
            WrittenDraft done = new WrittenDraft();
            DraftEditorGate editorGate = EditorGate();
            ComDraftBody? body = asked.Body;
            ComSignatureOverride? signatureOverride = asked.Signature;
            bool signatureIsAccountDefault = asked.SignatureIsAccountDefault;
            bool removeSignature = asked.RemoveSignature;
            DraftBefore? stored = asked.Stored;
            object? mainWindow = asked.MainWindow;
            dynamic draft = draftObject;
            object? inspector = null;
            object? document = null;
            string? error = null;
            bool flushed = false;
            bool openOnScreen = false;
            bool saving = false;
            string? storedBefore = null;
            string wordBefore = string.Empty;
            string wordAfter = string.Empty;
            DraftEditorRoute route = DraftEditorRoute.Promote;
            try
            {
                if (signatureOverride != null && !File.Exists(signatureOverride.FilePath))
                {
                    if (!signatureIsAccountDefault)
                    {
                        return done.Failed(ComposeDocument.SignatureFileMissing);
                    }

                    // The account's default signature has no file any more, so there is none, as in Outlook itself.
                    signatureOverride = null;
                }

                // Ask for the inspector once and hold it. Each GetInspector makes another hidden inspector, and a
                // second one after the first was released has made an Outlook without a window hang for good.
                //
                // This is the moment at which Outlook could put in the account's default signature itself in a draft that
                // is being made, which the length of the text before and after tells. It has done that only in an
                // inspector on the object a creator returned, which is never opened (ComposeReopened).
                long textBeforeTouch = 0;
                if (stored == null)
                {
                    textBeforeTouch = CountNonWhitespaceText(TryGetString(() => (string?)draft.HTMLBody) ?? string.Empty);
                }

                // To see at the end whether the edit was kept.
                storedBefore = (string?)draft.Body;

                try
                {
                    inspector = mainWindow == null ? draft.GetInspector : OpenDraftWindow.InReadingPane(mainWindow, (string)draft.EntryID);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }

                if (inspector == null)
                {
                    return done.Failed("NoInspector");
                }

                // Only an update can find a window of the user: nobody has seen a draft that is still being made.
                openOnScreen = mainWindow != null || (stored != null && NativeWindows.IsWindowVisible(NativeWindows.WindowOf(inspector)));

                done.OutlookPutInTheSignature = stored == null
                    && CountNonWhitespaceText(TryGetString(() => (string?)draft.HTMLBody) ?? string.Empty) > textBeforeTouch;
                if (signatureIsAccountDefault && done.OutlookPutInTheSignature)
                {
                    // Outlook put in the default signature itself, so it is not added a second time.
                    signatureOverride = null;
                }

                // The editor comes by one of two routes (ComposeSurface.ObtainWordEditor). Direct: read it from an
                // inspector that is never activated. This works when Outlook shows a window, or after one window was
                // activated in it. Promote: activate the inspector and hide its window again, needed once in an Outlook
                // without a window. Each route needs its own way to save below.
                //
                // In a window of the user the editor is only read: activating would take the keyboard to that window.
                bool windowless = false;
                document = openOnScreen
                    ? ComposeSurface.ReadEditorDirectly(inspector!, out string? editorError)
                    : ComposeSurface.ObtainWordEditor(inspector!, editorGate, out route, out windowless, out editorError);
                if (document == null)
                {
                    error = editorError ?? ComErrorTokens.NoWordEditor;
                }
                else
                {
                    // Reported only when Outlook had no window that a person could see.
                    done.PromotedWindowless = route == DraftEditorRoute.Promote && windowless;
                    wordBefore = WordRange.ReadWholeText(document!);
                }

                // Outlook marks no quoted mail in a plain-text draft. Without a mark all of it would count as the text
                // to be replaced. In a reply or forward that Outlook has just made, everything there is the quoted
                // mail. In a saved draft the user's text stands above it, so the line that Outlook puts above a quote
                // tells where it begins, and a signature is known by its words. This has to come before anything is
                // written.
                if (error == null && asked.JustDerived)
                {
                    _ = UnmarkedQuote.MarkWhatIsThere(document!);
                }
                else if (error == null)
                {
                    UnmarkedDraft.Mark(document!, draftObject);
                }

                if (error == null && stored != null)
                {
                    // What an update does not replace has to be there afterwards, also when the update fails.
                    done.Opened = DraftAsOpened.Read(document!, openOnScreen);

                    // The part exists and is not marked, so the new text would take its place.
                    string? notShown = stored.NotShownIn(done.Opened);
                    error = notShown == null ? null : ComErrorTokens.With(ComErrorTokens.PartNotInEditor, notShown);
                }

                if (error == null)
                {
                    object written = document!;
                    ComSignatureOverride? signature = signatureOverride;
                    DraftAsOpened? held = done.Opened;
                    void ReadTextAfter()
                    {
                        if (held != null && body != null)
                        {
                            held.TextAfter = DraftAsOpened.Read(written, openOnScreen).TextAsStored;
                        }
                    }

                    if (openOnScreen)
                    {
                        // The window stays open, so the mail in it is saved. Saving is part of the one step, so that a
                        // failed save takes the text back too.
                        (error, done.SignatureRemoved, done.AccountDefaultApplied, done.Objects) = AsOneStep(
                            written, held!, signature == null && !removeSignature,
                            () => WriteInto(written, body, signature, signatureIsAccountDefault, removeSignature),
                            () =>
                            {
                                ReadTextAfter();
                                string? refused = DraftEdit.MarkChanged(inspector!);
                                saving = refused == null;
                                return refused ?? DraftEdit.Save(inspector!);
                            });
                        flushed = error == null;
                    }
                    else
                    {
                        (error, done.SignatureRemoved, done.AccountDefaultApplied, done.Objects) =
                            WriteInto(written, body, signature, signatureIsAccountDefault, removeSignature);
                        wordAfter = WordRange.ReadWholeText(written);
                        if (error == null)
                        {
                            ReadTextAfter();
                        }
                    }
                }

                if (error == null && !openOnScreen && route == DraftEditorRoute.Direct)
                {
                    // Close(olSave) keeps the edit only when the inspector's own mail was changed first.
                    // CurrentItem.Save() keeps nothing in an inspector that was never activated.
                    error = DraftEdit.MarkChanged(inspector!);
                    if (error == null)
                    {
                        saving = true;
                        ((dynamic)inspector!).Close(ComposeSurface.OlSave);
                        flushed = true;
                    }
                }
                else if (error == null && !openOnScreen)
                {
                    // After an activation it is the other way round: Close(olSave) keeps nothing of a draft that was
                    // saved before, and saving the inspector's own mail does. So save it, and close without saving,
                    // because a second save would write the draft anew from the mail.
                    saving = true;
                    error = DraftEdit.Save(inspector!);
                    flushed = error == null;
                    if (flushed)
                    {
                        try
                        {
                            ((dynamic)inspector!).Close(ComposeSurface.OlDiscard);
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                    }
                }

                if (flushed && !openOnScreen && !DraftEdit.WasKept(wordBefore, wordAfter, storedBefore, ReadStoredText(draftObject)))
                {
                    if (route == DraftEditorRoute.Direct)
                    {
                        ComposeSurface.DirectEditNotKept(editorGate);
                    }

                    return done.Failed(ComErrorTokens.EditNotKept);
                }

                return flushed ? done : done.Failed(error ?? "BodyReplaceFailed");
            }
            catch (Exception ex) when (!flushed && IsComCallFailure(ex))
            {
                // Not after the save. Then only reading the draft back is left, and when that fails nobody knows
                // whether the text is in it. The caller has to report an error, because a creator that is told "not
                // placed" puts the text in a second time.
                return done.Failed(DescribeComFailure(ex));
            }
            finally
            {
                done.SaveStarted = saving;
                if (!flushed && inspector != null && !openOnScreen)
                {
                    // Close without saving, so that a failed edit leaves the draft as it was. After a success the
                    // inspector is closed already.
                    try
                    {
                        ((dynamic)inspector!).Close(ComposeSurface.OlDiscard);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                }

                Release(document);
                Release(inspector);
            }
        }

        /// <summary>
        /// The error of update_draft after <see cref="ReviseHeldDocument"/> failed. Before the save began it is marked
        /// <see cref="ComErrorTokens.RevisionNotSaved"/>, unless the error itself already says that the draft is
        /// unchanged, or that the user's open window still has a part of the change (<see cref="AsOneStep"/>): that part
        /// goes with the next save there.
        /// </summary>
        internal static string RevisionFailure(bool saveStarted, string error)
        {
            bool saysSoItself = error == ComposeDocument.SignatureFileMissing || error == ComposeDocument.SignatureFileEmpty || error == "NoInspector" || error == ComErrorTokens.EditNotKept
                || ComErrorTokens.TryRead(error, ComErrorTokens.NoWordEditor, out _)
                || ComErrorTokens.TryRead(error, ComErrorTokens.ActivateFailed, out _)
                || ComErrorTokens.TryRead(error, ComErrorTokens.PartNotInEditor, out _);

            // Without the editor's own mail nothing can have been saved.
            bool saved = saveStarted && !error.StartsWith("NoCurrentItem", StringComparison.Ordinal);
            bool stillThere = error.EndsWith(StillThere, StringComparison.Ordinal);
            return saved || stillThere || saysSoItself ? error : ComErrorTokens.With(ComErrorTokens.RevisionNotSaved, error);
        }

        /// <summary>
        /// Runs <paramref name="write"/> and then <paramref name="save"/> in a window that the user has open, as one
        /// change (<see cref="OneUndoStep"/>). When either is refused, all of it is taken back. The same when the quoted mail, or a
        /// signature that was to stay, is not what it was: the user typed there meanwhile, and the text goes to places that
        /// were read before. What they typed in the text itself is found when the saved draft is read back. The error says
        /// what the window shows afterwards.
        /// </summary>
        internal static (string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects) AsOneStep(
            object document,
            DraftAsOpened opened,
            bool signatureStays,
            Func<(string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects)> write,
            Func<string?> save)
        {
            (string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects) written = default;
            OneUndoStep.Outcome step = OneUndoStep.Run(
                document,
                "OutlookAI",
                () =>
                {
                    written = write();
                    return written.Error ?? (opened.StandsBelowTheTextOf(document, signatureStays) ? null : TypedMeanwhile);
                },
                save);

            // Word takes its text back, and not the importance of the mail, which an edit changes and puts back.
            bool partOfItStays = step.PartlyChanged || step.Error?.StartsWith(DraftEdit.ImportanceNotRestored, StringComparison.Ordinal) == true;
            string? error = step.Error == null ? null : step.Error + (partOfItStays ? StillThere : TakenBack);
            return (error, written.SignatureRemoved, written.AccountDefaultApplied, written.Objects ?? DraftWriteReport.Nothing);
        }

        private const string TypedMeanwhile =
            "the user typed in the draft's open window while it was being changed. Ask them to leave it for a moment, and try again";

        private const string TakenBack =
            "; the draft's open window shows the text of before again, without what was typed there during the change";

        private const string StillThere = "; the draft's open window still shows the change, or a part of it";

        /// <summary>
        /// Writes in the draft's document, in this order: the signature that goes, the one that comes, and the text, or
        /// without a text only what has to go. Returns what became of the signature and of the objects in the draft.
        /// </summary>
        private static (string? Error, bool SignatureRemoved, bool AccountDefaultApplied, DraftWriteReport Objects) WriteInto(
            object document,
            ComDraftBody? body,
            ComSignatureOverride? signature,
            bool signatureIsAccountDefault,
            bool removeSignature)
        {
            bool removed = false;
            DraftWriteReport objects = DraftWriteReport.Nothing;
            if (removeSignature)
            {
                // In a new draft this is the signature that Outlook put in itself.
                (bool removedOk, bool wasThere, string? removeError) = ComposeDocument.RemoveSignature(document);
                removed = wasThere;
                if (!removedOk)
                {
                    return (removeError ?? "SignatureRemoveFailed", removed, false, objects);
                }
            }

            if (signature != null)
            {
                (bool sigOk, string? sigError) = ComposeDocument.ApplySignature(document, signature.FilePath);
                if (!sigOk)
                {
                    return (sigError ?? "SignatureInsertFailed", removed, false, objects);
                }
            }

            bool defaultApplied = signature != null && signatureIsAccountDefault;
            if (body != null)
            {
                (bool bodyOk, string? bodyError) = body.LeavesText
                    ? ComposeDocument.TakeOutOfDraft(document, body.Options, out objects)
                    : body.IsHtml
                    ? ComposeDocument.WriteDraftHtml(document, body.Html, body.Options, out objects)
                    : ComposeDocument.WriteDraftText(document, body.Text, DraftTextLayout.LineBreaks, body.Options, out objects);
                if (!bodyOk)
                {
                    return (bodyError ?? "BodyInsertFailed", removed, defaultApplied, objects);
                }
            }

            // A picture above the quoted mail that is still linked to a file is embedded now, because Word would drop
            // it when the draft is written anew.
            _ = ComposeDocument.EmbedLinkedPictures(document);
            return (null, removed, defaultApplied, objects);
        }

        /// <summary>
        /// Loads Word through this draft before its first text is written, in an Outlook that shows no window
        /// (<see cref="ComposeSurface.LoadWordUnseen"/>), and then opens the draft again. While that runs, nothing here
        /// may hold the draft. It is skipped when Outlook has no Explorer, not even a pin: closing its only inspector
        /// would end Outlook before the text is in.
        /// </summary>
        private void LoadWordUnseen(ref object? draft, string entryId, string? storeId)
        {
            object? held = draft;
            bool opened = ComObjects.TryCount(() => ((dynamic)_application!).Explorers) > 0 && ComposeSurface.LoadWordUnseen(
                EditorGate(),
                () =>
                {
                    Release(held);
                    held = null;
                    return OpenItem(entryId, storeId);
                });
            draft = held;
            if (opened)
            {
                draft = OpenItem(entryId, storeId);
            }
        }

        /// <summary>
        /// The text that is stored of this draft. Opened again by its EntryID, because the object held here has what
        /// was written to it, stored or not.
        /// </summary>
        private string? ReadStoredText(object item)
        {
            object? stored = null;
            try
            {
                stored = OpenItem((string)((dynamic)item).EntryID, TryGetItemStoreId(item));
                return (string?)((dynamic)stored!).Body;
            }
            finally
            {
                Release(stored);
            }
        }

        private static long CountNonWhitespaceText(string html)
        {
            if (html.Length == 0)
            {
                return 0;
            }

            string text = OutlookAI.Core.AddIn.HtmlToText.Convert(html);
            long count = 0;
            foreach (char c in text)
            {
                if (!char.IsWhiteSpace(c))
                {
                    count++;
                }
            }

            return count;
        }

        /// <summary>The characters that a draft's own text has to have when it is read back.</summary>
        private static string CharactersOf(ComDraftBody body)
        {
            // The marks by which a text names the draft's own pictures and tables are not written in the draft.
            return body.IsHtml ? DraftCharacters.OfHtml(body.Html)
                : DraftCharacters.Of(body.Options.ReadsTokens ? ObjectTokens.Any.Replace(body.Text, string.Empty) : body.Text);
        }

        /// <summary>The pauses, in milliseconds, before a draft that read back differently is read again.</summary>
        private static readonly int[] ReadBackPauses = { 250, 500, 1000 };

        /// <summary>
        /// Opens a draft again after its last save and compares it with what was asked (<see cref="DraftReadBack"/>).
        /// Returns null, or <see cref="ComErrorTokens.DraftNotAsAsked"/> with the parts that differ. The object the
        /// draft was written through is released first, because it could still show what was never stored;
        /// <paramref name="draft"/> is then the one opened again.
        /// <para>
        /// An Outlook that is still starting gives empty answers for a moment, so a difference has to stay for 1.75
        /// seconds before it counts. Throws when the draft still does not open by then.
        /// </para>
        /// </summary>
        /// <param name="linkedPictures"><see cref="StoredBody.LinkedPictures"/> of the draft, when it is as asked.</param>
        private string? ReadBack(ref object? draft, string? entryId, string? storeId, DraftExpectation expected, out int linkedPictures)
        {
            linkedPictures = 0;
            for (int attempt = 0; ; attempt++)
            {
                bool last = attempt == ReadBackPauses.Length;
                try
                {
                    if (entryId != null)
                    {
                        Release(draft);
                        draft = null;
                        draft = OpenItem(entryId, storeId);
                    }

                    StoredDraft stored = DraftBefore.ReadStored(draft!);
                    IReadOnlyList<string> parts = DraftReadBack.Differences(expected, stored);
                    if (parts.Count == 0)
                    {
                        linkedPictures = stored.Body?.LinkedPictures ?? 0;
                        return null;
                    }

                    if (last)
                    {
                        return ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, DraftReadBack.Write(parts, expected));
                    }
                }
                catch (Exception ex) when (!last && IsComCallFailure(ex))
                {
                }

                PumpedStaRunner.PumpedWait(ReadBackPauses[attempt]);
            }
        }
    }
}
