// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Changing a draft and discarding one, with its recipients and its files.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// For update_draft: changes an unsent draft where it is. A new text replaces the old one and leaves the
        /// signature and the quoted mail as they are. A list of recipients replaces the list of that kind. A new
        /// subject keeps the draft in its thread. Only a mail that was not sent and is in a Drafts folder is changed.
        /// <para>
        /// When Word's editor cannot be had, the update is refused and the draft stays as it was. The creators then put
        /// the text into the HTML at the top, but here that would leave the old text below the new one.
        /// </para>
        /// <para>
        /// The process can be ended between any two steps, when a call takes too long. No <c>finally</c> runs then, and
        /// the draft is left half changed. So that the same call can be made again, <paramref name="resume"/> holds
        /// what the draft had before the first try. Attachments are brought to the state asked for and not added once
        /// more (<see cref="DraftAttachmentPlan"/>), and the place in the thread comes from that record, because the
        /// first try can have changed it in the draft already. It does not matter whether Outlook kept what the first
        /// try did.
        /// </para>
        /// </summary>
        public ComDraftUpdateResult? TryUpdateDraft(
            string entryIdHex,
            string? storeId,
            ComDraftBody? body,
            string? subject,
            IReadOnlyList<string>? toRecipients,
            IReadOnlyList<string>? ccRecipients,
            IReadOnlyList<string>? bccRecipients,
            int? importance,
            bool? requestReadReceipt,
            ComSignatureOverride? signatureOverride,
            IReadOnlyList<string> attachmentsToAdd,
            IReadOnlyList<string> attachmentsToRemove,
            ComDraftUpdateResume? resume,
            bool display,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComDraftUpdateResult? result = _runner.Run<ComDraftUpdateResult?>(() =>
            {
                // Without a pin, closing the draft's inspector can end an Outlook that has no window.
                EnsureComposeSurfacePin();
                dynamic ns = _namespace!;
                object? item = null;
                object? fresh = null;
                object? mainWindow = null;
                bool mayBeChanged = false;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out item) ?? CheckEditableDraft(item!, (object)ns);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    mayBeChanged = true;

                    // A draft that the user has open, in a window of its own or in the reading pane, is changed through
                    // the mail in that window, and the window stays open. When a window gives no answer, the stored
                    // draft is changed and the answer says so.
                    object? inWindow = MailInItsWindow(item!, out IntPtr openWindow, out mainWindow, out string? windowsNotRead);
                    if (inWindow != null)
                    {
                        Release(item);
                        item = inWindow;
                    }

                    List<string> changed = new List<string>();
                    List<string> unresolved = new List<string>();

                    if (openWindow == IntPtr.Zero && (body != null || signatureOverride != null))
                    {
                        LoadWordUnseen(ref item, entryIdHex, storeId);
                    }

                    // For the read-back at the end.
                    DraftBefore before = DraftBefore.Read(item!);
                    DraftExpectation expected = new DraftExpectation();
                    DraftAsOpened? opened = null;
                    bool bodyReplaced = false;
                    bool wordPlaced = false;
                    bool overrideApplied = false;
                    DraftWriteReport objects = DraftWriteReport.Nothing;

                    // The order matters for a draft that is saved already. Its inspector edits an object of its own, so
                    // saving the one held here afterwards would write the old text back over the new one. Changing and
                    // saving the properties first does not work either: right after a save a new inspector has no Word
                    // editor. So the text goes in first on a draft that was just opened, the inspector saves and
                    // closes, and the other changes are made on the draft opened once more.
                    //
                    // Pictures are counted before and after, so that the answer can say that one got lost. Word drops a
                    // picture that is linked to a file and not embedded.
                    int imagesBefore = 0;
                    bool countImages = body != null || signatureOverride != null;
                    if (countImages)
                    {
                        imagesBefore = OutlookAI.Core.Text.HtmlBodyComposer.CountInlineImages(
                            TryGetString(() => (string?)((dynamic)item!).HTMLBody));
                    }

                    // Decided before the editor is touched, so that a refusal leaves the draft as it was.
                    AddIn.SignatureDecision? signature = null;
                    ComSignatureOverride? toInsert = null;
                    ComSignatureOutcome? signatureOutcome = null;
                    if (signatureOverride != null)
                    {
                        signature = DecideSignatureForDraft(item!, signatureOverride);
                        if (signature.Refusal != null)
                        {
                            capturedError = ComErrorTokens.With(ComErrorTokens.SignatureRefused, signature.Refusal);
                            return null;
                        }

                        toInsert = signature.FilePath != null ? new ComSignatureOverride(signature.Name!, signature.FilePath) : null;
                    }

                    if (body != null || signatureOverride != null)
                    {
                        WrittenDraft written = ReviseHeldDocument(
                            item!,
                            new DraftToWrite
                            {
                                Body = body,
                                Signature = toInsert,
                                RemoveSignature = signature?.RemoveExisting == true,
                                Stored = before,
                                MainWindow = mainWindow,
                            });
                        if (written.Error != null)
                        {
                            capturedError = RevisionFailure(written.SaveStarted, written.Error);
                            return null;
                        }

                        opened = written.Opened;
                        objects = written.Objects;
                        wordPlaced = true;
                        bodyReplaced = body is { LeavesText: false };
                        overrideApplied = toInsert != null;
                        if (bodyReplaced)
                        {
                            changed.Add("body");
                        }

                        if (objects.Removed.Count > 0)
                        {
                            changed.Add("objectsRemoved");
                        }

                        if (toInsert != null || written.SignatureRemoved)
                        {
                            changed.Add("signature");
                        }

                        if (signature != null)
                        {
                            signatureOutcome = ComSignatureOutcome.From(
                                signature, toInsert?.Name, signature.RemoveExisting ? written.SignatureRemoved : (bool?)null);
                        }

                        // Without a new text the old one has to be there still, without a new signature the old one,
                        // and the quoted mail always.
                        expected = DraftExpectation.OfAnUpdate(
                            bodyReplaced ? CharactersOf(body!) : null, toInsert != null, signature?.RemoveExisting == true, before, opened!,
                            objects);
                    }

                    // Opened again after the inspector saved, so that this object has the new text. The mail in an open
                    // window has it already.
                    if (inWindow != null)
                    {
                        fresh = item;
                        item = null;
                    }
                    else
                    {
                        fresh = OpenItem(entryIdHex, storeId);
                    }

                    dynamic draft = fresh!;
                    if (inWindow != null || opened?.OnScreen == true)
                    {
                        if (!wordPlaced)
                        {
                            // A name typed in the window's To line becomes a recipient when the mail is saved.
                            draft.Save();
                        }

                        before.TakeHeadOf(fresh!);
                    }

                    // Add first, then remove. When the process is ended in between, the draft then has a file twice,
                    // which the user can see and undo. The other way round it would have lost one. Outlook adds at the
                    // end, so the files that were there before keep the places at which the plan saw them.
                    //
                    // The names are read once more only when the call is about attachments, because that is a call to
                    // Outlook for each file.
                    IReadOnlyList<string>? namesNow = attachmentsToAdd.Count == 0 && attachmentsToRemove.Count == 0
                        ? Array.Empty<string>()
                        : AttachmentFileNames((object)draft);
                    if (resume != null && attachmentsToAdd.Count > 0
                        && (namesNow == null || namesNow.Count(n => n.Length == 0) > resume.AttachmentNamesBefore.Count(n => n.Length == 0)))
                    {
                        // What the first try attached cannot be seen, or not all of it, and would be attached a second time.
                        capturedError = "the attachments of the draft did not read, so no file was attached";
                        return null;
                    }

                    DraftAttachmentWork plan = DraftAttachmentPlan.BuildForAttempt(
                        resume, namesNow ?? Array.Empty<string>(), attachmentsToAdd, attachmentsToRemove);

                    // Files that got lost with the change of the text. Not counted when a picture was meant to go.
                    int lost = toInsert == null && signature?.RemoveExisting != true && objects.Removed.Count == 0 && objects.ShapesRemoved == 0
                        ? before.FilesLostIn(AttachmentFileNames(fresh!))
                        : 0;
                    (List<string> added, List<string> failedToAttach, List<string> removed) = ApplyAttachments((object)draft, plan);
                    expected.Attachments = Math.Max(added.Count, lost + (AttachmentFileNames(fresh!)?.Count ?? 0));

                    // What an earlier, interrupted try did already is reported as done, because the caller asked for an
                    // end state.
                    added.AddRange(plan.AlreadyAttached);
                    removed.AddRange(plan.AlreadyRemoved);
                    if (removed.Count > 0)
                    {
                        changed.Add("attachmentsRemoved");
                    }

                    if (added.Count > 0)
                    {
                        changed.Add("attachmentsAdded");
                    }

                    // A kind of recipient the caller did not name stays as it is.
                    if (toRecipients != null)
                    {
                        ReplaceRecipients(draft, 1, toRecipients, unresolved);
                        changed.Add("to");
                    }

                    if (ccRecipients != null)
                    {
                        ReplaceRecipients(draft, 2, ccRecipients, unresolved);
                        changed.Add("cc");
                    }

                    if (bccRecipients != null)
                    {
                        ReplaceRecipients(draft, 3, bccRecipients, unresolved);
                        changed.Add("bcc");
                    }

                    // A reply or a forward stays in its thread. A new mail keeps nothing of its earlier subject
                    // (MailTitle).
                    bool? topicPreserved = null;
                    if (subject != null)
                    {
                        // Setting a subject gives the draft a new place in the thread. An interrupted try can have done
                        // that already, so the record of before it is what counts.
                        string? currentTopic = ComDraftUpdateResume.ThreadTopicFor(
                            resume,
                            TryGetString(() => (string?)draft.ConversationTopic)
                                ?? TryGetPropertyString(draft, MailTitle.ConversationTopicProperty));
                        string? currentIndex = ComDraftUpdateResume.ThreadIndexFor(
                            resume, TryGetString(() => (string?)draft.ConversationIndex));

                        topicPreserved = MailTitle.Set((object)draft, subject, currentTopic, currentIndex);
                        changed.Add("subject");
                    }

                    ApplyDraftOptions(draft, importance, requestReadReceipt, changed);
                    draft.Save();

                    expected.Subject = subject ?? before.Subject;
                    expected.Recipients = before.CountsReplacing(toRecipients?.Count, ccRecipients?.Count, bccRecipients?.Count);
                    expected.RecipientsReplaced = toRecipients != null || ccRecipients != null || bccRecipients != null;
                    expected.Importance = importance;
                    expected.ReadReceipt = requestReadReceipt;
                    expected.RefusedFiles = failedToAttach;
                    expected.RefusedFilesAreAnError = false;
                    capturedError = ReadBack(ref fresh, entryIdHex, storeId, expected, out int linkedPictures);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    bool displayed = false;
                    if (display)
                    {
                        object draftToShow = fresh!;
                        try
                        {
                            if (openWindow == IntPtr.Zero)
                            {
                                displayed = ShowDraft(draftToShow);
                            }
                            else
                            {
                                ComposeSurface.ShowAgainWhereItStood(openWindow);

                                // Display would take a reply out of the reading pane into a window of its own.
                                object? main = mainWindow;
                                if (main == null)
                                {
                                    OpenedWindows.Raise(() => ((dynamic)draftToShow).Display());
                                }
                                else
                                {
                                    OpenedWindows.Raise(() => ((dynamic)main).Activate());
                                }
                            }
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                    }

                    // A window the user had open shows the draft, also when it was not brought to the front.
                    displayed |= openWindow != IntPtr.Zero && NativeWindows.IsWindowVisible(openWindow);

                    int imagesDropped = 0;
                    if (countImages)
                    {
                        int imagesAfter = OutlookAI.Core.Text.HtmlBodyComposer.CountInlineImages(
                            TryGetString(() => (string?)((dynamic)fresh!).HTMLBody));

                        // A picture that was meant to go was not lost.
                        imagesDropped = Math.Max(0, imagesBefore - imagesAfter - objects.ShapesRemoved);
                    }

                    ComDraftInfo info = SnapshotDraft(fresh!);
                    IReadOnlyList<ComAttachmentInfo> attachments = SnapshotAttachments(fresh!, out bool attachmentsComplete);
                    return new ComDraftUpdateResult(
                        info,
                        changed,
                        unresolved,
                        attachments,
                        added,
                        removed,
                        failedToAttach,
                        bodyReplaced,
                        wordPlaced,
                        displayed,
                        signatureOverride?.Name,
                        overrideApplied,
                        null,
                        topicPreserved,
                        imagesDropped,
                        signatureOutcome,
                        body == null ? null : objects,
                        windowsNotRead != null,
                        linkedPictures,
                        attachmentsComplete);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = mayBeChanged ? DescribeComFailure(ex) : RevisionFailure(saveStarted: false, DescribeComFailure(ex));
                    return null;
                }
                finally
                {
                    Release(fresh);
                    Release(item);
                    Release(mainWindow);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Replaces all recipients of one kind by these addresses, and leaves the other kinds as they are. Removed from
        /// the last to the first, because <c>Recipients.Remove</c> renumbers the rest. One that does not read or does not
        /// go is passed over here, and found when the saved draft is counted
        /// (<see cref="DraftExpectation.RecipientsReplaced"/>).
        /// </summary>
        private static void ReplaceRecipients(dynamic mail, int type, IReadOnlyList<string> addresses, ICollection<string> unresolved)
        {
            object? recipients = null;
            try
            {
                recipients = mail.Recipients;
                dynamic collection = (dynamic)recipients!;
                int count = collection.Count;
                List<int> doomed = new List<int>();
                for (int i = 1; i <= count; i++)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = collection[i];
                        int recipientType = (int)((dynamic)recipient!).Type;
                        if (recipientType == type)
                        {
                            doomed.Add(i);
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                    finally
                    {
                        Release(recipient);
                    }
                }

                for (int i = doomed.Count - 1; i >= 0; i--)
                {
                    try
                    {
                        collection.Remove(doomed[i]);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }
                }
            }
            finally
            {
                Release(recipients);
            }

            AddRecipients(mail, addresses, type, unresolved);
        }

        /// <summary>
        /// Adds the files of a plan first and then removes. A file is not removed when Outlook refused the new one of
        /// that name, so that a failed replacement leaves the old file.
        /// </summary>
        internal static (List<string> Added, List<string> Failed, List<string> Removed) ApplyAttachments(
            object draft, DraftAttachmentWork plan)
        {
            (List<string> added, List<string> failed) = AddAttachmentsToDraft(draft, plan.PathsToAdd);
            List<string> removed = RemoveAttachments(
                draft, plan.Removals.Where(r => !failed.Contains(r.FileName, StringComparer.OrdinalIgnoreCase)).ToList());
            return (added, failed, removed);
        }

        /// <summary>
        /// Attaches these files and returns the names that were attached and those that were not.
        /// <c>DraftAttachments.Validate</c> has checked the paths already. The caller has to report a file that was not
        /// attached, because nobody would notice that it is missing from the draft.
        /// <para>
        /// After a file that Outlook refused, no other of the same name is tried. By its name alone nobody could tell which
        /// of the two is on the draft, and a repeat of an interrupted update goes by the number of each name
        /// (<see cref="DraftAttachmentPlan"/>): it counts on the first ones being there.
        /// </para>
        /// </summary>
        private static (List<string> Added, List<string> Failed) AddAttachmentsToDraft(dynamic mail, IReadOnlyList<string>? paths)
        {
            List<string> added = new List<string>();
            List<string> failed = new List<string>();
            if (paths == null || paths.Count == 0)
            {
                return (added, failed);
            }

            object? attachments = null;
            try
            {
                attachments = mail.Attachments;
                dynamic collection = (dynamic)attachments!;
                foreach (string path in paths)
                {
                    if (failed.Contains(Path.GetFileName(path), StringComparer.OrdinalIgnoreCase))
                    {
                        failed.Add(Path.GetFileName(path));
                        continue;
                    }

                    object? attachment = null;
                    try
                    {
                        attachment = collection.Add(path);
                        added.Add(Path.GetFileName(path));
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // What is left after that check is a file over the 20 MB that an internet account takes. The
                        // draft exists by now, so this goes on and names the file, where an error would say that
                        // nothing happened.
                        failed.Add(Path.GetFileName(path));
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }
            finally
            {
                Release(attachments);
            }

            return (added, failed);
        }

        /// <summary>
        /// The file names of a draft's attachments in their order; null when Outlook does not give the list. A name
        /// that does not read stays as an empty one, because the plan goes by position, and a shorter list would make
        /// it remove the wrong file.
        /// </summary>
        internal static IReadOnlyList<string>? AttachmentFileNames(object mail)
        {
            List<string> names = new List<string>();
            object? attachments = null;
            try
            {
                attachments = ((dynamic)mail).Attachments;
                dynamic collection = (dynamic)attachments!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[i];
                        names.Add(TryGetString(() => (string?)((dynamic)attachment!).FileName) ?? string.Empty);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        names.Add(string.Empty);
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return null;
            }
            finally
            {
                Release(attachments);
            }

            return names;
        }

        /// <summary>
        /// Removes the attachments at the places the plan gives, and returns their names. From the last to the first,
        /// because <c>Attachments.Delete</c> renumbers the rest. The places were read before anything was added, and a file
        /// that is added comes after them, so no new file can go in the place of an old one. An attachment whose name does
        /// not read, or is another by now, stays.
        /// </summary>
        private static List<string> RemoveAttachments(dynamic mail, IReadOnlyList<DraftAttachmentRemoval> removals)
        {
            List<string> removed = new List<string>();
            if (removals.Count == 0)
            {
                return removed;
            }

            object? attachments = null;
            try
            {
                attachments = mail.Attachments;
                dynamic collection = (dynamic)attachments!;
                foreach ((int position, string name) in removals
                    .SelectMany(r => r.Positions.Select(p => (Position: p, r.FileName)))
                    .OrderByDescending(r => r.Position))
                {
                    object? attachment = null;
                    try
                    {
                        attachment = collection[position];
                        string? fileName = TryGetString(() => (string?)((dynamic)attachment!).FileName);
                        if (string.Equals(fileName, name, StringComparison.OrdinalIgnoreCase))
                        {
                            ((dynamic)attachment!).Delete();
                            removed.Add(fileName!);
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // The answer names it, because the draft still has it (UpdateDraftOutcome.AttachmentsKept).
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }
            finally
            {
                Release(attachments);
            }

            removed.Reverse();
            return removed;
        }

        /// <summary>
        /// For discard_draft, the only code that deletes a mail: moves an unsent draft to Deleted Items, as the Delete
        /// key in Outlook does. Nothing is destroyed: <c>PermanentlyDelete</c> is never called and Deleted Items never
        /// emptied. The caller has checked that this server made or changed the draft (<c>ServerDraftRegistry</c>).
        /// This checks again that it is a mail, unsent and in a Drafts folder. The result has the draft's new EntryID
        /// when it was found, so that the discard can be undone.
        /// </summary>
        public ComDraftDiscardResult? TryDiscardDraft(
            string entryIdHex,
            string? storeId,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComDraftDiscardResult? result = _runner.Run<ComDraftDiscardResult?>(() =>
            {
                dynamic ns = _namespace!;
                object? item = null;
                object? inWindow = null;
                object? parent = null;
                object? parentStore = null;

                // Becomes true just before the delete. A failure before it can then say that the draft was not deleted.
                bool deleteStarted = false;
                try
                {
                    capturedError = OpenMailItem(entryIdHex, storeId, out item) ?? CheckEditableDraft(item!, (object)ns);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    // The user is writing in it. What they typed since the last save would be lost, because Deleted
                    // Items gets the saved draft. So it stays as well when nobody knows whether they have it open.
                    inWindow = MailInItsWindow(item!, out IntPtr window, out object? mainWindow, out string? windowsNotRead);
                    Release(mainWindow);
                    capturedError = windowsNotRead != null ? ComErrorTokens.With(ComErrorTokens.WindowsNotRead, windowsNotRead)
                        : inWindow != null && OpenDraftWindow.HoldsUnsaved(item!, inWindow) ? ComErrorTokens.OpenWithUnsavedChanges
                        : mainWindow != null ? ComErrorTokens.OpenInReadingPane
                        : null;
                    if (capturedError != null)
                    {
                        return null;
                    }

                    ComDraftInfo info = SnapshotDraft(item!);
                    string? searchKey = TryGetPropertyBinaryHex(item!, SearchKeySchema);

                    // Read before the delete: after it, the draft's folder is Deleted Items.
                    string? deletedItemsName = null;
                    string? deletedItemsEntryId = null;
                    bool exchangeStore = true; // when it does not read, it counts as Exchange
                    parent = ((dynamic)item!).Parent;
                    if (parent != null)
                    {
                        parentStore = ((dynamic)parent!).Store;
                        if (parentStore != null)
                        {
                            try
                            {
                                exchangeStore = SpecialFolders.IsExchangeStore((int)((dynamic)parentStore!).ExchangeStoreType);
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                            }

                            object? deleted = null;
                            try
                            {
                                // A POP3, IMAP or data-file store without Deleted Items gets it here. That is meant:
                                // the draft goes into it.
                                deleted = ((dynamic)parentStore!).GetDefaultFolder(SpecialFolders.OlFolderDeletedItems);
                                if (deleted != null)
                                {
                                    deletedItemsName = TryGetString(() => (string?)((dynamic)deleted!).Name);
                                    deletedItemsEntryId = TryGetString(() => (string?)((dynamic)deleted!).EntryID);
                                }
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                                // The draft is deleted all the same. Only its new EntryID stays unknown.
                            }
                            finally
                            {
                                Release(deleted);
                            }
                        }
                    }

                    // A copy of the draft that lies there already cannot be told from the draft once that is there too.
                    string? itsStoreId = info.StoreId ?? storeId;
                    bool canBeTold = deletedItemsEntryId != null
                        && TryFindInDeletedItems(deletedItemsEntryId, itsStoreId, info.Subject, searchKey, info.EntryId, out string? copy)
                        && copy == null;

                    // Delete, and never PermanentlyDelete. The mail of the draft's own window is the one to delete, so
                    // that no window stays open with a draft that is gone.
                    object toDelete = inWindow ?? item!;
                    deleteStarted = true;
                    ((dynamic)toDelete).Delete();

                    string? newEntryId = deletedItemsEntryId == null
                        ? null
                        : TryFindDiscardedCopy(deletedItemsEntryId, itsStoreId, info.Subject, searchKey, info.EntryId, exchangeStore, canBeTold);
                    if (inWindow != null && NativeWindows.IsWindowVisible(window))
                    {
                        CloseDiscarding(inWindow);
                    }

                    return new ComDraftDiscardResult(
                        info.EntryId,
                        newEntryId,
                        info.StoreDisplayName,
                        info.ParentFolderName,
                        deletedItemsName,
                        info.Subject,
                        info.ParentFolderEntryId);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(deleteStarted, ex);
                    return null;
                }
                finally
                {
                    Release(parentStore);
                    Release(parent);
                    Release(inWindow);
                    Release(item);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Closes the window of a draft that was discarded and that held nothing unsaved. One that does not close stays
        /// open.
        /// </summary>
        private static void CloseDiscarding(object mail)
        {
            try
            {
                ((dynamic)mail).Close(1); // olDiscard
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }
        }

        /// <summary>
        /// Why update_draft and discard_draft may not touch this mail, or null: it was sent, or it is not in a Drafts
        /// folder.
        /// </summary>
        private static string? CheckEditableDraft(object itemObject, object session)
        {
            bool isSent = true; // one that does not read counts as sent
            try
            {
                isSent = (bool)((dynamic)itemObject).Sent;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            if (isSent)
            {
                return "AlreadySent";
            }

            return CheckInDraftsFolder(itemObject, session);
        }

        /// <summary>
        /// Null when the item is in its store's Drafts folder or below it, and otherwise why not. Folders are compared
        /// by EntryID, because the name depends on the language, and Drafts is looked up without making it
        /// (<see cref="SpecialFolderGuards.DraftsFolderRefusal"/>). A folder that does not read has an error of its
        /// own, which does not claim that the item is somewhere else.
        /// </summary>
        private static string? CheckInDraftsFolder(object itemObject, object session)
        {
            return AskOfItemFolder<string?>(
                itemObject, session, (store, isOrIsUnder) => SpecialFolderGuards.DraftsFolderRefusal(store, isOrIsUnder),
                noFolder: SpecialFolderGuards.ItemFolderUnreadable, unreadable: SpecialFolderGuards.DraftsFolderUnreadable);
        }

        /// <summary>
        /// Whether the item is in its store's Deleted Items or below it
        /// (<see cref="SpecialFolderGuards.IsInDeletedItems"/>).
        /// </summary>
        private static bool IsInDeletedItems(object itemObject, object session)
        {
            return AskOfItemFolder(itemObject, session, SpecialFolderGuards.IsInDeletedItems, noFolder: false, unreadable: false);
        }

        /// <summary>
        /// Asks <paramref name="question"/> of the store an item is in. The question also gets a function that says
        /// whether the item's folder or one above it has a given EntryID, or null when that did not read.
        /// </summary>
        /// <param name="noFolder">The answer when the item has no folder.</param>
        /// <param name="unreadable">The answer when its folder or store did not read.</param>
        private static T AskOfItemFolder<T>(
            object itemObject, object session, Func<ISpecialFolderStore, Func<string, bool?>, T> question, T noFolder, T unreadable)
        {
            object? folder = null;
            object? store = null;
            try
            {
                folder = ((dynamic)itemObject).Parent;
                if (folder == null)
                {
                    return noFolder;
                }

                store = ((dynamic)folder!).Store;
                if (store == null)
                {
                    return unreadable;
                }

                object storeObject = store;
                object itemFolder = folder;
                string? storeId = TryGetString(() => (string?)((dynamic)storeObject).StoreID);
                ComSpecialFolderStore special = new ComSpecialFolderStore(storeObject, session, storeId);
                return question(special, entryId => SpecialFolderGuards.IsOrIsUnder(special, itemFolder, null, entryId));
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return unreadable;
            }
            finally
            {
                Release(store);
                Release(folder);
            }
        }

        /// <summary>
        /// Returns <paramref name="entryId"/> when it still opens an item, and that item is in the folder
        /// <paramref name="folderEntryId"/>; otherwise null. A data file leaves a mail its EntryID when it goes to
        /// Deleted Items.
        /// </summary>
        private string? TryKeptEntryIdInFolder(string entryId, string? storeId, string folderEntryId)
        {
            object? item = null;
            object? parent = null;
            try
            {
                item = OpenItem(entryId, storeId);
                parent = ((dynamic)item).Parent;
                string? parentId = parent == null ? null : TryGetString(() => (string?)((dynamic)parent).EntryID);
                return SameId(parentId, folderEntryId) ? entryId : null;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(parent);
                Release(item);
            }
        }

        /// <summary>
        /// How many of the newest items in Deleted Items are searched for a draft just discarded. Its new EntryID only
        /// makes undoing easier, and that folder can hold tens of thousands of items.
        /// </summary>
        private const int DiscardRelocateScanCap = 40;

        /// <summary>PR_SEARCH_KEY: a mail keeps it when it is moved, and a copy of the mail has the same; no other mail has.</summary>
        private const string SearchKeySchema = "http://schemas.microsoft.com/mapi/proptag/0x300B0102";

        /// <summary>
        /// Looks in Deleted Items for the draft that was just discarded and returns its EntryID there: a new one on
        /// Exchange, the same one in a data file. Null when it is not found or not surely the one; nothing depends on it.
        /// </summary>
        /// <param name="canBeTold">Whether Deleted Items was seen to hold no copy of the draft before it went there.</param>
        private string? TryFindDiscardedCopy(
            string deletedItemsEntryId, string? storeId, string? subject, string? searchKey, string oldEntryId, bool exchangeStore, bool canBeTold)
        {
            // A data file keeps the EntryID, so one look is enough, and the search below, which passes over the old id,
            // could find another draft of the same subject. Exchange gives a new id, and the old one can still open for
            // a moment, so there only the search is used.
            if (!exchangeStore)
            {
                string? kept = TryKeptEntryIdInFolder(oldEntryId, storeId, deletedItemsEntryId);
                if (kept != null)
                {
                    return kept;
                }
            }

            return canBeTold && TryFindInDeletedItems(deletedItemsEntryId, storeId, subject, searchKey, oldEntryId, out string? found) ? found : null;
        }

        /// <summary>
        /// Looks among the newest mails of Deleted Items for one that is this draft or a copy of it
        /// (<see cref="FindSameMail"/>); false when they could not be looked through.
        /// </summary>
        private bool TryFindInDeletedItems(
            string deletedItemsEntryId, string? storeId, string? subject, string? searchKey, string oldEntryId, out string? found)
        {
            found = null;
            object? folder = null;
            object? items = null;
            try
            {
                dynamic ns = _namespace!;
                folder = storeId != null ? ns.GetFolderFromID(deletedItemsEntryId, storeId) : ns.GetFolderFromID(deletedItemsEntryId);
                items = ((dynamic)folder!).Items;
                found = FindSameMail(items!, subject, searchKey, oldEntryId);
                return true;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return false;
            }
            finally
            {
                Release(items);
                Release(folder);
            }
        }

        /// <summary>
        /// The EntryID of the draft among the newest of <paramref name="items"/>: the mail with its subject and its
        /// <paramref name="searchKey"/>, under another id. The subject alone is not enough, because two drafts can have
        /// the same one, and an undo would bring back the wrong one. So null when the key did not read. Internal for the
        /// tests.
        /// </summary>
        internal static string? FindSameMail(object items, string? subject, string? searchKey, string oldEntryId)
        {
            dynamic collection = items;
            try
            {
                collection.Sort("[LastModificationTime]", true);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            int count = collection.Count;
            for (int i = 1; i <= Math.Min(count, DiscardRelocateScanCap); i++)
            {
                object? candidate = null;
                try
                {
                    candidate = collection[i];
                    if (!IsMailItem(candidate!))
                    {
                        continue;
                    }

                    string? candidateSubject = TryGetString(() => (string?)((dynamic)candidate!).Subject);
                    if (!string.Equals(candidateSubject ?? string.Empty, subject ?? string.Empty, StringComparison.Ordinal))
                    {
                        continue;
                    }

                    string? candidateId = TryGetString(() => (string?)((dynamic)candidate!).EntryID);
                    if (candidateId != null
                        && !string.Equals(candidateId, oldEntryId, StringComparison.OrdinalIgnoreCase)
                        && searchKey != null
                        && string.Equals(TryGetPropertyBinaryHex(candidate!, SearchKeySchema), searchKey, StringComparison.Ordinal))
                    {
                        return candidateId;
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
                finally
                {
                    Release(candidate);
                }
            }

            return null;
        }
    }
}
