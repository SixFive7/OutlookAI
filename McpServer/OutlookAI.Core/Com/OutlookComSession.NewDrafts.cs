// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Making a draft: a new mail, a reply or a forward, with its account, its signature, its recipients and its files.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// For new_draft: makes a mail in the Drafts folder of the sending account, with the account set first, the
        /// signature Outlook or the caller chose, and the text above it. Saved, and shown to the user with
        /// <paramref name="display"/>.
        /// <para>
        /// The mail is added to that Drafts folder because <c>CreateItem</c> would save it in the Drafts of the default
        /// store.
        /// </para>
        /// </summary>
        /// <param name="savedDraftEntryId">
        /// The draft that was saved, also when this returns null after a failure. The caller needs it to discard the
        /// draft.
        /// </param>
        public ComDraftCreateResult? TryCreateNewDraft(
            string accountSmtpAddress,
            IReadOnlyList<string> toRecipients,
            string subject,
            ComDraftBody body,
            bool display,
            ComSignatureOverride? signatureOverride,
            ComDraftOptions? options,
            out string? savedDraftEntryId,
            out string? error)
        {
            EnsureNotDisposed();
            savedDraftEntryId = null;
            if (string.IsNullOrWhiteSpace(accountSmtpAddress))
            {
                throw new ArgumentException("Account SMTP address must not be blank.", nameof(accountSmtpAddress));
            }

            if (toRecipients == null)
            {
                throw new ArgumentNullException(nameof(toRecipients));
            }

            if (subject == null)
            {
                throw new ArgumentNullException(nameof(subject));
            }

            if (body == null)
            {
                throw new ArgumentNullException(nameof(body));
            }

            string? capturedError = null;
            string? capturedSavedEntryId = null;
            ComDraftCreateResult? result = _runner.Run<ComDraftCreateResult?>(() =>
            {
                // Without a pin, closing the draft's inspector can end an Outlook that has no window.
                EnsureComposeSurfacePin();
                object? account = null;
                object? deliveryStore = null;
                object? draftsFolder = null;
                object? items = null;
                object? mail = null;

                // Becomes true just before the first step that can save a draft. A failure before it can then say that
                // no draft exists.
                bool draftMayExist = false;
                try
                {
                    account = FindAccountBySmtp(accountSmtpAddress);
                    if (account == null)
                    {
                        capturedError = "AccountNotFound";
                        return null;
                    }

                    // Read now, for when the sending account does not read back from the saved draft (SnapshotDraft).
                    string? pinnedAccountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);

                    try
                    {
                        deliveryStore = ((dynamic)account).DeliveryStore;
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }

                    if (deliveryStore == null)
                    {
                        capturedError = "AccountHasNoDeliveryStore";
                        return null;
                    }

                    // Read now as well: shortly after Outlook started, the store of a saved draft can fail to read.
                    string? deliveryStoreName = TryGetString(() => (string?)((dynamic)deliveryStore!).DisplayName);
                    string? deliveryStoreId = TryGetString(() => (string?)((dynamic)deliveryStore!).StoreID);

                    // A POP3, IMAP or data-file store without a Drafts folder gets one here. That is meant: the draft
                    // goes into it.
                    try
                    {
                        draftsFolder = ((dynamic)deliveryStore).GetDefaultFolder(SpecialFolders.OlFolderDrafts);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        // Nothing was saved yet, so no draft exists.
                        capturedError = ComErrorTokens.With(ComErrorTokens.DraftsFolderUnavailable, DescribeComFailure(ex));
                        return null;
                    }

                    if (draftsFolder == null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.DraftsFolderUnavailable, "no folder returned");
                        return null;
                    }

                    // Read now, for when the folder does not read back from the saved draft (SnapshotDraft).
                    string? draftsFolderName = TryGetString(() => (string?)((dynamic)draftsFolder!).Name);
                    string? draftsFolderEntryId = TryGetString(() => (string?)((dynamic)draftsFolder!).EntryID);

                    items = ((dynamic)draftsFolder!).Items;
                    mail = ((dynamic)items!).Add(0); // olMailItem
                    dynamic draft = mail!;

                    // Before anything else touches the mail. Without it Outlook uses the default account without saying
                    // so, and a string does not work here.
                    SetSendUsingAccount(mail!, account);

                    // Decided before the compose, so that a refusal leaves no draft.
                    AddIn.SignatureDecision signature = DecideSignature(signatureOverride, account, mail!, replyOrForward: false);
                    if (signature.Refusal != null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.SignatureRefused, signature.Refusal);
                        return null;
                    }

                    // The compose saves the draft first and then opens it again.
                    draftMayExist = true;
                    ComposeOutcome composed =
                        ComposeReopened(ref mail, deliveryStoreId, body, signature, justDerived: false, ref capturedSavedEntryId, out DraftBefore before);
                    draft = mail!;
                    draft.Subject = subject;
                    List<string> unresolved = AddressDraft(mail!, toRecipients, options);
                    List<string> refusedFiles = AttachAndSave(mail!, options, ref capturedSavedEntryId);
                    return FinishDraft(
                        ref mail,
                        ref capturedSavedEntryId,
                        body,
                        toRecipients,
                        options,
                        composed,
                        before,
                        expectedSubject: subject,
                        quotedMail: null,
                        topicPreserved: null,
                        new DraftHome(deliveryStoreName, deliveryStoreId, pinnedAccountSmtp, draftsFolder, draftsFolderName, draftsFolderEntryId),
                        accountResolved: true,
                        unresolved,
                        refusedFiles,
                        display,
                        out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DraftFailure(draftMayExist, ex);
                    return null;
                }
                finally
                {
                    Release(mail);
                    Release(items);
                    Release(draftsFolder);
                    Release(deliveryStore);
                    Release(account);
                }
            });

            savedDraftEntryId = capturedSavedEntryId;
            error = capturedError;
            return result;
        }

        /// <summary>
        /// For reply_draft, replyall_draft and forward_draft: lets Outlook make the draft with <c>Reply()</c>,
        /// <c>ReplyAll()</c> or <c>Forward()</c>, which is what keeps it in the thread and quotes the mail. The account
        /// that delivers into the mailbox of the source mail is set before the signature goes in. The text goes above
        /// the quoted mail, and the draft is saved in the Drafts folder of that mailbox. Shown to the user with
        /// <paramref name="display"/>.
        /// </summary>
        /// <param name="savedDraftEntryId">
        /// The draft that was saved, also when this returns null after a failure. The caller needs it to discard the
        /// draft.
        /// </param>
        public ComDraftCreateResult? TryCreateDerivedDraft(
            string sourceEntryIdHex,
            string? sourceStoreId,
            ComDerivedDraftKind kind,
            IReadOnlyList<string> toRecipients,
            ComDraftBody body,
            bool display,
            ComSignatureOverride? signatureOverride,
            ComDraftOptions? options,
            out string? savedDraftEntryId,
            out string? error)
        {
            EnsureNotDisposed();
            savedDraftEntryId = null;
            if (string.IsNullOrWhiteSpace(sourceEntryIdHex))
            {
                throw new ArgumentException("Source EntryID must not be blank.", nameof(sourceEntryIdHex));
            }

            if (toRecipients == null)
            {
                throw new ArgumentNullException(nameof(toRecipients));
            }

            if (body == null)
            {
                throw new ArgumentNullException(nameof(body));
            }

            string? capturedError = null;
            string? capturedSavedEntryId = null;
            string? replyToAdvice = null;
            ComDraftCreateResult? result = _runner.Run<ComDraftCreateResult?>(() =>
            {
                // Without a pin, closing the draft's inspector can end an Outlook that has no window.
                EnsureComposeSurfacePin();
                object? source = null;
                object? sourceParent = null;
                object? sourceStore = null;
                object? account = null;
                object? draftsFolder = null;
                object? mail = null;

                // Becomes true just before the first step that can save a draft, as in TryCreateNewDraft.
                bool draftMayExist = false;
                try
                {
                    // Only a mail that does not open is ItemNotFound, because the caller then tries the other stores
                    // (MailService.CreateDerived). After any later failure, another try would repeat what was already
                    // done.
                    capturedError = OpenMailItem(sourceEntryIdHex, sourceStoreId, out source, anyClass: true);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    // The mailbox of the source mail decides the sending account and the Drafts folder.
                    string? sourceStoreIdActual = null;
                    string? sourceStoreName = null;
                    try
                    {
                        sourceParent = ((dynamic)source!).Parent;
                        if (sourceParent != null)
                        {
                            sourceStore = ((dynamic)sourceParent).Store;
                            if (sourceStore != null)
                            {
                                sourceStoreIdActual = TryGetString(() => (string?)((dynamic)sourceStore!).StoreID);
                                sourceStoreName = TryGetString(() => (string?)((dynamic)sourceStore!).DisplayName);
                            }
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                    }

                    // Outlook makes the reply in the hidden window it keeps. A window that had a picture in it can
                    // crash Outlook.
                    KeptComposeWindow.Renew(_application!);
                    dynamic sourceItem = source!;
                    mail = kind switch
                    {
                        ComDerivedDraftKind.Reply => sourceItem.Reply(),
                        ComDerivedDraftKind.ReplyAll => sourceItem.ReplyAll(),
                        ComDerivedDraftKind.Forward => sourceItem.Forward(),
                        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
                    };
                    dynamic draft = mail!;
                    replyToAdvice = kind == ComDerivedDraftKind.Forward ? null : AnswersElsewhere.Advice(source!, ReadFrom(source!, out _).Address);

                    // Outlook made the mail with the account the other one came in on. That one stays when it delivers
                    // into this mailbox. A shared mailbox has no account that does. Outlook then chooses the account,
                    // and the answer says so.
                    bool accountResolved = false;
                    string? pinnedAccountSmtp = null;
                    if (sourceStoreIdActual != null || sourceStoreName != null)
                    {
                        account = FindSendingAccount(mail!, sourceStoreIdActual, sourceStoreName, out _, out _, out _);
                        if (account != null)
                        {
                            SetSendUsingAccount(mail!, account);
                            accountResolved = true;

                            // Read now, for when the sending account does not read back from the saved draft
                            // (SnapshotDraft).
                            pinnedAccountSmtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                        }
                    }

                    // Decided before the compose, so that a refusal leaves no draft. In a shared mailbox it goes by the
                    // account that Outlook chose.
                    AddIn.SignatureDecision signature = DecideSignature(signatureOverride, account, mail!, replyOrForward: true);
                    if (signature.Refusal != null)
                    {
                        capturedError = ComErrorTokens.With(ComErrorTokens.SignatureRefused, signature.Refusal);
                        return null;
                    }

                    // The compose saves the draft.
                    draftMayExist = true;
                    ComposeOutcome composed =
                        ComposeReopened(ref mail, null, body, signature, justDerived: true, ref capturedSavedEntryId, out DraftBefore before);
                    draft = mail!;

                    // Reply and ReplyAll fill in the To themselves. A Cc is added to those that ReplyAll put there.
                    IReadOnlyList<string> askedTo = kind == ComDerivedDraftKind.Forward ? toRecipients : Array.Empty<string>();
                    List<string> unresolved = AddressDraft(mail!, askedTo, options);

                    // A new subject would take the draft out of its thread. MailTitle puts the topic of the source mail
                    // and the draft's own place in the thread back before the draft is saved.
                    bool? topicPreserved = null;
                    string? subjectOverride = string.IsNullOrWhiteSpace(options?.SubjectOverride) ? null : options!.SubjectOverride;
                    if (subjectOverride != null)
                    {
                        string? sourceTopic = TryGetString(() => (string?)sourceItem.ConversationTopic)
                            ?? TryGetPropertyString(sourceItem, MailTitle.ConversationTopicProperty);
                        string? childIndex = TryGetString(() => (string?)draft.ConversationIndex);
                        topicPreserved = MailTitle.Set((object)draft, subjectOverride, sourceTopic, childIndex, answers: true);
                    }

                    List<string> refusedFiles = AttachAndSave(mail!, options, ref capturedSavedEntryId);

                    string? draftsFolderName = null;
                    string? draftsFolderEntryId = null;
                    if (sourceStore != null)
                    {
                        // A POP3, IMAP or data-file store without a Drafts folder gets one here, as in
                        // TryCreateNewDraft.
                        try
                        {
                            draftsFolder = ((dynamic)sourceStore).GetDefaultFolder(SpecialFolders.OlFolderDrafts);
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            // Some shared mailboxes have no Drafts folder. The draft then stays where Outlook saved it.
                        }
                    }

                    if (draftsFolder != null)
                    {
                        // Read now, for when the folder does not read back from the saved draft (SnapshotDraft).
                        draftsFolderName = TryGetString(() => (string?)((dynamic)draftsFolder).Name);
                        draftsFolderEntryId = TryGetString(() => (string?)((dynamic)draftsFolder).EntryID);
                    }

                    return FinishDraft(
                        ref mail,
                        ref capturedSavedEntryId,
                        body,
                        askedTo,
                        options,
                        composed,
                        before,
                        expectedSubject: subjectOverride ?? before.Subject,
                        quotedMail: before.Everything,
                        topicPreserved,
                        new DraftHome(sourceStoreName, sourceStoreIdActual, pinnedAccountSmtp, draftsFolder, draftsFolderName, draftsFolderEntryId),
                        accountResolved,
                        unresolved,
                        refusedFiles,
                        display,
                        out capturedError);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DraftFailure(draftMayExist, ex);
                    return null;
                }
                finally
                {
                    Release(mail);
                    Release(draftsFolder);
                    Release(account);
                    Release(sourceStore);
                    Release(sourceParent);
                    Release(source);
                }
            });

            if (result != null)
            {
                result.ReplyToAdvice = replyToAdvice;
            }

            savedDraftEntryId = capturedSavedEntryId;
            error = capturedError;
            return result;
        }

        /// <summary>What <see cref="ComposeReopened"/> put in a draft.</summary>
        /// <param name="SignatureName">The signature that was decided on, or null.</param>
        /// <param name="SignatureInjected">
        /// Whether the account's default signature went in, by OutlookAI or by Outlook itself when the inspector opened.
        /// </param>
        /// <param name="OverrideApplied">Whether the signature that was decided on went in.</param>
        /// <param name="OverrideError">Why Word's editor did not take the text, or null.</param>
        /// <param name="WordPlaced">Whether the text went in through Word's editor; otherwise it is in the HTML.</param>
        /// <param name="SurfacePromoted">Whether a window had to be activated for the editor, because Outlook showed none.</param>
        /// <param name="Signature">Which signature went in, and why.</param>
        private sealed record ComposeOutcome(
            string? SignatureName, bool SignatureInjected, bool OverrideApplied, string? OverrideError, bool WordPlaced,
            bool SurfacePromoted, ComSignatureOutcome Signature);

        /// <summary>
        /// The mailbox a draft is for, as it read while the draft was made. All but the folder itself is for what does
        /// not read back from the saved draft (<see cref="SnapshotDraft"/>).
        /// </summary>
        /// <param name="AccountSmtp">The address of the account that was set on the draft; null when none was.</param>
        /// <param name="DraftsFolder">The mailbox's Drafts folder; null for a mailbox that gives none.</param>
        private sealed record DraftHome(
            string? StoreName, string? StoreId, string? AccountSmtp, object? DraftsFolder, string? FolderName, string? FolderEntryId);

        /// <summary>
        /// Adds the recipients that were asked for to those the draft has, and sets its options. Returns the addresses
        /// that Outlook did not resolve.
        /// </summary>
        private static List<string> AddressDraft(object draft, IReadOnlyList<string> toRecipients, ComDraftOptions? options)
        {
            List<string> unresolved = new List<string>();
            AddRecipients(draft, toRecipients, 1, unresolved);
            AddRecipients(draft, options?.CcRecipients ?? Array.Empty<string>(), 2, unresolved);
            AddRecipients(draft, options?.BccRecipients ?? Array.Empty<string>(), 3, unresolved);
            ApplyDraftOptions(draft, options?.Importance, options?.RequestReadReceipt);
            return unresolved;
        }

        /// <summary>
        /// Attaches the files that were asked for and saves the draft. Returns the names of the files that Outlook
        /// refused, which <see cref="ReadBack"/> then names.
        /// <para>
        /// Only for after the compose closed its inspector, because adding a file renders the mail anew and the text has
        /// to be saved by then.
        /// </para>
        /// </summary>
        /// <param name="savedEntryId">
        /// Set here, also for when a later step fails: discard_draft only discards a draft whose id the caller
        /// registered, and a failed new_draft would leave one that no tool can remove.
        /// </param>
        private static List<string> AttachAndSave(object draft, ComDraftOptions? options, ref string? savedEntryId)
        {
            (_, List<string> refusedFiles) = AddAttachmentsToDraft(draft, options?.AttachmentPaths);
            ((dynamic)draft).Save();
            savedEntryId = TryGetString(() => (string?)((dynamic)draft).EntryID) ?? savedEntryId;
            return refusedFiles;
        }

        /// <summary>
        /// The end of every draft that is made, new, reply or forward, once its text, its recipients and its files are
        /// saved: moves it to the Drafts folder of its mailbox, reads it back, shows it when asked and answers what it
        /// holds. Returns null with <paramref name="error"/> when the saved draft is not what was asked. Runs on the
        /// STA thread.
        /// </summary>
        /// <param name="mail">The saved draft. Another object of the same draft after this, also when this throws.</param>
        /// <param name="savedEntryId">The draft's EntryID, and its new one after a move.</param>
        /// <param name="askedTo">The To recipients that were asked for; none for a reply, which has its own.</param>
        /// <param name="before">The draft before its text was written, with the recipients Outlook gave it.</param>
        /// <param name="expectedSubject">The subject the saved draft has to have.</param>
        /// <param name="quotedMail">The text of the mail a reply or forward quotes, which has to be there too; null for a new draft.</param>
        /// <param name="topicPreserved">Whether a reply or forward with another subject stayed in its thread; null without another subject.</param>
        /// <param name="accountResolved">Whether an account that delivers into the mailbox was set on the draft.</param>
        private ComDraftCreateResult? FinishDraft(
            ref object? mail,
            ref string? savedEntryId,
            ComDraftBody body,
            IReadOnlyList<string> askedTo,
            ComDraftOptions? options,
            ComposeOutcome composed,
            DraftBefore before,
            string? expectedSubject,
            string? quotedMail,
            bool? topicPreserved,
            DraftHome home,
            bool accountResolved,
            List<string> unresolved,
            List<string> refusedFiles,
            bool display,
            out string? error)
        {
            bool moved = false;
            string? initialFolder = null;
            bool inDraftsFolder = false;
            if (home.DraftsFolder != null)
            {
                mail = RelocateToFolderIfNeeded(mail!, home.DraftsFolder, out moved, out initialFolder, out inDraftsFolder);
                if (moved)
                {
                    // A move gives the draft a new EntryID.
                    object movedDraft = mail;
                    savedEntryId = TryGetString(() => (string?)((dynamic)movedDraft).EntryID) ?? savedEntryId;
                }
            }

            IReadOnlyList<string> paths = options?.AttachmentPaths ?? Array.Empty<string>();

            // Read the draft back before anybody sees it. One that is not what was asked is an error.
            error = ReadBack(ref mail, savedEntryId, TryGetItemStoreId(mail!) ?? home.StoreId, new DraftExpectation
            {
                Text = CharactersOf(body),
                Signature = composed.WordPlaced && (composed.SignatureInjected || composed.OverrideApplied),
                Quote = quotedMail,
                Subject = expectedSubject,
                Recipients = before.CountsWith(askedTo.Count, options?.CcRecipients?.Count ?? 0, options?.BccRecipients?.Count ?? 0),
                Attachments = paths.Count,

                // The files of the mail a forward passes on are on it too.
                Files = DraftBefore.FilesIn(before.Attachments ?? Array.Empty<string>()) + DraftBefore.FilesIn(paths.Select(p => Path.GetFileName(p))),
                RefusedFiles = refusedFiles,
                Importance = options?.Importance,
                ReadReceipt = options?.RequestReadReceipt,
            }, out int linkedPictures);
            if (error != null)
            {
                return null;
            }

            bool displayed = display && ShowDraft(mail!);
            string? folderName = inDraftsFolder ? home.FolderName : null;
            string? folderEntryId = inDraftsFolder ? home.FolderEntryId : null;
            ComDraftInfo info = SnapshotDraft(mail!, home.StoreName, home.StoreId, folderName, folderEntryId, home.AccountSmtp);
            info = ResnapshotIfRecipientsEmpty(info, home.StoreName, home.StoreId, folderName, folderEntryId, home.AccountSmtp);
            IReadOnlyList<ComAttachmentInfo> attachments = SnapshotAttachments(mail!, out bool attachmentsComplete);
            return new ComDraftCreateResult(
                info,
                accountResolved,
                composed.SignatureInjected,
                moved,
                initialFolder,
                displayed,
                composed.SignatureName,
                composed.OverrideApplied,
                composed.OverrideError,
                composed.WordPlaced,
                unresolved,
                topicPreserved,
                attachments,
                composeSurfacePromoted: composed.SurfacePromoted,
                composeSurfaceError: composed.WordPlaced ? null : composed.OverrideError ?? ComErrorTokens.NoWordEditor,
                signatureOutcome: composed.Signature,
                linkedPictures: linkedPictures,
                attachmentsComplete: attachmentsComplete);
        }

        /// <summary>
        /// Opens a saved draft in a window for the user, and returns whether a window came up. That Outlook did not open
        /// one is no failure of the call, because the draft is there. Runs on the STA thread. Internal for the tests.
        /// </summary>
        internal static bool ShowDraft(object draft)
        {
            try
            {
                return OpenedWindows.Open(() => ((dynamic)draft).Display());
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return false;
            }
        }

        /// <summary>
        /// The error of a draft tool that failed somewhere. Before anything could be saved it is
        /// <see cref="ComErrorTokens.DraftNotStarted"/>, so that the caller can say that no draft exists. Internal for
        /// the tests.
        /// </summary>
        internal static string DraftFailure(bool draftMayExist, Exception failure)
        {
            return draftMayExist
                ? DescribeComFailure(failure)
                : ComErrorTokens.With(ComErrorTokens.DraftNotStarted, DescribeComFailure(failure));
        }

        /// <summary>
        /// Writes the text and the signature in a draft that <c>Items.Add</c>, <c>Reply</c>, <c>ReplyAll</c> or
        /// <c>Forward</c> has just returned. It saves that object, opens the draft again by its EntryID, which replaces
        /// <paramref name="mail"/>, and writes there as update_draft does (<see cref="ReviseHeldDocument"/>). Without
        /// Word's editor the text goes into the HTML of the same draft.
        /// <para>
        /// Never open an inspector on the object that one of those four returned. Closing it can crash Outlook: an
        /// access violation in <c>OLMAPI32.DLL</c>, in about one of 40 new drafts, however the inspector was used and
        /// closed. It did not happen in 1,600 drafts that were opened again first.
        /// <c>T1/ComposeOnReopenedDraftTests</c> holds this.
        /// </para>
        /// <para>
        /// <paramref name="savedEntryId"/> is set from the first save on, also when this throws.
        /// </para>
        /// </summary>
        private ComposeOutcome ComposeReopened(
            ref object? mail,
            string? storeId,
            ComDraftBody body,
            AddIn.SignatureDecision signature,
            bool justDerived,
            ref string? savedEntryId,
            out DraftBefore before)
        {
            dynamic created = mail!;
            created.Save();
            string? entryId = TryGetString(() => (string?)created.EntryID);

            // From here on there is a draft in the mailbox. The caller has to be able to name it, whatever fails below.
            savedEntryId = entryId;
            string? reopenStoreId = storeId ?? TryGetItemStoreId(mail!);
            object? reopened = null;
            if (entryId != null)
            {
                try
                {
                    reopened = OpenItem(entryId, reopenStoreId);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    reopened = null;
                }
            }

            if (reopened == null)
            {
                // The draft did not open again. The text goes into the HTML of the object held here, and no inspector
                // is opened on it.
                before = DraftBefore.Read(mail!);
                ComposeByHtmlSplice(created, body);
                return new ComposeOutcome(
                    signature.Name, SignatureInjected: false, OverrideApplied: false, OverrideError: "DraftNotReopenable",
                    WordPlaced: false, SurfacePromoted: false, ComSignatureOutcome.From(signature, null));
            }

            Release(mail);
            mail = reopened;
            LoadWordUnseen(ref mail, entryId!, reopenStoreId);
            dynamic draft = mail!;
            before = DraftBefore.Read(mail!);

            // Outlook puts in the account's default signature only in an inspector on the object it returned itself,
            // which is never opened here. So OutlookAI puts it in, from the files and settings that Outlook reads, and
            // leaves it out when Outlook did it after all (ReviseHeldDocument).
            ComSignatureOverride? toInsert = signature.FilePath != null
                ? new ComSignatureOverride(signature.Name!, signature.FilePath)
                : null;
            WrittenDraft written = ReviseHeldDocument(
                mail!,
                new DraftToWrite
                {
                    Body = body,
                    Signature = toInsert,
                    SignatureIsAccountDefault = signature.IsDefault,
                    RemoveSignature = signature.RemoveExisting,
                    JustDerived = justDerived,
                });
            bool placed = written.Error == null;
            if (!placed)
            {
                // Without the editor the text is still not lost. The draft is as it was saved, without a signature, and
                // the answer says so.
                ComposeByHtmlSplice(draft, body);
            }

            // Promoted means that Outlook showed no window and one had to be activated for the editor.
            bool outlookInjected = placed && written.OutlookPutInTheSignature && !signature.RemoveExisting;
            bool applied = placed && toInsert != null;
            return new ComposeOutcome(
                signature.Name, SignatureInjected: outlookInjected || written.AccountDefaultApplied, OverrideApplied: applied,
                OverrideError: written.Error, WordPlaced: placed, SurfacePromoted: placed && written.PromotedWindowless,
                ComSignatureOutcome.From(signature, applied || (outlookInjected && signature.IsDefault) ? signature.Name : null));
        }

        /// <summary>
        /// Puts the text at the top of the draft's HTML, for when Word's editor cannot be had. Needs no inspector.
        /// </summary>
        private static void ComposeByHtmlSplice(dynamic draft, ComDraftBody body)
        {
            string html = TryGetString(() => (string?)draft.HTMLBody) ?? string.Empty;
            string fragment = body.IsHtml
                ? "<div>" + body.Html + "</div>"
                : OutlookAI.Core.Text.HtmlBodyComposer.ToHtmlFragment(body.Text);
            draft.HTMLBody = OutlookAI.Core.Text.HtmlBodyComposer.InsertAtBodyTop(
                html.Length > 0 ? html : null, fragment);
        }

        /// <summary>
        /// Which signature a draft gets, by the account that <paramref name="mail"/> goes out from
        /// (<see cref="SignatureAccountOf"/>) and the profile Outlook runs on. The settings and the signature folder
        /// are read anew each time.
        /// </summary>
        private AddIn.SignatureDecision DecideSignature(ComSignatureOverride? requested, object? delivering, object mail, bool? replyOrForward)
        {
            AddIn.SignatureRequest request = requested == null
                ? AddIn.SignatureRequest.AccountDefault
                : requested.None ? AddIn.SignatureRequest.NoSignature : AddIn.SignatureRequest.Named(requested.Name);
            string? runningProfile = TryGetString(() => (string?)((dynamic)_namespace!).CurrentProfileName);
            return AddIn.SignatureSelector.Decide(
                AddIn.SignatureEnvironment.ReadCurrent(), request, SignatureAccountOf(delivering, mail), replyOrForward, runningProfile);
        }

        /// <summary>
        /// The account whose signature a mail gets: <paramref name="delivering"/>, which delivers into the mailbox that
        /// the mail is in or answers. A shared mailbox has no such account. Then it is the account that Outlook gave
        /// the mail, because Outlook itself uses that one's default signature there. Null when Outlook names none.
        /// Internal for the tests.
        /// </summary>
        internal static AddIn.SignatureSendingAccount? SignatureAccountOf(object? delivering, object mail)
        {
            object? outlooks = delivering == null ? TryGetSendUsingAccount(mail) : null;
            try
            {
                object? account = delivering ?? outlooks;
                return account == null
                    ? null
                    : new AddIn.SignatureSendingAccount(
                        TryGetString(() => (string?)((dynamic)account).SmtpAddress),
                        TryGetString(() => (string?)((dynamic)account).DisplayName));
            }
            finally
            {
                Release(outlooks);
            }
        }

        /// <summary>
        /// The account Outlook sends an item from, which the caller releases; null when it names none.
        /// </summary>
        private static object? TryGetSendUsingAccount(object item) =>
            ComObjects.TryRead(() => (object?)((dynamic)item).SendUsingAccount, out object? account) ? account : null;

        /// <summary>
        /// <see cref="DecideSignature"/> for a draft that exists, by the account that send uses for it. Whether it is a
        /// reply or a forward, its place in the conversation tells (<see cref="MailTitle.AnswersAnother"/>).
        /// </summary>
        private AddIn.SignatureDecision DecideSignatureForDraft(object draft, ComSignatureOverride requested)
        {
            object? parent = null;
            object? store = null;
            object? account = null;
            try
            {
                try
                {
                    parent = ((dynamic)draft).Parent;
                    store = parent == null ? null : ((dynamic)parent).Store;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    store = null;
                }

                string? storeId = store == null ? null : TryGetString(() => (string?)((dynamic)store!).StoreID);
                string? storeName = store == null ? null : TryGetString(() => (string?)((dynamic)store!).DisplayName);
                account = FindSendingAccount(draft, storeId, storeName, out _, out _, out _);
                return DecideSignature(
                    requested, account, draft, MailTitle.AnswersAnother(TryGetString(() => (string?)((dynamic)draft).ConversationIndex)));
            }
            finally
            {
                Release(account);
                Release(store);
                Release(parent);
            }
        }

        /// <summary>
        /// Sets the account that a mail is sent from. <c>MailItem.SendUsingAccount</c> has to be set by reference
        /// (PROPERTYPUTREF). An ordinary late-bound assignment does nothing and gives no error, and the mail then goes
        /// out from the default account. A failure here throws.
        /// </summary>
        internal static void SetSendUsingAccount(object mailObject, object accountObject)
        {
            InvokeByName(mailObject, "SendUsingAccount", System.Reflection.BindingFlags.PutRefDispProperty, accountObject);
        }

        /// <summary>
        /// Adds recipients of one kind (1 = To, 2 = Cc, 3 = Bcc) to those the draft has. An address that Outlook does
        /// not resolve stays on the draft, where the user can correct it, and is added to
        /// <paramref name="unresolved"/>. Runs on the STA thread.
        /// </summary>
        private static void AddRecipients(dynamic mail, IReadOnlyList<string> addresses, int type, ICollection<string>? unresolved = null)
        {
            if (addresses.Count == 0)
            {
                return;
            }

            object? recipients = null;
            try
            {
                recipients = mail.Recipients;
                dynamic collection = (dynamic)recipients!;
                foreach (string address in addresses)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = collection.Add(address);
                        ((dynamic)recipient!).Type = type;

                        bool resolved;
                        try
                        {
                            // One by one and not with ResolveAll, so that the answer is about this address.
                            resolved = (bool)((dynamic)recipient).Resolve();
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                            resolved = false;
                        }

                        if (!resolved)
                        {
                            unresolved?.Add(address);
                        }
                    }
                    finally
                    {
                        Release(recipient);
                    }
                }
            }
            finally
            {
                Release(recipients);
            }
        }

        /// <summary>
        /// Sets the importance and the read receipt where asked for, and adds to <paramref name="changed"/> what Outlook
        /// took. What it refused is found when the draft is read back (<see cref="ReadBack"/>), after all else was saved.
        /// Runs on the STA thread.
        /// </summary>
        private static void ApplyDraftOptions(dynamic draft, int? importance, bool? requestReadReceipt, ICollection<string>? changed = null)
        {
            void Set(bool asked, string name, Action set)
            {
                try
                {
                    if (asked)
                    {
                        set();
                        changed?.Add(name);
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
            }

            Set(importance != null, "importance", () => draft.Importance = importance!.Value);
            Set(requestReadReceipt != null, "requestReadReceipt", () => draft.ReadReceiptRequested = requestReadReceipt!.Value);
        }

        /// <summary>
        /// Moves a saved draft to <paramref name="targetFolder"/> when it is in another folder, and returns the object
        /// to use from now on. A move gives the draft a new EntryID. Runs on the STA thread.
        /// </summary>
        private static object RelocateToFolderIfNeeded(object mailObject, object targetFolder, out bool moved, out string? initialFolderName, out bool inTargetFolder)
        {
            moved = false;
            initialFolderName = null;
            inTargetFolder = false;
            object? parent = null;
            try
            {
                parent = ((dynamic)mailObject).Parent;
                string? parentEntryId = null;
                if (parent != null)
                {
                    initialFolderName = TryGetString(() => (string?)((dynamic)parent).Name);
                    parentEntryId = TryGetString(() => (string?)((dynamic)parent).EntryID);
                }

                string? targetEntryId = TryGetString(() => (string?)((dynamic)targetFolder).EntryID);
                if (parentEntryId != null && targetEntryId != null
                    && SameId(parentEntryId, targetEntryId))
                {
                    inTargetFolder = true;
                    return mailObject;
                }

                object movedItem = ((dynamic)mailObject).Move(targetFolder);
                Release(mailObject);
                moved = true;
                inTargetFolder = true;
                return movedItem;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                // The draft stays where Outlook saved it, and the answer names that folder.
                return mailObject;
            }
            finally
            {
                Release(parent);
            }
        }

        /// <summary>
        /// The pause before a new draft that showed no recipients is read again
        /// (<see cref="ResnapshotIfRecipientsEmpty"/>).
        /// </summary>
        private const int RecipientResnapshotDelayMs = 1500;

        /// <summary>
        /// Reads a new draft once more when it shows no recipients. Every new draft has at least one, so none means
        /// that Outlook is still starting or busy with its stores: it then gives the subject of a mail and nothing of
        /// its lists. The draft is opened anew for this. When the second reading has none either, the first one stands.
        /// </summary>
        private ComDraftInfo ResnapshotIfRecipientsEmpty(
            ComDraftInfo info,
            string? fallbackStoreName,
            string? fallbackStoreId,
            string? fallbackFolderName,
            string? fallbackFolderEntryId,
            string? fallbackSendUsingSmtp)
        {
            if (info.Recipients.Count > 0)
            {
                return info;
            }

            // The wait pumps messages. Thread.Sleep on this thread would keep Outlook from finishing what is waited
            // for.
            PumpedStaRunner.PumpedWait(RecipientResnapshotDelayMs);
            object? reopened = null;
            try
            {
                reopened = OpenItem(info.EntryId, info.StoreId);
                ComDraftInfo retry = SnapshotDraft(
                    reopened!, fallbackStoreName, fallbackStoreId, fallbackFolderName, fallbackFolderEntryId, fallbackSendUsingSmtp);
                return retry.Recipients.Count > 0 ? retry : info;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return info;
            }
            finally
            {
                Release(reopened);
            }
        }
    }
}
