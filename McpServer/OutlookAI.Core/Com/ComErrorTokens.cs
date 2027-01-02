// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The words the COM layer puts in an <c>out string? error</c> and the service layer decides by: whether to look in another
    /// store, and what a failed call may say about what it left behind - that no draft exists, or that nothing was deleted.
    /// Anything else in such an <c>error</c> only ends up in a sentence. Both layers use these constants, so the compiler sees a
    /// word that one of them misspells.
    /// </summary>
    public static class ComErrorTokens
    {
        /// <summary>
        /// The item did not open: set at <c>Namespace.GetItemFromID</c> and nowhere else. Only on this word is a call repeated in
        /// another store. Past the open a draft may exist, a mail may be moved or a file written, and a repeat would do that
        /// twice.
        /// </summary>
        public const string ItemNotFound = "ItemNotFound";

        /// <summary>
        /// A draft call failed before anything that can save a draft, so no draft exists. Written as <c>DraftNotStarted:&lt;COM
        /// failure&gt;</c>.
        /// <para>
        /// The first steps that can put the item in the mailbox are <c>GetInspector</c> and its <c>Close(olSave)</c>.
        /// <c>Items.Add</c>, <c>Reply()</c> and <c>Forward()</c> make an item in memory only, and giving it an account saves
        /// nothing.
        /// </para>
        /// </summary>
        public const string DraftNotStarted = "DraftNotStarted";

        /// <summary>
        /// The Drafts folder for a new draft was not found: the lookup failed or gave no folder, so no draft exists. Written as
        /// <c>DraftsFolderUnavailable:&lt;detail&gt;</c>.
        /// </summary>
        public const string DraftsFolderUnavailable = "DraftsFolderUnavailable";

        /// <summary>
        /// A call that changes something in one step failed before that step, so nothing changed. Written as
        /// <c>NotStarted:&lt;COM failure&gt;</c>. The step is <c>MailItem.Delete()</c> for discard_draft, <c>MailItem.Move()</c>
        /// for move_mail and archive_mail, <c>Folders.Add()</c> for create_folder, and <c>Display()</c> for
        /// open_in_outlook.
        /// </summary>
        public const string NotStarted = "NotStarted";

        /// <summary>
        /// Outlook answered the move of a mail, or the move or delete of a contact, with a failure, and the item still opens by
        /// its old EntryID in its old folder, so nothing was moved. Written as <c>NotMoved:&lt;COM failure&gt;</c>. When the item
        /// was seen in neither folder, the error is the bare failure, and whether it was moved is unknown.
        /// </summary>
        public const string NotMoved = "NotMoved";

        /// <summary>create_folder: the folder to make it in did not open, so nothing was made.</summary>
        public const string ParentFolderNotFound = "ParentFolderNotFound";

        /// <summary>
        /// create_folder: the parent has a folder of that name already, so none was made. Written as
        /// <c>FolderExists:&lt;its entry id&gt;</c>.
        /// </summary>
        public const string FolderExists = "FolderExists";

        /// <summary>
        /// create_folder: not all folders of the parent read, so the name may be taken, and none was made. Written as
        /// <c>SiblingsUnreadable:&lt;what did not read&gt;</c>.
        /// </summary>
        public const string SiblingsUnreadable = "SiblingsUnreadable";

        /// <summary>
        /// create_folder: <c>Folders.Add</c> failed, and the parent, read again, has no folder of that name. Written as
        /// <c>CreateFailed:&lt;COM failure&gt;</c>.
        /// </summary>
        public const string CreateFailed = "CreateFailed";

        /// <summary>
        /// create_folder: <c>Folders.Add</c> failed, and the parent did not read again, so whether the folder is there is unknown.
        /// Written as <c>CreateUnconfirmed:&lt;COM failure&gt;</c>.
        /// </summary>
        public const string CreateUnconfirmed = "CreateUnconfirmed";

        /// <summary>
        /// create_folder: the folder was made and did not read back. Written as <c>CreatedUnreadable:&lt;its entry id&gt;</c>.
        /// </summary>
        public const string CreatedUnreadable = "CreatedUnreadable";

        /// <summary>
        /// Outlook gave no Word editor for the draft's window, not even after the window was activated unseen
        /// (<c>ComposeSurface.PromoteForWordEditor</c>). Written as <c>NoWordEditor:&lt;COM failure&gt;</c>, or the bare word
        /// when there was no failure to name. update_draft refuses on it as <c>compose_surface_unavailable</c>; a new draft gets
        /// its text through <c>HTMLBody</c> and says so.
        /// </summary>
        public const string NoWordEditor = "NoWordEditor";

        /// <summary>
        /// <c>Inspector.Activate()</c> failed, and no Word editor was had afterwards either. Written as <c>ActivateFailed:&lt;COM
        /// failure&gt;</c>.
        /// </summary>
        public const string ActivateFailed = "ActivateFailed";

        /// <summary>
        /// update_draft's edit failed or was refused before anything of it was saved: an unseen editor was closed with olDiscard,
        /// and a window the person has open got its text back, or the detail ends with a sentence that says it did not. The saved
        /// draft is as it was. Written as <c>RevisionNotSaved:&lt;why&gt;</c>, a sentence for the agent or a COM failure, never
        /// mail content. A failure from the save on keeps its bare form, and whether the edit was applied is then unknown.
        /// </summary>
        public const string RevisionNotSaved = "RevisionNotSaved";

        /// <summary>
        /// update_draft wrote nothing, because the draft's editor does not show where the quoted mail or the signature is that
        /// the stored draft has: the new text would have taken its place. Written as <c>PartNotInEditor:&lt;part&gt;</c>, with
        /// <see cref="DraftPart.Quote"/> or <see cref="DraftPart.Signature"/>.
        /// </summary>
        public const string PartNotInEditor = "PartNotInEditor";

        /// <summary>
        /// A draft was written and saved, and is not what was asked when it is read back. The draft exists. Written as
        /// <c>DraftNotAsAsked:&lt;parts&gt;|&lt;open&gt;|&lt;files&gt;</c> by <see cref="DraftReadBack.Write"/>: the parts by
        /// their names (<see cref="DraftPart"/>), whether the person has the draft open on the screen, and the files Outlook
        /// refused. Never mail content.
        /// </summary>
        public const string DraftNotAsAsked = "DraftNotAsAsked";

        /// <summary>
        /// The text written in Word did not reach the saved draft, which holds what it held before
        /// (<see cref="DraftEdit.WasKept"/>). update_draft refuses on it as <c>edit_not_kept</c>; a new draft gets its text
        /// through <c>HTMLBody</c> and says so.
        /// </summary>
        public const string EditNotKept = "EditNotKept";

        /// <summary>
        /// The requested signature was refused, because the account the draft goes out from cannot use it or policy forbids it.
        /// The COM host decides that, because only there the account of a reply, a forward or a saved draft is known, and before
        /// anything that can save a draft: no draft exists, or the one to update is as it was. Written as
        /// <c>SignatureRefused:&lt;message&gt;</c>, the sentence a person reads, with signature, account and profile names and
        /// never mail content.
        /// </summary>
        public const string SignatureRefused = "SignatureRefused";

        /// <summary>
        /// save_attachment's folder was refused: it is not inside OutlookAI's download folder, or a junction or link leads out of
        /// it. Nothing was written. Written as <c>SaveFolderRefused:&lt;message&gt;</c>, the sentence the agent reads, with the
        /// two folders and never mail content.
        /// </summary>
        public const string SaveFolderRefused = "SaveFolderRefused";

        /// <summary>
        /// The person has the draft open with changes, and Outlook would not save them; the reason follows. What would go out is
        /// not what stands in the window, so nothing is sent.
        /// </summary>
        public const string OpenWindowNotSaved = "OpenWindowNotSaved";

        /// <summary>
        /// The draft is a reply that stands open in Outlook's reading pane. Outlook lets no program send or delete a mail there,
        /// so send and discard_draft stop before they ask for it.
        /// </summary>
        public const string OpenInReadingPane = "OpenInReadingPane";

        /// <summary>
        /// A window of Outlook did not say which mail it holds, so nobody knows whether the person has the draft open; the
        /// failure follows.
        /// </summary>
        public const string WindowsNotRead = "WindowsNotRead";

        /// <summary>The mail waits in the Outbox to be sent, and from another folder it never would be, so it is not moved.</summary>
        public const string WaitsInOutbox = "WaitsInOutbox";

        /// <summary>
        /// The person has the draft open with changes that are not saved, so it is not thrown away or moved: the copy in
        /// Deleted Items would not have them, and the window would have no mail to save them to.
        /// </summary>
        public const string OpenWithUnsavedChanges = "OpenWithUnsavedChanges";

        /// <summary>
        /// A token with its detail, in the form <c>Token:detail</c> that <see cref="TryRead"/> reads. The detail is a COM
        /// failure's type and HRESULT or a sentence for the agent, never a subject or a body.
        /// </summary>
        public static string With(string token, string? detail)
        {
            return token + ":" + (string.IsNullOrEmpty(detail) ? "unknown" : detail);
        }

        /// <summary>
        /// True when <paramref name="error"/> is <paramref name="token"/>, alone or with a detail, which is then "unknown" or
        /// that detail. A token never matches a longer one that starts with it.
        /// </summary>
        public static bool TryRead(string? error, string token, out string detail)
        {
            detail = string.Empty;
            if (error == null || token == null)
            {
                return false;
            }

            if (string.Equals(error, token, System.StringComparison.Ordinal))
            {
                detail = "unknown";
                return true;
            }

            if (error.Length > token.Length + 1
                && error.StartsWith(token, System.StringComparison.Ordinal)
                && error[token.Length] == ':')
            {
                detail = error.Substring(token.Length + 1);
                return true;
            }

            return false;
        }
    }
}
