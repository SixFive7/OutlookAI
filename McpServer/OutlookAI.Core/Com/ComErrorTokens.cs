// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Failure words that the COM layer writes into an <c>out string? error</c> and the
    /// service layer BRANCHES ON.
    /// <para>
    /// Most of what those parameters carry is prose for a human: it picks the advice
    /// sentence and nothing more, so a reworded value costs nothing. This one is
    /// different. <see cref="ItemNotFound"/> is the only failure word that decides
    /// control flow - it is what tells the cross-store retry that the item was never
    /// opened, and therefore that looking in another store can still find it.
    /// </para>
    /// <para>
    /// It lives here because it was a matched pair of string literals in two files with
    /// no compiler between them, and that pair had already come apart twice:
    /// <c>TryUpdateDraft</c> and <c>TryDiscardDraft</c> asked for the token their own COM
    /// layer never set, so their retries were dead code and a draft in a non-default store
    /// answered with an opaque COM code (fixed in d79bf42). A shared constant makes the
    /// same mistake a compile error rather than a silent behaviour change, in both
    /// directions: nothing can set a misspelt token, and nothing can wait for one that is
    /// no longer written.
    /// </para>
    /// <para>
    /// The draft tokens below it (2026-10-03, Q96) decide no control flow; they decide what a
    /// failed draft call may CLAIM - that no draft exists, and that a discard which failed early
    /// deleted nothing - which is the other thing a misspelt
    /// literal would silently get wrong.
    /// </para>
    /// </summary>
    public static class ComErrorTokens
    {
        /// <summary>
        /// The item could not be OPENED - set at <c>Namespace.GetItemFromID</c> and
        /// nowhere else.
        /// <para>
        /// "Nowhere else" is the contract, not a detail. A retry is only safe while
        /// nothing has happened yet: past the open, the operation may have created a
        /// draft, moved an item, written a file or opened a window, and a second attempt
        /// in another store would repeat that rather than find anything.
        /// </para>
        /// </summary>
        public const string ItemNotFound = "ItemNotFound";

        /// <summary>
        /// A draft call failed BEFORE anything that can save a draft had run - so no draft
        /// exists (Q96 (iii), 2026-10-03). Written as <c>DraftNotStarted:&lt;COM failure&gt;</c>.
        /// <para>
        /// The line it marks is the composition: <c>GetInspector</c> and its
        /// <c>Close(olSave)</c> are the first steps that can put the item in the mailbox. Above
        /// it only an unsaved item exists - <c>Items.Add</c>, <c>Reply()</c> and
        /// <c>Forward()</c> make one in memory, and pinning its account saves nothing. A failure
        /// there used to share the catch-all's "a draft may have been saved", which cannot be
        /// true of it, and its advice to go looking in Drafts first.
        /// </para>
        /// </summary>
        public const string DraftNotStarted = "DraftNotStarted";

        /// <summary>
        /// new_draft's Drafts lookup itself failed - the call threw, or answered no folder - so no
        /// draft exists (Q96 (iii)). Written as <c>DraftsFolderUnavailable:&lt;detail&gt;</c>.
        /// </summary>
        public const string DraftsFolderUnavailable = "DraftsFolderUnavailable";

        /// <summary>
        /// A call whose change is one step failed BEFORE that step - so nothing was changed (Q96
        /// question 4 (b), 2026-10-03). Written as <c>NotStarted:&lt;COM failure&gt;</c>.
        /// <para>
        /// The step is <c>MailItem.Delete()</c> of discard_draft, <c>MailItem.Move()</c> of move_mail
        /// and archive_mail, and <c>Folders.Add()</c> of create_folder: above it the call only reads.
        /// A failure there used to share the catch-all's "whether it happened is UNKNOWN", which
        /// cannot be true of it.
        /// </para>
        /// </summary>
        public const string NotStarted = "NotStarted";

        /// <summary>
        /// Outlook answered the move of a mail, or the move or delete of a contact, with a failure, and it still opens by its
        /// old EntryID in the folder it was in (2026-12-30) - so nothing was moved. Written as <c>NotMoved:&lt;COM failure&gt;</c>.
        /// A move whose item was seen in neither folder keeps the bare failure, "whether it took effect is UNKNOWN".
        /// </summary>
        public const string NotMoved = "NotMoved";

        /// <summary>
        /// Outlook would not hand over a compose inspector's Word editor, even after the invisible
        /// promotion (<c>ComposeSurface.PromoteForWordEditor</c>). Written as
        /// <c>NoWordEditor:&lt;COM failure&gt;</c> since 2026-11-17 (Q149): the bare word it used to be
        /// threw the HRESULT away, so no refused editor in an audit log could be told from another.
        /// update_draft refuses on it as <c>compose_surface_unavailable</c>; a new draft falls back to
        /// the HTML splice and reports it.
        /// </summary>
        public const string NoWordEditor = "NoWordEditor";

        /// <summary>
        /// The promotion's <c>Inspector.Activate()</c> failed. Written as <c>ActivateFailed:&lt;COM
        /// failure&gt;</c>; it is the error only when no editor was had afterwards either.
        /// </summary>
        public const string ActivateFailed = "ActivateFailed";

        /// <summary>
        /// update_draft's edit failed or was refused BEFORE anything of it was saved: an unseen editor was closed with
        /// olDiscard, a person's open window got its text back (or the detail ends in what says it did not), and the text
        /// is the first thing the call writes, so the saved draft is as it was - its recipients, subject and attachments
        /// too. Written as <c>RevisionNotSaved:&lt;why&gt;</c>; the detail is a
        /// sentence for the agent or a COM failure, never mail content. The line it marks is the save: from there on a
        /// failure keeps the catch-all's "whether it was applied is unknown".
        /// </summary>
        public const string RevisionNotSaved = "RevisionNotSaved";

        /// <summary>
        /// update_draft wrote nothing, because the draft's editor does not show where its quoted mail or its signature is,
        /// which the stored draft has: a new text would have taken its place (question 223, 2026-12-28). Written as
        /// <c>PartNotInEditor:&lt;part&gt;</c>, the part being "quoted mail" or "signature" (<c>DraftPart</c>).
        /// </summary>
        public const string PartNotInEditor = "PartNotInEditor";

        /// <summary>
        /// A draft was written and saved, and reading it back showed that it is not what was asked (question 223 (a),
        /// 2026-12-28). Written as <c>DraftNotAsAsked:&lt;parts&gt;|&lt;open&gt;|&lt;files&gt;</c> (<c>DraftReadBack.Write</c>):
        /// the parts being names such as "text, recipients" (<c>DraftPart</c>), then whether the person has the draft open on
        /// the screen, then the files Outlook refused; never mail content. The draft exists.
        /// </summary>
        public const string DraftNotAsAsked = "DraftNotAsAsked";

        /// <summary>
        /// The text written in Word did not reach the saved draft: the draft, opened again, held what it held before
        /// (<see cref="DraftEdit.WasKept"/>, 2026-12-28). update_draft refuses on it as <c>edit_not_kept</c>, the draft being
        /// as it was; a new draft falls back to the HTML splice and reports it.
        /// </summary>
        public const string EditNotKept = "EditNotKept";

        /// <summary>
        /// A draft tool's signature request was refused in the COM host - the one place the sending
        /// account of a reply, forward or revised draft is known (Q157 (a): only a signature the account
        /// can use; Q156: policy). Set BEFORE anything that can save a draft, so no draft exists and
        /// update_draft left the draft untouched. Written as <c>SignatureRefused:&lt;message&gt;</c>; the
        /// detail is the refusal a person reads - signature, account and profile names, never mail
        /// content.
        /// </summary>
        public const string SignatureRefused = "SignatureRefused";

        /// <summary>
        /// save_attachment's folder was refused in the COM host (Q198 (a)): it is not inside OutlookAI's
        /// download folder, or a junction or link leads out of it. Decided before the item is opened, or by
        /// the writer before it makes or writes anything - so nothing was written. Written as
        /// <c>SaveFolderRefused:&lt;message&gt;</c>; the detail is the refusal an agent reads, which names the
        /// folder asked for and the download folder - paths, never mail content.
        /// </summary>
        public const string SaveFolderRefused = "SaveFolderRefused";

        /// <summary>
        /// The person has the draft open with changes that Outlook would not save when it was asked to, and the reason follows:
        /// what would go out is not what stands in the window, so nothing is sent.
        /// </summary>
        public const string OpenWindowNotSaved = "OpenWindowNotSaved";

        /// <summary>
        /// The person has the draft open with changes that are not saved, so it is not thrown away: the copy in Deleted Items
        /// would not have them.
        /// </summary>
        public const string OpenWithUnsavedChanges = "OpenWithUnsavedChanges";

        /// <summary>
        /// A token with its detail, in the <c>Token:detail</c> shape the service layer reads back
        /// with <see cref="TryRead"/>. The detail is content-free (a COM failure's type and
        /// HRESULT), never a subject, a body or a name.
        /// </summary>
        public static string With(string token, string? detail)
        {
            return token + ":" + (string.IsNullOrEmpty(detail) ? "unknown" : detail);
        }

        /// <summary>
        /// True when <paramref name="error"/> is <paramref name="token"/>, bare or with a detail
        /// (<see cref="With"/>), and then the detail - "unknown" for a bare token. Ordinal and
        /// exact: one token never matches another that merely starts with it.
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
