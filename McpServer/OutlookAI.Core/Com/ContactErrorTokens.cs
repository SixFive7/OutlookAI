// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Every word the contact operations of <see cref="IOutlookSession"/> answer with in <c>error</c>. Nothing was written after
    /// any of them, but for <see cref="WrittenUnreadable"/>, and <see cref="InBothMailboxes"/>, after which there is a copy too
    /// many. Any other error is a failed call, as <see cref="AddIn.ComObjects.DescribeFailure"/> names it: of an operation that
    /// writes it is the one call that does, and whether it was written is then not known.
    /// <para>
    /// Read one with <see cref="ComErrorTokens.TryRead"/>: some carry a detail after a colon. No detail holds a value of a
    /// contact.
    /// </para>
    /// </summary>
    public static class ContactErrorTokens
    {
        /// <summary>No item has the id.</summary>
        public const string ItemNotFound = ComErrorTokens.ItemNotFound;

        /// <summary>The item is neither a contact nor a contact group.</summary>
        public const string NotAContact = "NotAContact";

        /// <summary>No folder has the id.</summary>
        public const string FolderNotFound = "FolderNotFound";

        /// <summary>The folder that was to be described is no contacts folder.</summary>
        public const string NotAContactsFolder = "NotAContactsFolder";

        /// <summary>The folder a contact was to be made in, or moved to, is no contacts folder.</summary>
        public const string TargetNotAContactsFolder = "TargetNotAContactsFolder";

        /// <summary>Outlook keeps the folder for itself: the one a contact was to go to, or the one it is in.</summary>
        public const string HiddenFolder = "HiddenFolder";

        /// <summary>The contact is in that folder already.</summary>
        public const string AlreadyInTargetFolder = "AlreadyInTargetFolder";

        /// <summary>The contact's mailbox has no Deleted Items, so it is not deleted: that would be for good.</summary>
        public const string NoDeletedItems = "NoDeletedItems";

        /// <summary>Outlook does not say which folder is the mailbox's Deleted Items, so the contact is not deleted.</summary>
        public const string DeletedItemsUnreadable = "DeletedItemsUnreadable";

        /// <summary>The contact changed since the moment the caller read it.</summary>
        public const string ChangedSince = "ChangedSince";

        /// <summary>Outlook does not say when the contact was last changed, so nobody can tell whether it was since.</summary>
        public const string LastChangeUnreadable = "LastChangeUnreadable";

        /// <summary>A window has the contact open with edits that are not saved, or does not say what it has open.</summary>
        public const string OpenWithUnsavedEdits = "OpenWithUnsavedEdits";

        /// <summary>
        /// A field may not be written, has no such value, or is refused by Outlook. The detail is the field's name, with
        /// Outlook's failure in brackets when Outlook refused it.
        /// </summary>
        public const string FieldRefused = "FieldRefused";

        /// <summary>
        /// Outlook refused a field, with the same detail as <see cref="FieldRefused"/>, and the window that has the contact open now
        /// shows the fields it took before that one, not saved.
        /// </summary>
        public const string FieldRefusedInWindow = "FieldRefusedInWindow";

        /// <summary>A call failed before the one that writes. The detail is its failure.</summary>
        public const string NotWritten = "NotWritten";

        /// <summary>Outlook answered its move or delete with a failure, and it is still where it was.</summary>
        public const string NotMoved = ComErrorTokens.NotMoved;

        /// <summary>
        /// The same for a move to another mailbox, where Outlook copies and then deletes: the contact is still where it was, and
        /// the other folder holds more than before, so a copy of it is there too.
        /// </summary>
        public const string InBothMailboxes = "InBothMailboxes";

        /// <summary>The copy of a contact could not be made whole. The detail is what failed; files may be left.</summary>
        public const string CopyFailed = "CopyFailed";

        /// <summary>It was written, and does not read back. The detail is why not.</summary>
        public const string WrittenUnreadable = "WrittenUnreadable";
    }
}
