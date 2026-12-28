using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Every word the contact operations of <see cref="IOutlookSession"/> answer with in <c>error</c>. After every one but
    /// <see cref="WrittenUnreadable"/> nothing was written. Any other error is a failure of the one call that writes,
    /// as <see cref="AddIn.ComObjects.DescribeFailure"/> names it: whether it was written is then not known.
    /// <para>
    /// Read one with <see cref="ComErrorTokens.TryRead"/>: some carry a detail after a colon. No detail holds a value of a contact.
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

        /// <summary>A window has the contact open with edits that are not saved.</summary>
        public const string OpenWithUnsavedEdits = "OpenWithUnsavedEdits";

        /// <summary>
        /// A field may not be written, has no such value, or is refused by Outlook. The detail is the field's name, with
        /// Outlook's failure in brackets when Outlook refused it.
        /// </summary>
        public const string FieldRefused = "FieldRefused";

        /// <summary>A call failed before the one that writes. The detail is its failure.</summary>
        public const string NotWritten = "NotWritten";

        /// <summary>The copy of a contact could not be made whole. The detail is what failed; files may be left.</summary>
        public const string CopyFailed = "CopyFailed";

        /// <summary>It WAS written, and does not read back. The detail is the contact's entry id now, "unknown" when even that does not read.</summary>
        public const string WrittenUnreadable = "WrittenUnreadable";

        /// <summary>The error of a failed call: <see cref="NotWritten"/> before the call that writes was made, and the bare failure from then on.</summary>
        internal static string Failure(bool writing, Exception failure)
        {
            string described = OutlookComSession.DescribeComFailure(failure);
            return writing ? described : ComErrorTokens.With(NotWritten, described);
        }
    }
}
