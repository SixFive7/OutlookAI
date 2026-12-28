using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    // What the contact tools ask of Outlook.
    public sealed partial class OutlookComSession
    {
        /// <inheritdoc />
        public ComContactFolders ListContactFolders(string? storeEntryId) => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContactFolder? TryDescribeContactFolder(string folderEntryId, out string? error) => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContactRows ReadContactRows(string folderEntryId, string? storeEntryId, int skipRows) => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContact? TryReadContact(string entryIdHex, string? storeId, out string? error) => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContactCopy? TryCopyContact(string entryIdHex, string? storeId, string directory, string name, out string? error)
            => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContact? TryCreateContact(string folderEntryId, IReadOnlyDictionary<string, string> values, out string? savedEntryId, out string? error)
            => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContact? TryChangeContact(
            string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, IReadOnlyDictionary<string, string> values, out string? error)
            => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContact? TryMoveContact(
            string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, string? targetFolderEntryId, out string? error)
            => throw new NotImplementedException();

        /// <inheritdoc />
        public ComContact? TryRestoreContact(string messageFile, string folderEntryId, out string? error) => throw new NotImplementedException();
    }
}
