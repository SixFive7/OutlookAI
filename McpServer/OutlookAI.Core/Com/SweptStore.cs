// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The one mailbox a check of new mail is for, by its entry id (<c>Store.StoreID</c>). It is a type of its own because two
    /// mailboxes can have one name: where this is asked for, a name does not compile.
    /// </summary>
    public sealed class SweptStore
    {
        /// <summary>Names the mailbox with this entry id. An empty one, for a mailbox whose id did not read, is no mailbox's.</summary>
        public SweptStore(string entryId)
        {
            EntryId = entryId ?? throw new ArgumentNullException(nameof(entryId));
        }

        /// <summary>Its entry id, in hex.</summary>
        public string EntryId { get; }

        /// <summary>Whether this entry id is this mailbox's.</summary>
        public bool Is(string? storeEntryId)
        {
            return EntryId.Length > 0 && string.Equals(EntryId, storeEntryId, StringComparison.OrdinalIgnoreCase);
        }
    }
}
