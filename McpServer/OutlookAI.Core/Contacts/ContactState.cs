// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Contacts
{
    /// <summary>What one contact was at one moment, as the journal of a run keeps it and as two readings are compared.</summary>
    internal sealed class ContactState
    {
        /// <summary>What stands before the name of an own field among <see cref="Facts"/>.</summary>
        public const string OwnFieldPrefix = "ownFields.";

        /// <summary>The names of the attachments among <see cref="Facts"/>.</summary>
        public const string Attachments = "attachments";

        /// <summary>Its entry id.</summary>
        public string EntryId { get; set; } = string.Empty;

        /// <summary><c>Store.StoreID</c> of the mailbox it was in.</summary>
        public string? StoreEntryId { get; set; }

        /// <summary>The entry id of the folder it was in.</summary>
        public string? FolderEntryId { get; set; }

        /// <summary>The folder's path, to read.</summary>
        public string? Folder { get; set; }

        /// <summary>The mailbox's name, to read.</summary>
        public string? Store { get; set; }

        /// <summary>Whether that folder was the Deleted Items of its mailbox.</summary>
        public bool InDeletedItems { get; set; }

        /// <summary>Whether it had a picture.</summary>
        public bool HasPhoto { get; set; }

        /// <summary>How many bytes the picture was: Outlook gives every picture the same name.</summary>
        public int? PhotoBytes { get; set; }

        /// <summary><see cref="ComContact.FormattedNotes"/>.</summary>
        public string? FormattedNotes { get; set; }

        /// <summary>
        /// Everything filled in it that a change or a move could lose: the fields under their own names, the own fields and
        /// the names of the attachments.
        /// </summary>
        public IReadOnlyDictionary<string, string> Facts { get; set; } = new Dictionary<string, string>();

        /// <summary>The fields Outlook did not give.</summary>
        public IReadOnlyList<string> Unread { get; set; } = Array.Empty<string>();

        /// <summary>The state a contact was read in.</summary>
        public static ContactState Of(ComContact contact)
        {
            Dictionary<string, string> facts = contact.Values.ToDictionary(v => v.Key, v => v.Value, StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> own in contact.OwnFields ?? new Dictionary<string, string>())
            {
                facts[OwnFieldPrefix + own.Key] = own.Value;
            }

            if (contact.Attachments.Count > 0)
            {
                facts[Attachments] = string.Join(", ", contact.Attachments.Select(a => a.FileName ?? "?"));
            }

            return new ContactState
            {
                EntryId = contact.EntryId,
                StoreEntryId = contact.Folder?.StoreEntryId,
                FolderEntryId = contact.Folder?.EntryId,
                Folder = contact.Folder?.Path,
                Store = contact.Folder?.StoreDisplayName,
                InDeletedItems = contact.Folder?.DeletedItems == true,
                HasPhoto = contact.PhotoIndex != null,
                PhotoBytes = (int?)contact.Attachments.FirstOrDefault(a => a.Index == contact.PhotoIndex)?.SizeBytes,
                FormattedNotes = contact.FormattedNotes,
                Facts = facts,
                Unread = contact.Unread,
            };
        }

        /// <summary>
        /// The names of what is not the same in <paramref name="other"/>, the fields in the order of writing; what either
        /// reading did not get is not compared.
        /// </summary>
        public IReadOnlyList<string> DifferencesFrom(ContactState other)
        {
            return ContactFields.All.Select(f => f.Name)
                .Concat(Facts.Keys)
                .Concat(other.Facts.Keys)
                .Distinct(StringComparer.Ordinal)
                .Where(name => !IsUnread(name) && !other.IsUnread(name) && !ContactValues.Same(ContactFields.Find(name), Fact(name), other.Fact(name)))
                .ToList();
        }

        /// <summary>Whether Outlook did not give one of <see cref="Facts"/>: an own field goes there by its bare name, or with all of them.</summary>
        private bool IsUnread(string name)
        {
            return name.StartsWith(OwnFieldPrefix, StringComparison.Ordinal)
                ? Unread.Contains("UserProperties") || Unread.Contains(name.Substring(OwnFieldPrefix.Length))
                : Unread.Contains(name == Attachments ? "Attachments" : name);
        }

        /// <summary>One of <see cref="Facts"/>; empty when it is not filled.</summary>
        public string Fact(string name)
        {
            return Facts.TryGetValue(name, out string? value) ? value : string.Empty;
        }

        /// <summary>Whether it is the same in every fact, has a picture or not as <paramref name="other"/>, and is in the same folder.</summary>
        public bool IsLike(ContactState other)
        {
            return HasPhoto == other.HasPhoto
                && string.Equals(FolderEntryId, other.FolderEntryId, StringComparison.OrdinalIgnoreCase)
                && DifferencesFrom(other).Count == 0;
        }

        /// <summary>
        /// Whether it still is what an entry that set <paramref name="asked"/> left: the same as <paramref name="left"/>, in the bytes
        /// of its picture and the formatting of its notes too where the entry set them.
        /// </summary>
        public bool IsAsLeft(ContactState left, IReadOnlyDictionary<string, string> asked)
        {
            return IsLike(left)
                && (!asked.ContainsKey(ContactFields.Photo) || PhotoBytes == left.PhotoBytes)
                && (!(asked.ContainsKey("Body") || asked.ContainsKey(ContactFields.NotesFile)) || FormattedNotes == left.FormattedNotes);
        }
    }
}
