// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Finds a mailbox's Archive folder: the one that Outlook's Archive button, the swipe on a phone and Outlook on the web use.
    /// Never by its name, which is in the mailbox's own language.
    /// <para>Where it is looked for:</para>
    /// <list type="bullet">
    /// <item><description>
    /// <c>Store.GetDefaultFolder(39)</c>. The number is not documented, and Outlook answers to it. On a store that has no Archive
    /// folder it makes one (seen on a POP3 data file with Office LTSC 2024). On an Exchange store the server keeps the folder, so
    /// there it is called also just to look. On any other store it is called only when mail is to be moved into the folder
    /// (<see cref="ResolveForMove"/>).
    /// </description></item>
    /// <item><description>
    /// <c>PR_IPM_ARCHIVE_ENTRYID</c> (MS-OXOSFLD 2.2.3): on the Inbox, on the store object and on the store's true root folder.
    /// </description></item>
    /// <item><description>
    /// On a store that is not Exchange, the block <see cref="SpecialFolders.ArchivePersistId"/> of the Inbox's
    /// <c>PR_ADDITIONAL_REN_ENTRYIDS_EX</c>. Office LTSC 2024 notes the Archive folder it makes in a data file there and nowhere
    /// else, so without it the folder mail was just archived to would not be found again.
    /// </description></item>
    /// </list>
    /// </summary>
    public static class ArchiveFolderResolution
    {
        /// <summary>Outlook's number for the Archive folder. Not in the documented OlDefaultFolders; see the class.</summary>
        public const int OlFolderArchive = 39;

        /// <summary>PR_IPM_ARCHIVE_ENTRYID (PidTagIpmArchiveEntryId), one binary entry id.</summary>
        public const string ArchiveEntryIdPropertySchema = "http://schemas.microsoft.com/mapi/proptag/0x35FF0102";

        /// <summary>Resolved by <c>Store.GetDefaultFolder(39)</c>.</summary>
        public const string ViaOutlookDefaultFolder = "outlookDefaultFolder";

        /// <summary>From PR_IPM_ARCHIVE_ENTRYID on the store object.</summary>
        public const string ViaStoreArchiveProperty = "storeArchiveProperty";

        /// <summary>From PR_IPM_ARCHIVE_ENTRYID on the Inbox.</summary>
        public const string ViaInboxArchiveProperty = "inboxArchiveProperty";

        /// <summary>
        /// From the Inbox's PR_ADDITIONAL_REN_ENTRYIDS_EX, where Outlook notes the Archive folder it made in a data file.
        /// </summary>
        public const string ViaInboxPersistData = "inboxAdditionalRenEntryIdsEx";

        /// <summary>
        /// From PR_IPM_ARCHIVE_ENTRYID on the store's true root folder, the one above the folders a person sees.
        /// </summary>
        public const string ViaRootArchiveProperty = "rootArchiveProperty";

        /// <summary>The store has no Archive folder, and none was made.</summary>
        public const string NoDesignatedArchiveFolder = "NoDesignatedArchiveFolder";

        /// <summary>
        /// Whether the store, which is not Exchange, has an Archive folder did not read, and asking Outlook for it could make
        /// one. None was made.
        /// </summary>
        public const string ArchiveDesignationUnreadable = "ArchiveDesignationUnreadable";

        /// <summary>
        /// Before a move: the store's top folders could not be listed, so it could not be told afterwards whether Outlook made
        /// the folder. Outlook was not asked, and none was made.
        /// </summary>
        public const string ArchiveFolderStateUnreadable = "ArchiveFolderStateUnreadable";

        /// <summary>
        /// Before a move: Outlook was asked for the Archive folder, which can make it, and the store's top folders do not list
        /// afterwards, or it gave none and they list otherwise than before. So it may have made one. Nothing was moved.
        /// </summary>
        public const string ArchiveFolderCreationUnverified = "ArchiveFolderCreationUnverified";

        /// <summary>
        /// The default folders that an Archive folder cannot be, beside those that no mail is moved to
        /// (<see cref="SpecialFolderGuards.MoveTargetRefusal"/>).
        /// </summary>
        private static readonly int[] CoreDefaultFolderIds =
        {
            SpecialFolders.OlFolderSentMail,
            SpecialFolders.OlFolderInbox,
            SpecialFolders.OlFolderDrafts,
            SpecialFolders.OlFolderJunk,
        };

        /// <summary>
        /// One entry id as hex, from a byte array, from the first usable one of several, or from text that is hex already. Null
        /// for anything else.
        /// </summary>
        public static string? TryReadEntryIdHex(object? propertyValue)
        {
            switch (propertyValue)
            {
                case null:
                    return null;
                case byte[] bytes:
                    return ToHexOrNull(bytes);
                case string text:
                    string trimmed = text.Trim();
                    return trimmed.Length >= 8 && trimmed.Length % 2 == 0 && Hex.IsAllDigits(trimmed)
                        ? trimmed.ToUpperInvariant()
                        : null;
                case IEnumerable values:
                    foreach (object? entry in values)
                    {
                        if (entry is byte[] entryBytes)
                        {
                            string? hex = ToHexOrNull(entryBytes);
                            if (hex != null)
                            {
                                return hex;
                            }
                        }
                    }

                    return null;
                default:
                    return null;
            }
        }

        /// <summary>
        /// Finds the folder without making anything. When the store has none the answer is
        /// <see cref="NoDesignatedArchiveFolder"/>, and when that does not read, on a store that is not Exchange,
        /// <see cref="ArchiveDesignationUnreadable"/>.
        /// </summary>
        public static ArchiveFolderAnswer ResolveReadOnly(ISpecialFolderStore store, string storeId)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            OutlookComSession.DefaultFolderResolution resolution =
                SpecialFolders.Resolve(store, OlFolderArchive, out object? folder, out SpecialFolderSource source);
            try
            {
                if (resolution != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    bool unreadable = resolution == OutlookComSession.DefaultFolderResolution.Unreadable
                        && !SpecialFolders.IsExchangeStore(store.ExchangeStoreType);
                    return ArchiveFolderAnswer.Failed(unreadable ? ArchiveDesignationUnreadable : NoDesignatedArchiveFolder);
                }

                return Complete(store, storeId, folder!, ViaFor(source), created: false);
            }
            finally
            {
                store.Release(folder);
            }
        }

        /// <summary>
        /// Finds the folder to move mail into, and is the one lookup that may make it. On a store that is not Exchange the top
        /// folders are listed before and after, because Outlook makes the folder there, so that one it made is told apart from
        /// one that was there, and is reported (<see cref="ArchiveFolderAnswer.Created"/>) also when the check then refuses it.
        /// <para>
        /// An Exchange store is looked up as in <see cref="ResolveReadOnly"/>: the server keeps its Archive folder, so there is
        /// nothing to make. Its top folders are not listed, because those of somebody else's mailbox arrive late and a folder
        /// that is there could count as made.
        /// </para>
        /// </summary>
        public static ArchiveFolderAnswer ResolveForMove(ISpecialFolderStore store, string storeId)
        {
            if (store == null)
            {
                throw new ArgumentNullException(nameof(store));
            }

            if (SpecialFolders.IsExchangeStore(store.ExchangeStoreType))
            {
                return ResolveReadOnly(store, storeId);
            }

            IReadOnlyList<string>? before = store.ListRootChildEntryIds();
            if (before == null)
            {
                return ArchiveFolderAnswer.Failed(ArchiveFolderStateUnreadable);
            }

            object? folder = null;
            try
            {
                string via = ViaOutlookDefaultFolder;
                OutlookComSession.DefaultFolderResolution resolution =
                    SpecialFolders.GetDefaultFolderMayCreate(store, OlFolderArchive, out folder);
                if (resolution != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    via = ViaStoreArchiveProperty;
                    resolution = SpecialFolders.OpenStoreArchiveDesignation(store, out folder);
                    if (resolution != OutlookComSession.DefaultFolderResolution.Resolved)
                    {
                        // That nothing was made has to be shown: the top folders must list as they did before.
                        return ArchiveFolderAnswer.Failed(
                            RootUnchanged(store, before) ? NoDesignatedArchiveFolder : ArchiveFolderCreationUnverified);
                    }
                }

                // Only GetDefaultFolder can have made the folder. The entry id on the store object opens one that exists. A
                // folder that is not among the top folders afterwards either is one the person put somewhere else.
                string? entryId = store.EntryIdOf(folder!);
                bool created = false;
                if (via == ViaOutlookDefaultFolder && entryId != null && !before.Contains(entryId, OutlookIds.OneFolder))
                {
                    IReadOnlyList<string>? after = store.ListRootChildEntryIds();
                    if (after == null)
                    {
                        return ArchiveFolderAnswer.Failed(ArchiveFolderCreationUnverified);
                    }

                    created = after.Contains(entryId, OutlookIds.OneFolder);
                }
                return Complete(store, storeId, folder!, via, created);
            }
            finally
            {
                store.Release(folder);
            }
        }

        /// <summary>
        /// Checks a folder that was found: it has to be in this store, to be for mail, to be a folder that move_mail would move
        /// to, and to be none of the core default folders, because "archived" mail would otherwise land in the Inbox, or go with
        /// a deleted Archive folder when Deleted Items is emptied. Makes nothing. A core default folder that the store does not
        /// have, or that does not read, is passed over. Null when the folder is sound, otherwise an error without any mail
        /// content.
        /// </summary>
        private static string? VerifyCandidate(ISpecialFolderStore store, string storeId, object folder, SpecialFolderFacts candidate)
        {
            if (candidate.StoreId == null || candidate.EntryId == null)
            {
                return "ArchiveFolderVerificationFailed:probe";
            }

            if (!string.Equals(candidate.StoreId, storeId, StringComparison.OrdinalIgnoreCase))
            {
                return "ArchiveFolderVerificationFailed:store";
            }

            if (candidate.DefaultItemType == null)
            {
                return "ArchiveFolderVerificationFailed:probe";
            }

            if (candidate.DefaultItemType.Value != 0)
            {
                return "ArchiveFolderVerificationFailed:itemType";
            }

            string? noTarget = SpecialFolderGuards.MoveTargetRefusal(
                store, candidate.EntryId, wanted => SpecialFolderGuards.IsOrIsUnder(store, folder, candidate.EntryId, wanted));
            if (noTarget != null)
            {
                return noTarget;
            }

            foreach (int coreDefault in CoreDefaultFolderIds)
            {
                OutlookComSession.DefaultFolderResolution resolution =
                    SpecialFolders.Resolve(store, coreDefault, out object? coreFolder, out _);
                try
                {
                    if (resolution == OutlookComSession.DefaultFolderResolution.Resolved
                        && OutlookComSession.SameId(store.EntryIdOf(coreFolder!), candidate.EntryId))
                    {
                        return "ArchiveFolderVerificationFailed:coreDefault";
                    }
                }
                finally
                {
                    store.Release(coreFolder);
                }
            }

            return null;
        }

        /// <summary>True when the top folders list as they did before; false also when they do not list.</summary>
        private static bool RootUnchanged(ISpecialFolderStore store, IReadOnlyList<string> before)
        {
            IReadOnlyList<string>? after = store.ListRootChildEntryIds();
            return after != null
                && after.Count == before.Count
                && after.All(id => before.Contains(id, OutlookIds.OneFolder));
        }

        private static ArchiveFolderAnswer Complete(ISpecialFolderStore store, string storeId, object folder, string via, bool created)
        {
            SpecialFolderFacts facts = store.Describe(folder);
            string? verification = VerifyCandidate(store, storeId, folder, facts);
            return verification != null
                ? ArchiveFolderAnswer.Refused(verification, created, facts.FolderPath)
                : ArchiveFolderAnswer.Resolved(facts, via, created);
        }

        private static string ViaFor(SpecialFolderSource source)
        {
            switch (source)
            {
                case SpecialFolderSource.InboxDesignation:
                    return ViaInboxArchiveProperty;
                case SpecialFolderSource.InboxPersistData:
                    return ViaInboxPersistData;
                case SpecialFolderSource.RootDesignation:
                    return ViaRootArchiveProperty;
                case SpecialFolderSource.StoreDesignation:
                    return ViaStoreArchiveProperty;
                default:
                    return ViaOutlookDefaultFolder;
            }
        }

        private static string? ToHexOrNull(byte[] bytes)
        {
            // An entry id starts with four bytes of flags, so anything shorter is a filler.
            return bytes.Length < 4 ? null : Hex.Upper(bytes);
        }
    }

    /// <summary>The outcome of one lookup of the Archive folder.</summary>
    public sealed class ArchiveFolderAnswer
    {
        private ArchiveFolderAnswer(string? error, string? entryId, string? name, string? folderPath, string? via, bool created)
        {
            Error = error;
            EntryId = entryId;
            Name = name;
            FolderPath = folderPath;
            Via = via;
            Created = created;
        }

        /// <summary>An error without any mail content; null when the folder was found and passed the check.</summary>
        public string? Error { get; }

        /// <summary>The folder's EntryID; null when there is an error.</summary>
        public string? EntryId { get; }

        /// <summary>The folder's name, in the mailbox's language; null when there is an error.</summary>
        public string? Name { get; }

        /// <summary>
        /// The folder's <c>Folder.FolderPath</c>. Also set when the check refused a folder Outlook had just made, so that the
        /// caller can say where it is.
        /// </summary>
        public string? FolderPath { get; }

        /// <summary>Where the folder was found, one of the <c>Via</c> constants; null when there is an error.</summary>
        public string? Via { get; }

        /// <summary>True when this call made the folder, whether the check then passed it or refused it.</summary>
        public bool Created { get; }

        internal static ArchiveFolderAnswer Failed(string error) =>
            new ArchiveFolderAnswer(error, null, null, null, null, created: false);

        internal static ArchiveFolderAnswer Refused(string error, bool created, string? folderPath) =>
            new ArchiveFolderAnswer(error, null, null, created ? folderPath : null, null, created);

        internal static ArchiveFolderAnswer Resolved(SpecialFolderFacts facts, string via, bool created) =>
            new ArchiveFolderAnswer(null, facts.EntryId, facts.Name, facts.FolderPath, via, created);
    }
}
