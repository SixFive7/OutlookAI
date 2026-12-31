// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>How Outlook is connected to Exchange, for the profile and for each account (COM-free data).</summary>
    public sealed class ComConnectionModes
    {
        /// <summary>Creates a snapshot.</summary>
        public ComConnectionModes(int? profileMode, IReadOnlyList<ComAccountConnection> accounts, bool allRead = true)
        {
            AllRead = allRead;
            ProfileMode = profileMode;
            Accounts = accounts ?? Array.Empty<ComAccountConnection>();
        }

        /// <summary><c>NameSpace.ExchangeConnectionMode</c>, the primary account's; null when it would not read.</summary>
        public int? ProfileMode { get; }

        /// <summary>One entry per account.</summary>
        public IReadOnlyList<ComAccountConnection> Accounts { get; }

        /// <summary>False when the profile's accounts, or one of them, did not read at all.</summary>
        public bool AllRead { get; }

        /// <summary>
        /// Whether a store that is not Exchange is a copy of what a server holds: the one an IMAP or Outlook.com account
        /// delivers to. False for the store of a POP3 or an Exchange account and for one no account delivers to. Null when
        /// that does not read. <c>Store.ExchangeStoreType</c> says 3 of all of them; Microsoft points to the account's type.
        /// </summary>
        internal bool? IsServerCopy(string storeEntryId)
        {
            ComAccountConnection? account = AccountOf(storeEntryId);
            if (account != null)
            {
                return account.IsServerCopy;
            }

            return AllRead && Accounts.All(a => a.DeliveryStoreEntryId != null || a.IsServerCopy == false) ? false : (bool?)null;
        }

        /// <summary>The account whose mail lands in this store; null when there is none.</summary>
        internal ComAccountConnection? AccountOf(string storeEntryId)
        {
            return Accounts.FirstOrDefault(a => string.Equals(a.DeliveryStoreEntryId, storeEntryId, StringComparison.OrdinalIgnoreCase));
        }
    }

    /// <summary>One account's connection to Exchange.</summary>
    public sealed class ComAccountConnection
    {
        /// <summary>Creates an entry.</summary>
        public ComAccountConnection(string? smtpAddress, string? deliveryStoreEntryId, int? mode, int? accountType = null)
        {
            AccountType = accountType;
            SmtpAddress = smtpAddress;
            DeliveryStoreEntryId = deliveryStoreEntryId;
            Mode = mode;
        }

        /// <summary>The account's address.</summary>
        public string? SmtpAddress { get; }

        /// <summary><c>Store.StoreID</c> of the store its mail lands in.</summary>
        public string? DeliveryStoreEntryId { get; }

        /// <summary><c>Account.ExchangeConnectionMode</c> (OlExchangeConnectionMode); null when it would not read.</summary>
        public int? Mode { get; }

        /// <summary><c>Account.AccountType</c> (OlAccountType): 0 Exchange, 1 IMAP, 2 POP3, 3 HTTP, 4 Exchange ActiveSync, 5 other; null when it would not read.</summary>
        public int? AccountType { get; }

        /// <summary>Whether this is an Exchange account. By its connection, of which 0 is "no Exchange", when the type did not read; an account of which neither read stays in.</summary>
        internal bool UsesExchange => AccountType.HasValue ? AccountType == 0 : Mode != 0;

        /// <summary>Whether its store is a copy of its server's mail: IMAP and ActiveSync. Not for POP3, nor for Exchange, whose own store says so. Null for the rest.</summary>
        internal bool? IsServerCopy => AccountType switch
        {
            1 or 4 => true,
            0 or 2 => false,
            _ => null,
        };
    }

    /// <summary>The folders a search covers, each with the number of items in it (COM-free data).</summary>
    public sealed class ComFolderCounts
    {
        /// <summary>Creates the list.</summary>
        public ComFolderCounts(
            IReadOnlyList<ComFolderCount> folders, bool allRead, bool mailFound = false, bool timeUsedUp = false, IReadOnlyList<ComNotRead>? notRead = null)
        {
            NotRead = notRead ?? Array.Empty<ComNotRead>();
            TimeUsedUp = timeUsedUp;
            MailFound = mailFound;
            Folders = folders ?? Array.Empty<ComFolderCount>();
            AllRead = allRead;
        }

        /// <summary>The folders, each before the folders below it.</summary>
        public IReadOnlyList<ComFolderCount> Folders { get; }

        /// <summary>False when a folder would not open, or there are more or deeper ones than are read: then nothing can be said of the whole.</summary>
        public bool AllRead { get; }

        /// <summary>The folders that would not open, their paths as those of <see cref="Folders"/>; <see cref="AllRead"/> is false then.</summary>
        public IReadOnlyList<ComNotRead> NotRead { get; }

        /// <summary>Whether the time it was given is what ended the count; <see cref="AllRead"/> is false then.</summary>
        public bool TimeUsedUp { get; }

        /// <summary>
        /// Only when it was asked whether there is any mail at all: true ends the walk there, so the folders are then not
        /// the whole list.
        /// </summary>
        public bool MailFound { get; }
    }

    /// <summary>One folder and the number of items in it.</summary>
    public sealed class ComFolderCount
    {
        /// <summary>Creates a count.</summary>
        public ComFolderCount(
            string path, string name, string? entryId, long? items, bool isMailFolder = true, bool isSyncIssues = false, bool isOutbox = false)
        {
            IsOutbox = isOutbox;
            IsSyncIssues = isSyncIssues;
            IsMailFolder = isMailFolder;
            Path = path;
            Name = name;
            EntryId = entryId;
            Items = items;
        }

        /// <summary>The folder's path below the store, or below the folder that was asked for, which itself is the empty path.</summary>
        public string Path { get; }

        /// <summary>The folder's own name.</summary>
        public string Name { get; }

        /// <summary>The folder's entry id.</summary>
        public string? EntryId { get; }

        /// <summary>Items in the folder itself (PR_CONTENT_COUNT); null when Outlook does not say.</summary>
        public long? Items { get; }

        /// <summary>False for a folder of contacts, appointments, tasks, notes or journal entries, which holds no mail.</summary>
        public bool IsMailFolder { get; }

        /// <summary>
        /// True for Outlook's own folder of sync logs and conflict copies ("Sync Issues", whatever its name in Outlook's language)
        /// and for every folder below it. Known only when a whole store was counted.
        /// </summary>
        public bool IsSyncIssues { get; }

        /// <summary>True for the Outbox, whatever its name. Known only when a whole store was counted.</summary>
        public bool IsOutbox { get; }
    }

    /// <summary>One page of a folder's own table (COM-free data).</summary>
    public sealed class ComFolderRows
    {
        /// <summary>Creates a page.</summary>
        public ComFolderRows(IReadOnlyList<ComFolderRow> rows, bool more)
        {
            Rows = rows ?? Array.Empty<ComFolderRow>();
            More = more;
        }

        /// <summary>The page's rows, in the table's own order.</summary>
        public IReadOnlyList<ComFolderRow> Rows { get; }

        /// <summary>True when the table has rows after this page.</summary>
        public bool More { get; }
    }

    /// <summary>One item as Outlook's folder table shows it: read without opening the item.</summary>
    public sealed class ComFolderRow
    {
        /// <summary>Creates a row.</summary>
        public ComFolderRow(string entryId, string? subject, string? messageClass, long? size, DateTime? receivedUtc, DateTime? modifiedUtc)
        {
            EntryId = entryId;
            Subject = subject;
            MessageClass = messageClass;
            Size = size;
            ReceivedUtc = receivedUtc;
            ModifiedUtc = modifiedUtc;
        }

        /// <summary>The item's entry id, which opens it.</summary>
        public string EntryId { get; }

        /// <summary>The subject, cut off by Outlook at <see cref="OutlookComSession.TableTextLimit"/> characters.</summary>
        public string? Subject { get; }

        /// <summary>The message class.</summary>
        public string? MessageClass { get; }

        /// <summary>PR_MESSAGE_SIZE in bytes.</summary>
        public long? Size { get; }

        /// <summary>When it arrived, UTC.</summary>
        public DateTime? ReceivedUtc { get; }

        /// <summary>When it last changed, UTC.</summary>
        public DateTime? ModifiedUtc { get; }
    }

    /// <summary>A mailbox whose folders are asked for in one table, by the ids Outlook has for it.</summary>
    public sealed class ComMailboxToCount
    {
        /// <summary>Creates a question.</summary>
        public ComMailboxToCount(string storeEntryId, string? topFolderEntryId, bool onlyTheCopyHere = false, bool isShared = false)
        {
            IsShared = isShared;
            StoreEntryId = storeEntryId;
            TopFolderEntryId = topFolderEntryId;
            OnlyTheCopyHere = onlyTheCopyHere;
        }

        /// <summary>The store's entry id (<see cref="ComStoreDetail.StoreId"/>).</summary>
        public string StoreEntryId { get; }

        /// <summary>The entry id of its top folder (<see cref="ComStoreDetail.RootFolderEntryId"/>).</summary>
        public string? TopFolderEntryId { get; }

        /// <summary>
        /// Whether nothing is to be read when this id opens anything else than the copy Outlook keeps on this PC: two entries of the profile
        /// have it, and the other one reads from the server.
        /// </summary>
        public bool OnlyTheCopyHere { get; }

        /// <summary>Whether it is somebody else's mailbox (<see cref="StoreTypes.DelegateMailbox"/>), which opens in another way than one's own.</summary>
        public bool IsShared { get; }
    }

    /// <summary>What the server holds in each folder of a mailbox (COM-free data).</summary>
    public sealed class ComServerFolders
    {
        /// <summary>Creates an answer.</summary>
        public ComServerFolders(IReadOnlyList<ComServerFolder> folders, string? notReadBecause)
        {
            Folders = folders ?? Array.Empty<ComServerFolder>();
            NotReadBecause = notReadBecause;
        }

        /// <summary>Every folder of the mailbox; empty when it was not read.</summary>
        public IReadOnlyList<ComServerFolder> Folders { get; }

        /// <summary>Why the server's folders were not read; null when they were.</summary>
        public string? NotReadBecause { get; }

        internal static ComServerFolders NotRead(string because) => new ComServerFolders(Array.Empty<ComServerFolder>(), because);

        internal static ComServerFolders Of(MailboxTable table) => new ComServerFolders(
            table.Folders.Select(f => new ComServerFolder(f.Key, f.Path, f.Items, f.IsMailFolder, f.IsHidden)).ToList(), table.NotReadBecause);
    }

    /// <summary>One folder on the server and the number of items in it.</summary>
    public sealed class ComServerFolder
    {
        /// <summary>Creates a folder.</summary>
        public ComServerFolder(string? key, string path, long? items, bool isMailFolder, bool isHidden)
        {
            Key = key;
            Path = path;
            Items = items;
            IsMailFolder = isMailFolder;
            IsHidden = isHidden;
        }

        /// <summary>What tells it from every other folder, 22 bytes as hex (PR_SOURCE_KEY); Outlook's id of the same folder holds them too.</summary>
        public string? Key { get; }

        /// <summary>The folder's path below the mailbox.</summary>
        public string Path { get; }

        /// <summary>Items in the folder itself (PR_CONTENT_COUNT); null when the server does not say.</summary>
        public long? Items { get; }

        /// <summary>False for a folder of contacts, appointments, tasks, notes or journal entries.</summary>
        public bool IsMailFolder { get; }

        /// <summary>Whether programs are asked not to show it (PR_ATTR_HIDDEN).</summary>
        public bool IsHidden { get; }
    }
}
