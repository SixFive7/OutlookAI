using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>How Outlook is connected to Exchange, for the profile and for each account (COM-free data).</summary>
    public sealed class ComConnectionModes
    {
        /// <summary>Creates a snapshot.</summary>
        public ComConnectionModes(int? profileMode, IReadOnlyList<ComAccountConnection> accounts)
        {
            ProfileMode = profileMode;
            Accounts = accounts ?? Array.Empty<ComAccountConnection>();
        }

        /// <summary><c>NameSpace.ExchangeConnectionMode</c>, the primary account's; null when it would not read.</summary>
        public int? ProfileMode { get; }

        /// <summary>One entry per account.</summary>
        public IReadOnlyList<ComAccountConnection> Accounts { get; }
    }

    /// <summary>One account's connection to Exchange.</summary>
    public sealed class ComAccountConnection
    {
        /// <summary>Creates an entry.</summary>
        public ComAccountConnection(string? smtpAddress, string? deliveryStoreEntryId, int? mode)
        {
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
}
