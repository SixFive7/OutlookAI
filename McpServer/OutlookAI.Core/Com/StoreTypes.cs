// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>What kind of store Outlook says one is: <c>Store.ExchangeStoreType</c>, Microsoft's <c>OlExchangeStoreType</c>.</summary>
    public static class StoreTypes
    {
        /// <summary>The mailbox an Exchange account of the profile is for.</summary>
        public const int OwnMailbox = 0;

        /// <summary>Another person's or a shared mailbox, or an Online Archive, opened beside it.</summary>
        public const int DelegateMailbox = 1;

        /// <summary>The public folders.</summary>
        public const int PublicFolders = 2;

        /// <summary>No Exchange store: a data file, also the one in which Outlook keeps a POP3 or an IMAP account.</summary>
        public const int NotExchange = 3;

        // 4 is the mailbox of a further Exchange account of the profile. Nothing asks for it: it is what is none of these.
    }
}
