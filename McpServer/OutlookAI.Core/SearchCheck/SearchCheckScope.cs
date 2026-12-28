namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What a search covers, for the search check: the same folders are counted, and no others.</summary>
    public sealed class SearchCheckScope
    {
        /// <summary>The one mailbox, by Outlook's own store id; null for every mailbox Outlook has open.</summary>
        public string? StoreEntryId { get; set; }

        /// <summary>The one folder, by Outlook's own folder id; null for whole mailboxes. It goes with a <see cref="StoreEntryId"/>.</summary>
        public string? FolderEntryId { get; set; }

        /// <summary>Whether the folders below that folder belong to it.</summary>
        public bool IncludeSubfolders { get; set; } = true;

        /// <summary>What the search's new-mail check read from Outlook; null when none ran, as in outlook_health.</summary>
        public NewMailRead? NewMail { get; set; }
    }
}
