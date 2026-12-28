using System;
using System.Collections.Generic;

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

        /// <summary>The mailboxes left out of searches (question 270), by Outlook's own store id: they are not counted.</summary>
        internal IReadOnlyCollection<string> LeavingOut { get; set; } = Array.Empty<string>();

        /// <summary>The mailboxes that are looked at and no others, by the same id; null for all in scope.</summary>
        internal IReadOnlyCollection<string>? Only { get; set; }

        /// <summary>
        /// Counts the folders of a mailbox only when nothing else stands against it: the cheap look at a mailbox that is
        /// left out, before the comparison that can bring it back.
        /// </summary>
        internal bool ObstaclesFirst { get; set; }
    }
}
