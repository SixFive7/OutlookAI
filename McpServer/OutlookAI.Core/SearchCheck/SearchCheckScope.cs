// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>How far a comparison goes where a folder's two numbers leave open whether a mail is missing.</summary>
    internal enum MailByMail
    {
        /// <summary>It looks at small folders. A large one is looked at beside it, and the search refuses until that is done.</summary>
        ForASearch = 0,

        /// <summary>
        /// It looks at every mail of the folder, however long that takes, and never goes by an earlier look: a repair, which acts on
        /// what it finds.
        /// </summary>
        Whole = 1,

        /// <summary>
        /// As for a search, and a look that explains the numbers is good for as long as it does: whether a mailbox that is left out can
        /// come back, which every search asks and nobody waits for.
        /// </summary>
        OnceForTheNumbers = 2,
    }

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

        /// <summary>What is done where the numbers leave something open.</summary>
        internal MailByMail Looks { get; set; }

        /// <summary>The folders that were looked at mail by mail for this scope, by their key: what such a look says is of now.</summary>
        internal HashSet<string> LookedAt { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>How many mails those folders hold: a search looks at so many while somebody waits for it, and at no more.</summary>
        internal long MailsLookedAt { get; set; }
    }
}
