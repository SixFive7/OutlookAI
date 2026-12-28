using System;
using System.Collections.Generic;

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>outlook_health's searchCheck block: whether a search can find every mail (question 260). It only reports.</summary>
    public sealed class SearchCheckView
    {
        /// <summary>complete, moreInIndex, unreadableMails, behind, stopped or cannotJudge: the worst of the mailboxes.</summary>
        public string Verdict { get; set; } = string.Empty;

        /// <summary>What that means, in a sentence.</summary>
        public string Message { get; set; } = string.Empty;

        /// <summary>
        /// Seconds after which to look again, while Windows Search is idle and may not have heard of the latest changes yet:
        /// first when it has as a rule, then when a difference that still stands is final. Absent when nothing is waited for.
        /// </summary>
        public int? AskAgainInSeconds { get; set; }

        /// <summary>What Windows Search is doing.</summary>
        public WindowsSearchView? WindowsSearch { get; set; }

        /// <summary>One entry per mailbox and data file that searches cover.</summary>
        public IReadOnlyList<MailboxCheckView>? Mailboxes { get; set; }

        /// <summary>The mailboxes the user left out of searches, as a search's answer names them. Absent when there are none.</summary>
        public IReadOnlyList<NotSearchedMailbox>? NotSearched { get; set; }

        /// <summary>How long the whole check took.</summary>
        public long ElapsedMs { get; set; }

        /// <summary>What ended the check, whole: <see cref="Message"/> says it in a sentence. Not part of the tool's answer.</summary>
        internal Exception? Failure { get; set; }
    }

    /// <summary>Windows Search's own state.</summary>
    public sealed class WindowsSearchView
    {
        /// <summary>done, working, stopped, stuck or noAnswer.</summary>
        public string Condition { get; set; } = string.Empty;

        /// <summary>Its catalog status as Windows names it, e.g. idle or processingNotifications.</summary>
        public string Status { get; set; } = string.Empty;

        /// <summary>Why it is paused, in words.</summary>
        public string? PausedBecause { get; set; }

        /// <summary>Items waiting to be indexed, files included.</summary>
        public long? Waiting { get; set; }

        /// <summary>Seconds without any progress while it had work, over the looks this server took.</summary>
        public long? SecondsWithoutProgress { get; set; }

        /// <summary>Beside <see cref="SecondsWithoutProgress"/>: when that is past this, Windows Search counts as stuck.</summary>
        public long? StuckAfterSeconds { get; set; }

        /// <summary>Why it did not answer.</summary>
        public string? Error { get; set; }
    }

    /// <summary>One mailbox or data file.</summary>
    public sealed class MailboxCheckView
    {
        /// <summary>Its name in Outlook.</summary>
        public string Store { get; set; } = string.Empty;

        /// <summary>Its ID.</summary>
        public string? StoreId { get; set; }

        /// <summary>Its verdict, by the same words as the whole.</summary>
        public string Verdict { get; set; } = string.Empty;

        /// <summary>Why it cannot be judged, one sentence each.</summary>
        public IReadOnlyList<string>? Obstacles { get; set; }

        /// <summary>What could not be established, though the numbers were compared.</summary>
        public string? NotEstablished { get; set; }

        /// <summary>Folders compared.</summary>
        public int FoldersCompared { get; set; }

        /// <summary>Items Outlook counts in them. Null when nothing was compared, because the mailbox cannot be judged.</summary>
        public long? InOutlook { get; set; }

        /// <summary>Items the index counts in them, and those a search read from Outlook itself. Null as above.</summary>
        public long? InIndex { get; set; }

        /// <summary>Items the index misses, summed per folder.</summary>
        public long? Missing { get; set; }

        /// <summary>Index entries Outlook has no item for, summed per folder.</summary>
        public long? Leftover { get; set; }

        /// <summary>Folders whose numbers differ or would not read.</summary>
        public int? FoldersDiffering { get; set; }

        /// <summary>Those folders, when Windows is done and the difference therefore stays.</summary>
        public IReadOnlyList<FolderCheckView>? Folders { get; set; }
    }

    /// <summary>One folder whose numbers differ.</summary>
    public sealed class FolderCheckView
    {
        /// <summary>Its path.</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary>Its ID, or several when the index files folders of one name together. Null when Outlook has no such folder.</summary>
        public IReadOnlyList<string>? FolderIds { get; set; }

        /// <summary>The folder's verdict.</summary>
        public string Verdict { get; set; } = string.Empty;

        /// <summary>Items in Outlook.</summary>
        public long? InOutlook { get; set; }

        /// <summary>Items in the index.</summary>
        public long InIndex { get; set; }
    }

    /// <summary>The missing mails of one folder, by name.</summary>
    public sealed class MissingMailsView
    {
        /// <summary>The folder's path.</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary>Its store.</summary>
        public string Store { get; set; } = string.Empty;

        /// <summary>Mails Outlook holds there.</summary>
        public int InOutlook { get; set; }

        /// <summary>Entries the index holds there.</summary>
        public int InIndex { get; set; }

        /// <summary>The mails the index does not hold.</summary>
        public IReadOnlyList<MissingMailView> Missing { get; set; } = Array.Empty<MissingMailView>();

        /// <summary>The mails the index holds as they were before their last change.</summary>
        public IReadOnlyList<MissingMailView> IndexedAsTheyWere { get; set; } = Array.Empty<MissingMailView>();

        /// <summary>Index entries with no mail.</summary>
        public int Leftovers { get; set; }

        /// <summary>Those entries. Not part of an answer: a search leaves them out of its hits.</summary>
        internal IReadOnlyList<IndexFolderRow> LeftoverEntries { get; set; } = Array.Empty<IndexFolderRow>();

        /// <summary>The same look with other mails named as missing.</summary>
        internal MissingMailsView With(IReadOnlyList<MissingMailView> missing)
        {
            MissingMailsView copy = (MissingMailsView)MemberwiseClone();
            copy.Missing = missing;
            return copy;
        }
    }

    /// <summary>One mail the index misses.</summary>
    public sealed class MissingMailView
    {
        /// <summary>The entry id, which opens it in Outlook.</summary>
        public string EntryId { get; set; } = string.Empty;

        /// <summary>Its subject, at most the 255 characters Outlook's folder table hands over.</summary>
        public string? Subject { get; set; }

        /// <summary>When it arrived.</summary>
        public DateTime? ReceivedUtc { get; set; }

        /// <summary>Its size in bytes.</summary>
        public long? SizeBytes { get; set; }

        /// <summary>
        /// The path of the folder it stands in: the index files folders of one name in a shared mailbox as one, and then this is
        /// the one of them that holds it.
        /// </summary>
        public string? Folder { get; set; }

        /// <summary>That folder's ID.</summary>
        public string? FolderId { get; set; }

        /// <summary>
        /// Where Windows Search files it, by which it is asked to read it (<see cref="MissingMails.AddressesIn"/>); null when that is
        /// not known. Not part of an answer.
        /// </summary>
        internal string? IndexUrl { get; set; }
    }
}
