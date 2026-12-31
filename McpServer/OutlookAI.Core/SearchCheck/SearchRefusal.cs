// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Why a search gives no answer (question 260, decided by the maintainer 2026-12-26: <i>"a simple system that always
    /// works perfectly or clearly refuses an answer"</i>): what is wrong, with the numbers behind it, and what can be done.
    /// </summary>
    public sealed class SearchRefusal
    {
        /// <summary>What is wrong, as a word to branch on: a <see cref="SearchRemedies"/> reason or one of <see cref="SearchRefusalTexts"/>'.</summary>
        public string Reason { get; set; } = string.Empty;

        /// <summary>What is wrong, in the words of the message, for a repair that has to say why it does not fit.</summary>
        internal string What { get; set; } = string.Empty;

        /// <summary>What a person can do about it where no repair does it, in the words of the message; null when there is nothing.</summary>
        public string? ByHand { get; set; }

        /// <summary>The mailbox it is about, by its name in Outlook; null when it is about none in particular.</summary>
        public string? Store { get; set; }

        /// <summary>Its ID.</summary>
        public string? StoreId { get; set; }

        /// <summary>The folder it is about; of several <see cref="Folders"/> the one that holds the first of <see cref="Mails"/>.</summary>
        public string? Folder { get; set; }

        /// <summary>Its ID.</summary>
        public string? FolderId { get; set; }

        /// <summary>
        /// The folders behind the two numbers, where the index files more than one folder of one name as the same; null for a
        /// folder that stands by itself.
        /// </summary>
        public IReadOnlyList<RefusedFolder>? Folders { get; set; }

        /// <summary>Mails Outlook counts there.</summary>
        public long? InOutlook { get; set; }

        /// <summary>Mails the index counts there.</summary>
        public long? InIndex { get; set; }

        /// <summary>Whether nothing but time helps. How long that takes is not known, or the search has waited for it already.</summary>
        internal bool TimeHelps { get; set; }

        /// <summary>What comes by itself in a time that is known, one for each mailbox that cannot answer: the search waits for it before it refuses. Empty when one of them needs more.</summary>
        internal IReadOnlyList<SearchWait> Waits { get; set; } = Array.Empty<SearchWait>();

        /// <summary>The mails Windows Search cannot read, the first few of them.</summary>
        public IReadOnlyList<MissingMailView>? Mails { get; set; }

        /// <summary>How many there are.</summary>
        public int? MailsInAll { get; set; }

        /// <summary>The other mailboxes in this search that cannot answer either.</summary>
        public IReadOnlyList<string>? AlsoNotComplete { get; set; }

        /// <summary>The repair that fits; null when there is none.</summary>
        public SearchFixOffer? Repair { get; set; }

        /// <summary>Leaving this mailbox out of searches, where that is offered.</summary>
        public SearchFixOffer? LeaveOut { get; set; }
    }

    /// <summary>One of several folders a refusal is about.</summary>
    public sealed class RefusedFolder
    {
        /// <summary>Its path.</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary>Its ID.</summary>
        public string FolderId { get; set; } = string.Empty;
    }

    /// <summary>A repair a refusal names: the tool and what to give it. It is started only after the user's yes.</summary>
    public sealed class SearchFixOffer
    {
        /// <summary>Offers one repair of a mailbox, a folder, or - with neither - this PC.</summary>
        public SearchFixOffer(string fix, string? storeId = null, string? folderId = null, bool otherFixRefused = false)
        {
            Dictionary<string, object> arguments = new Dictionary<string, object> { ["fix"] = fix ?? throw new ArgumentNullException(nameof(fix)) };
            if (storeId != null)
            {
                arguments["store_id"] = storeId;
            }

            if (folderId != null)
            {
                arguments["folder_id"] = folderId;
            }

            if (otherFixRefused)
            {
                arguments["other_fix_refused"] = true;
            }

            Arguments = arguments;
        }

        /// <summary>The tool.</summary>
        public string Tool => SearchFixNames.Tool;

        /// <summary>Its arguments by the names the tool takes, ready made: an agent passes them on as they stand.</summary>
        public IReadOnlyDictionary<string, object> Arguments { get; }

        /// <summary>Always true: no repair starts on an agent's own initiative.</summary>
        public bool NeedsUsersYes => true;
    }

    /// <summary>Thrown when a search gives no answer. It changes nothing; the message says what is wrong and what to do.</summary>
    public sealed class SearchRefusedException : Exception
    {
        /// <summary>Creates the refusal.</summary>
        public SearchRefusedException(SearchRefusal refusal, string message)
            : base(message)
        {
            Refusal = refusal ?? throw new ArgumentNullException(nameof(refusal));
        }

        /// <summary>What is wrong and what can be done.</summary>
        public SearchRefusal Refusal { get; }
    }
}
