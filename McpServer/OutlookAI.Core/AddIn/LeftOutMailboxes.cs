using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One mailbox that is left out of searches after the user's yes (question 270).</summary>
    public sealed class LeftOutMailbox
    {
        /// <summary>
        /// Its store id as Outlook gives it, in hex: both entries of a mailbox Outlook lists twice carry it. For one that Outlook
        /// does not open, which has none, what stands for it (<see cref="UnopenedMailbox.IdOf"/>).
        /// </summary>
        public string StoreEntryId { get; set; } = string.Empty;

        /// <summary>Its name in Outlook when it was left out.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>Why it could not be searched, as a refusal's reason word.</summary>
        public string Reason { get; set; } = string.Empty;

        /// <summary>Since when.</summary>
        public DateTime SinceUtc { get; set; }

        /// <summary>The user's own words, when those were the direction; null after a yes to a question.</summary>
        public string? UserDirection { get; set; }
    }

    /// <summary>The mailboxes left out of searches. The mail server and OutlookAI Settings read and write the same list.</summary>
    public interface ILeftOutMailboxes
    {
        /// <summary>All of them; empty when there are none or the list does not read.</summary>
        IReadOnlyList<LeftOutMailbox> Read();

        /// <summary>Leaves one out from now on; one that is left out already keeps its date.</summary>
        void LeaveOut(LeftOutMailbox mailbox);

        /// <summary>
        /// Takes one back. True for the caller that took the mark away: of several servers that find it searchable at the
        /// same moment one says so.
        /// </summary>
        bool TakeBack(string storeEntryId);
    }

    /// <summary>What everybody who reads or changes the list does with it.</summary>
    public static class LeftOutMailboxList
    {
        /// <summary>The mark of the mailbox with this store id; null when it is not left out.</summary>
        public static LeftOutMailbox? Of(this IEnumerable<LeftOutMailbox> leftOut, string storeEntryId)
        {
            return leftOut.FirstOrDefault(m => string.Equals(m.StoreEntryId, storeEntryId, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Takes one back because a person asked. True when it is not left out any more, also when a search or another window
        /// was first; false when the list could not be changed.
        /// </summary>
        public static bool TakeBackNow(this ILeftOutMailboxes leftOut, string storeEntryId)
        {
            return leftOut.TakeBack(storeEntryId) || leftOut.Read().Of(storeEntryId) == null;
        }
    }
}
