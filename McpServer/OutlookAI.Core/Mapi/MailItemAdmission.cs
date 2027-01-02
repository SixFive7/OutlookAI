// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// What a search says of a hit that is no ordinary mail. No item is left out for its kind: the folders bound a search, so
    /// bounces, receipts, meeting requests and posts are found along with mail, and such a hit says what it is
    /// (<c>itemClass</c>).
    /// <para>
    /// A list of kinds to let in would not work: the index does not have the message class, so only the check of new mail could
    /// keep to the list, and a meeting request would be found or not by whether it is in the index yet.
    /// </para>
    /// </summary>
    public static class MailItemAdmission
    {
        /// <summary>
        /// The message class of ordinary mail. The classes of its kinds begin with it, as <c>IPM.Note.SMIME.MultipartSigned</c>.
        /// </summary>
        public const string OrdinaryMailClass = "IPM.Note";

        /// <summary>
        /// Stands in front of what the index says of a hit, its <c>System.Kind</c>, to tell that from a message class: the index
        /// never opened the item.
        /// </summary>
        public const string IndexKindPrefix = "kind:";

        /// <summary>What <see cref="DescribeIndexRowClass"/> says of an entry without a kind.</summary>
        public const string UnknownIndexKind = IndexKindPrefix + "unknown";

        /// <summary>The <c>System.Kind</c> of ordinary mail.</summary>
        public const string EmailKind = "email";

        /// <summary>
        /// Classes people ask for by name, which a search has to let in. Only the tests use it: nothing is let in or left out by
        /// this list (<see cref="Admits(string?)"/>).
        /// </summary>
        public static readonly IReadOnlyList<string> ClassesTheOldFiltersDropped = new[]
        {
            "REPORT.IPM.Note.NDR",
            "REPORT.IPM.Note.IPNRN",
            "REPORT.IPM.Note.DR",
            "IPM.Schedule.Meeting.Request",
            "IPM.Schedule.Meeting.Canceled",
            "IPM.Schedule.Meeting.Resp.Pos",
            "IPM.Schedule.Meeting.Resp.Neg",
            "IPM.Schedule.Meeting.Resp.Tent",
            "IPM.Post",
            "IPM.Sharing",
        };

        /// <summary>
        /// Whether a search lets in an item of this class: always, also when the class did not read. It is a method so that a
        /// test can hold the rule.
        /// </summary>
        public static bool Admits(string? messageClass)
        {
            _ = messageClass;
            return true;
        }

        /// <summary>
        /// Whether this is the class of ordinary mail or of a kind of it: <c>IPM.Note.SMIME</c> is,
        /// <c>IPM.Notification.Meeting</c> is not. False for a class that did not read, because nobody knows then what the item
        /// is.
        /// </summary>
        public static bool IsOrdinaryMailClass(string? messageClass)
        {
            if (string.IsNullOrWhiteSpace(messageClass))
            {
                return false;
            }

            string trimmed = messageClass!.Trim();
            if (!trimmed.StartsWith(OrdinaryMailClass, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            return trimmed.Length == OrdinaryMailClass.Length || trimmed[OrdinaryMailClass.Length] == '.';
        }

        /// <summary>
        /// The <c>itemClass</c> of a hit that was read in Outlook. Null for ordinary mail and for a class that did not read, so a
        /// hit that has one is no ordinary mail.
        /// </summary>
        public static string? DescribeComItemClass(string? messageClass)
        {
            if (string.IsNullOrWhiteSpace(messageClass) || IsOrdinaryMailClass(messageClass))
            {
                return null;
            }

            return messageClass!.Trim();
        }

        /// <summary>
        /// The <c>itemClass</c> of a hit from the index: its <c>System.Kind</c> behind <see cref="IndexKindPrefix"/>. Null for
        /// mail, and for the entry of an attachment, which has the kind of the file. An entry without a kind says
        /// <see cref="UnknownIndexKind"/>.
        /// </summary>
        public static string? DescribeIndexRowClass(IReadOnlyList<string>? kinds, bool isAttachmentRow)
        {
            if (isAttachmentRow)
            {
                return null;
            }

            if (kinds == null || kinds.Count == 0)
            {
                return UnknownIndexKind;
            }

            List<string> named = new List<string>(kinds.Count);
            for (int i = 0; i < kinds.Count; i++)
            {
                string kind = kinds[i];
                if (string.IsNullOrWhiteSpace(kind))
                {
                    continue;
                }

                if (string.Equals(kind, EmailKind, StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                named.Add(kind.Trim());
            }

            return named.Count == 0 ? UnknownIndexKind : IndexKindPrefix + string.Join("+", named.ToArray());
        }
    }
}
