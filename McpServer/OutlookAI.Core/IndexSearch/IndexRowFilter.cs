// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// Says of each row that comes back whether it is an item or an attachment the query asks for.
    /// <para>
    /// This is done here and not with <c>System.Kind</c> in the statement, because the kind does not say it. An attachment has the kind of its
    /// file (a picture, a <c>.msg</c> as <c>communication</c>, an <c>.ics</c> as <c>calendar</c>): asking for <c>document</c> missed 22.6% of
    /// the attachments in five mailboxes. And a meeting request is <c>calendar</c>. So an attachment is known by its address, and an item is
    /// let through whatever its class (<see cref="OutlookAI.Core.Mapi.MailItemAdmission"/>). That lets through an appointment or a contact as
    /// well, because the index does not say what kind of folder a row is in; the answer names the class of such a hit.
    /// </para>
    /// <para>
    /// Left out is a folder's own row, which the index keeps for every folder of a store (<see cref="IsFolderRow"/>), and everything that is
    /// not in Outlook: a statement without a scope also finds files on the disk, and an <c>.eml</c> file there has the kind <c>email</c>.
    /// </para>
    /// </summary>
    public static class IndexRowFilter
    {
        /// <summary>How the address of everything in Outlook begins; any other address is a file on the disk.</summary>
        public const string MapiUrlPrefix = "mapi16://";

        /// <summary>What an attachment's address has behind its mail's: <c>&lt;mail&gt;/at=...</c>.</summary>
        public const string AttachmentMarker = "/at=";

        /// <summary>The kind of an ordinary mail. Only <see cref="KindFilter.MailKindOnly"/> asks for it.</summary>
        public const string EmailKind = Mapi.MailItemAdmission.EmailKind;

        /// <summary>
        /// The kinds a statement without a scope asks for, which keeps most of the files on the disk out of it: those that were seen on items and
        /// attachments. What is not in Outlook is left out by <see cref="Keep"/>.
        /// </summary>
        public static readonly IReadOnlyList<string> UnscopedKinds = new[]
        {
            "email",
            "document",
            "picture",
            "communication",
            "calendar",
            "music",
            "video",
        };

        /// <summary>Whether <paramref name="itemUrl"/> is the address of something in Outlook.</summary>
        public static bool IsMapiRow(string? itemUrl)
        {
            return itemUrl != null && itemUrl.StartsWith(MapiUrlPrefix, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Whether <paramref name="itemUrl"/> is the address of an attachment. By the text alone, so that an address
        /// <c>MapiItemUrl.TryParse</c> cannot read is not taken for an item.
        /// </summary>
        public static bool IsAttachmentRow(string? itemUrl)
        {
            return itemUrl != null && itemUrl.IndexOf(AttachmentMarker, StringComparison.Ordinal) >= 0;
        }

        /// <summary>The kind of a folder's own row.</summary>
        public const string FolderKind = "folder";

        /// <summary>Whether <c>email</c> is among the kinds, in any case.</summary>
        internal static bool HasEmailKind(IReadOnlyList<string>? kinds)
        {
            return HasKind(kinds, EmailKind);
        }

        /// <summary>
        /// Whether this is a folder's own row: of the kind <see cref="FolderKind"/>, and without the id of an item in its address. Both have to
        /// hold, so that an item is never left out for its kind.
        /// </summary>
        public static bool IsFolderRow(IndexHit hit)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            return !IsAttachmentRow(hit.ItemUrl) && hit.EntryIdHex == null && HasKind(hit.Kinds, FolderKind);
        }

        private static bool HasKind(IReadOnlyList<string>? kinds, string kind)
        {
            if (kinds == null)
            {
                return false;
            }

            for (int i = 0; i < kinds.Count; i++)
            {
                if (string.Equals(kinds[i], kind, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>Whether <paramref name="hit"/> is a row that <paramref name="kinds"/> asks for.</summary>
        public static bool Keep(IndexHit hit, KindFilter kinds)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            if (!IsMapiRow(hit.ItemUrl))
            {
                return false;
            }

            bool attachment = IsAttachmentRow(hit.ItemUrl);
            switch (kinds)
            {
                case KindFilter.MailKindOnly:
                    return !attachment && HasEmailKind(hit.Kinds);
                case KindFilter.MessagesAndAttachments:
                    return attachment || !IsFolderRow(hit);
                case KindFilter.MessagesOnly:
                    return !attachment && !IsFolderRow(hit);
                default:
                    throw new ArgumentException("Unknown KindFilter value.", nameof(kinds));
            }
        }

        /// <summary>
        /// How many rows the statement asks for, so that <paramref name="requestedTop"/> are left when this filter has taken out its own: more
        /// of them without a scope, where files on the disk come along.
        /// </summary>
        public static int ComputeSqlTop(int requestedTop, bool scoped, int maxTop)
        {
            if (requestedTop < 1)
            {
                throw new ArgumentException("requestedTop must be positive.", nameof(requestedTop));
            }

            if (maxTop < 1)
            {
                throw new ArgumentException("maxTop must be positive.", nameof(maxTop));
            }

            int factor = scoped ? 2 : 4;
            int floor = scoped ? 10 : 20;
            long widened = (long)requestedTop * factor + floor;
            if (widened > maxTop)
            {
                widened = maxTop;
            }

            return widened < requestedTop ? requestedTop : (int)widened;
        }
    }
}
