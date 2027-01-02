// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Chooses between two attachment lists of one mail, read moments apart through different COM references.
    /// <para>
    /// The reference a draft was composed through gives an <c>Attachment.Size</c> of zero for a file Outlook added itself, such
    /// as a signature's logo, and after a fallback to <c>HTMLBody</c> it gives no attachments at all. The bytes are in the
    /// mailbox all the time, and the same mail opened again by its entry id says so. A later list only ever replaces one that
    /// knows less.
    /// </para>
    /// </summary>
    public static class AttachmentSnapshotMerge
    {
        /// <summary>
        /// True when an attachment has no size above zero. That is a list read too early, or a file that is really empty: the two
        /// look the same, so a caller tries again only a few times.
        /// </summary>
        public static bool HasUnsizedAttachment(IReadOnlyList<ComAttachmentInfo> attachments)
        {
            if (attachments == null)
            {
                return false;
            }

            for (int i = 0; i < attachments.Count; i++)
            {
                long? size = attachments[i].SizeBytes;
                if (!(size.HasValue && size.Value > 0))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>The sum of the sizes above zero.</summary>
        public static long KnownBytes(IReadOnlyList<ComAttachmentInfo> attachments)
        {
            if (attachments == null)
            {
                return 0;
            }

            long total = 0;
            for (int i = 0; i < attachments.Count; i++)
            {
                long? size = attachments[i].SizeBytes;
                if (size.HasValue && size.Value > 0)
                {
                    total += size.Value;
                }
            }

            return total;
        }

        /// <summary>
        /// True when <paramref name="candidate"/> knows more than <paramref name="current"/>: it has more attachments, or as many
        /// with more bytes in all. Two equal lists never change places.
        /// </summary>
        public static bool IsBetter(
            IReadOnlyList<ComAttachmentInfo> candidate,
            IReadOnlyList<ComAttachmentInfo> current)
        {
            if (candidate == null)
            {
                return false;
            }

            if (current == null)
            {
                return true;
            }

            if (candidate.Count != current.Count)
            {
                return candidate.Count > current.Count;
            }

            return KnownBytes(candidate) > KnownBytes(current);
        }
    }
}
