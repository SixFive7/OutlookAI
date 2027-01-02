// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// One attachment, one hit. The index files each attachment as a row of its own, below its mail. When Exchange takes a mail that was sent, Outlook can
    /// make its attachment anew, under another id and with a few bytes more (24 were seen), and the row of the old one stays, also after Outlook has
    /// started again.
    /// </summary>
    internal static class AttachmentRows
    {
        /// <summary>
        /// By less than this, in bytes, two rows of one mail with one name are one attachment. A mail can hold two files of one name; those are told apart
        /// by their size, and two that are this close open the same mail.
        /// </summary>
        private const long SameSize = 1024;

        /// <summary><paramref name="hits"/> without the second row of an attachment, in the same order.</summary>
        internal static IReadOnlyList<IndexHit> OneEach(IReadOnlyList<IndexHit> hits)
        {
            var seen = new Dictionary<(string?, string?), List<long>>();
            return hits.Where(hit =>
            {
                if (!hit.IsAttachmentHit)
                {
                    return true;
                }

                if (!seen.TryGetValue((hit.ParentItemUrl, hit.AttachmentFileName), out List<long>? sizes))
                {
                    seen.Add((hit.ParentItemUrl, hit.AttachmentFileName), sizes = new List<long>());
                }

                long size = hit.SizeBytes ?? 0;
                if (sizes.Any(s => Math.Abs(s - size) < SameSize))
                {
                    return false;
                }

                // Of those that are shown alone: one that is left out leaves no other out.
                sizes.Add(size);
                return true;
            }).ToList();
        }
    }
}
