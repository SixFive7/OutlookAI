// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// One attachment, one hit. The index files each attachment as a row of its own, below its mail. When Exchange takes a mail that was sent, Outlook can
    /// make its attachment anew, under another id and with a few bytes more, and the row of the old one stays: one of four mails on 2026-12-30, by 24
    /// bytes, also after a new start of Outlook. Pure.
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
                bool again = sizes.Any(s => Math.Abs(s - size) < SameSize);
                sizes.Add(size);
                return !again;
            }).ToList();
        }
    }
}
