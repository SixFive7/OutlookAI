using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// One attachment, one hit. The index files each attachment as a row of its own, below its mail, and can hold two of one: seen on
    /// 2026-12-29 for a mail that Exchange had just taken, and once for each of three of eight mails. Pure.
    /// </summary>
    internal static class AttachmentRows
    {
        /// <summary>
        /// <paramref name="hits"/> with the second row of an attachment left out, in the same order. Rows of one mail with one name and one size are one
        /// attachment; a mail that has the same file twice opens from the first of them as well. Rows that differ in the mail alone are one when
        /// <paramref name="mailIsInTheIndex"/> says no for a mail: its id is gone, and the row stayed behind. A mail sent twice is two mails, and
        /// both are in the index.
        /// </summary>
        internal static IReadOnlyList<IndexHit> OneEach(IReadOnlyList<IndexHit> hits, Func<IndexHit, bool> mailIsInTheIndex)
        {
            var again = new HashSet<IndexHit>();
            foreach (List<IndexHit> alike in hits
                .Where(h => h.IsAttachmentHit)
                .GroupBy(h => (h.StorePrefix, Folder: string.Join("\0", h.FolderSegments), h.AttachmentFileName, h.Subject, h.DateReceivedUtc, h.SizeBytes))
                .Select(g => g.ToList())
                .Where(g => g.Count > 1))
            {
                List<IndexHit> ofEachMail = alike.GroupBy(h => h.EntryIdHex ?? h.ParentItemUrl).Select(g => g.First()).ToList();
                List<IndexHit> there = ofEachMail.Count > 1 ? ofEachMail.Where(mailIsInTheIndex).ToList() : ofEachMail;
                again.UnionWith(alike.Except(there.Count > 0 ? there : ofEachMail));
            }

            return again.Count == 0 ? hits : hits.Where(h => !again.Contains(h)).ToList();
        }
    }
}
