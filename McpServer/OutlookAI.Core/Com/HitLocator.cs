// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>Which way led from a search hit to its mail in Outlook.</summary>
    public enum HitLocationTier
    {
        /// <summary>Not located.</summary>
        Failed = 0,

        /// <summary>By the id in the hit's address, which is the mail's own in a data file.</summary>
        EntryId = 1,

        /// <summary>In the folder the hit's address names.</summary>
        UrlSegments = 2,

        /// <summary>In the folder System.ItemPathDisplay names.</summary>
        ItemPathDisplay = 3,

        /// <summary>In a folder of that name anywhere in a shared mailbox: the index leaves out the folders above it.</summary>
        DelegateLeafName = 4,
    }

    /// <summary>Outcome of locating one index hit through COM.</summary>
    public sealed class HitLocationResult
    {
        internal HitLocationResult(HitLocationTier tier, string? entryId, string? storeId, string? error)
        {
            Tier = tier;
            EntryId = entryId;
            StoreId = storeId;
            Error = error;
        }

        /// <summary>The way that led to the mail (or Failed).</summary>
        public HitLocationTier Tier { get; }

        /// <summary>The mail's own entry id in Outlook, which opens it; null when it was not located.</summary>
        public string? EntryId { get; }

        /// <summary>The store it stands in; null when that is not known.</summary>
        public string? StoreId { get; }

        /// <summary>Why it was not located, without a word of the mail (<see cref="LocateFailureAdvice"/>).</summary>
        public string? Error { get; }
    }

    /// <summary>
    /// Finds the mail a search hit stands for. In a data file, and by what is known of its file in an IMAP mailbox, the id in the hit's address opens it. A mailbox on
    /// Exchange refuses that id (0x80040107): there the mail is looked for in its folder, by everything the index says of it
    /// (<see cref="SameMail"/>). What only looks like it is not taken for it: the hit is refused, and the mails it could be are named.
    /// <para>
    /// The hits of a shared mailbox stand in the address of its OWNER's (store type /1/), whose id they carry too, so they are never opened by
    /// it. The first folder in the address is the shared mailbox.
    /// </para>
    /// </summary>
    public static class HitLocator
    {
        /// <summary>Its folder is there, and no mail in it has the hit's subject and time.</summary>
        public const string NoSuchMail = "NoSubjectTimeMatch";

        /// <summary>
        /// There are mails with the hit's subject and time, and none is certainly the one: more than one is, or what else the index says is not so
        /// of any. Written with their entry ids behind it (<see cref="ComErrorTokens.With"/>).
        /// </summary>
        public const string NotCertain = "NotCertain";

        /// <summary>The index has the attachment and no longer the mail it is in.</summary>
        public const string MailNotInIndex = "MailNotInIndex";

        /// <summary>
        /// Outlook did not list every folder there is, so the one a hit names can still be there: no word that it is gone, as
        /// <c>FolderNotFound</c> is.
        /// </summary>
        public const string FoldersNotAllRead = "FoldersNotAllRead";

        /// <summary>
        /// Walk cap for the delegate leaf-name resolution: real delegate trees hold tens of
        /// folders, so this only bounds a pathological one.
        /// </summary>
        public const int DelegateLeafWalkCap = 5000;

        /// <summary>Attempts at the delegate leaf walk before an empty answer is believed.</summary>
        public const int DelegateLeafWalkAttempts = 3;

        /// <summary>Backoff between delegate leaf-walk attempts.</summary>
        public const int DelegateLeafWalkRetryMs = 400;

        /// <summary>
        /// Locates a hit. <paramref name="mailOfAttachment"/> gives the index's own entry of the mail an attachment is in, null when it has none:
        /// the entry of an attachment has a subject and a size of its own. It is asked for only where the id does not open.
        /// </summary>
        public static HitLocationResult Locate(IOutlookSession session, IndexHit hit, Func<IndexHit?>? mailOfAttachment = null)
        {
            if (session == null)
            {
                throw new ArgumentNullException(nameof(session));
            }

            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            if (hit.EntryIdHex != null && hit.StoreType != 1)
            {
                ComOpenResult? itself = session.TryOpenItem(hit.EntryIdHex, hit.StoreEntryId, out string? idError);
                if (itself != null)
                {
                    return new HitLocationResult(HitLocationTier.EntryId, itself.EntryId, hit.StoreEntryId, null);
                }

                // The store knows ids of this kind and has no mail with this one: no other mail can be it.
                if (ComObjects.HResultOf(idError) == SpecialFolders.MapiENotFound)
                {
                    return Failed(NoSuchMail);
                }
            }

            IndexHit? mail = hit.IsAttachmentHit ? mailOfAttachment?.Invoke() : hit;
            if (mail == null)
            {
                return Failed(MailNotInIndex);
            }

            ComMailMarks asked = SameMail.MarksOf(mail);
            if (string.IsNullOrEmpty(asked.Subject) && asked.TimeUtc == null)
            {
                return Failed("EmptySubjectAndNoReceivedTime");
            }

            string? urlError = "UrlNotParsable";
            if (TryMapUrlTarget(mail, out string? storeName, out IReadOnlyList<string>? folders))
            {
                IReadOnlyList<ComMailCandidate> there = session.FindMails(storeName!, mail.StoreEntryId, folders!, asked, out urlError);
                HitLocationResult? found = Choose(HitLocationTier.UrlSegments, asked, there);
                if (found?.EntryId == null && mail.StoreType == 1 && folders!.Count == 1
                    && urlError is null or "FolderNotFound" or NoSuchMail or FoldersNotAllRead)
                {
                    found = Choose(
                        HitLocationTier.DelegateLeafName, asked,
                        there.Concat(FindInFoldersNamed(session, storeName!, mail.StoreEntryId, folders![0], asked, ref urlError)).ToList());
                }

                if (found != null)
                {
                    return found;
                }
            }

            string? fallbackError = "NoItemPathDisplay";
            if (ItemPathFallback.TryDerive(mail.ItemPathDisplay, out ItemPathFallback? fallback) && fallback != null)
            {
                HitLocationResult? found = Choose(
                    HitLocationTier.ItemPathDisplay, asked,
                    session.FindMails(fallback.StoreDisplayName, mail.StoreEntryId, fallback.FolderPath, asked, out fallbackError));
                if (found != null)
                {
                    return found;
                }
            }

            return Failed("url:" + urlError + " fallback:" + fallbackError);
        }

        /// <summary>The one mail that is certainly the hit's; a refusal that names them when some only can be; null when there is none.</summary>
        private static HitLocationResult? Choose(HitLocationTier tier, ComMailMarks asked, IReadOnlyList<ComMailCandidate> found)
        {
            if (found.Count == 0)
            {
                return null;
            }

            ComMailCandidate? mail = SameMail.Of(asked, found);
            return mail != null
                ? new HitLocationResult(tier, mail.EntryId, mail.StoreId, null)
                : Failed(ComErrorTokens.With(NotCertain, string.Join(",", found.Select(c => c.EntryId).Distinct(StringComparer.OrdinalIgnoreCase))));
        }

        private static HitLocationResult Failed(string error) => new HitLocationResult(HitLocationTier.Failed, null, null, error);

        /// <summary>The folders of this name in a mailbox, the ones nearest its top first; two folders can have one name.</summary>
        public static IReadOnlyList<IReadOnlyList<string>> PathsTo(ComFolderPathList tree, string leafName)
        {
            return (tree.Segments ?? Array.Empty<IReadOnlyList<string>>())
                .Where(names => names.Count > 0 && string.Equals(names[names.Count - 1], leafName, StringComparison.OrdinalIgnoreCase))
                .OrderBy(names => names.Count)
                .ToList();
        }

        /// <summary>
        /// The mails of every folder of this name in a shared mailbox, but the one right below its top, which was looked in already. The index
        /// files a mail in <c>Archive/Orders</c> under <c>Orders</c>, as if that stood right below the top.
        /// </summary>
        private static IReadOnlyList<ComMailCandidate> FindInFoldersNamed(
            IOutlookSession session, string storeDisplayName, string? storeEntryId, string leafName, ComMailMarks asked, ref string? error)
        {
            // A busy Outlook refuses some of the many calls of a walk, and the folder looked for can be the one it refused:
            // a name that is not among the folders of a walk that did not read them all is looked for again.
            IReadOnlyList<IReadOnlyList<string>> paths = Array.Empty<IReadOnlyList<string>>();
            bool notAllRead = true;
            for (int attempt = 0; attempt < DelegateLeafWalkAttempts && notAllRead && paths.Count == 0; attempt++)
            {
                if (attempt > 0)
                {
                    Thread.Sleep(DelegateLeafWalkRetryMs);
                }

                try
                {
                    ComFolderPathList tree = session.ListFolderPaths(storeDisplayName, storeEntryId, DelegateLeafWalkCap);
                    paths = PathsTo(tree, leafName);
                    notAllRead = tree.Incomplete;
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    notAllRead = true;
                }
            }

            List<ComMailCandidate> found = new List<ComMailCandidate>();
            foreach (IReadOnlyList<string> path in paths.Where(path => path.Count > 1))
            {
                found.AddRange(session.FindMails(storeDisplayName, storeEntryId, path, asked, out string? folderError));
                error = MoreInformative(error, folderError);
            }

            // Say WHICH shape of failure this was: the folder can be one that was not read, no folder of that name
            // anywhere, or a folder that exists but no longer holds the item.
            if (notAllRead)
            {
                error = FoldersNotAllRead;
            }
            else if (paths.Count == 0)
            {
                error = "FolderNotFound";
            }

            return found;
        }

        /// <summary>
        /// Of two reasons a hit was not found, the one worth keeping: "the folder exists, the item is
        /// not in it" - any reason but <c>FolderNotFound</c> - beats "no folder of that name", and a
        /// later such reason replaces an earlier one. Shared by the walk over the folders of one name and the one
        /// over every folder that shares a path (<see cref="OutlookComSession.FindMails"/>). Pure.
        /// </summary>
        public static string? MoreInformative(string? kept, string? candidate)
        {
            return candidate != null && !string.Equals(candidate, "FolderNotFound", StringComparison.Ordinal)
                ? candidate
                : kept;
        }

        /// <summary>
        /// Derives the COM store + folder path from the URL segments, applying the
        /// delegate rule (store-type 1: first folder segment is the delegate store).
        /// </summary>
        public static bool TryMapUrlTarget(IndexHit hit, out string? storeDisplayName, out IReadOnlyList<string>? folderPath)
        {
            storeDisplayName = null;
            folderPath = null;
            if (hit.StorePrefix == null || hit.StoreDisplayName == null)
            {
                return false;
            }

            if (hit.StoreType == 1)
            {
                if (hit.FolderSegments.Count == 0)
                {
                    return false;
                }

                storeDisplayName = hit.FolderSegments[0];
                List<string> rest = new List<string>();
                for (int i = 1; i < hit.FolderSegments.Count; i++)
                {
                    rest.Add(hit.FolderSegments[i]);
                }

                folderPath = rest;
                return true;
            }

            storeDisplayName = hit.StoreDisplayName;
            folderPath = hit.FolderSegments;
            return true;
        }

        /// <summary>The subject of a mail in the index; the name it is shown by for one without a subject of its own there.</summary>
        internal static string SubjectOf(IndexHit mail)
        {
            return mail.Subject
                ?? (ItemPathFallback.TryDerive(mail.ItemPathDisplay, out ItemPathFallback? fallback) ? fallback!.ItemDisplayName : string.Empty);
        }
    }
}
