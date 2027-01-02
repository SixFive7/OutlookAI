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

    /// <summary>What came of looking for the mail of a search hit.</summary>
    public sealed class HitLocationResult
    {
        internal HitLocationResult(HitLocationTier tier, string? entryId, string? storeId, string? error)
        {
            Tier = tier;
            EntryId = entryId;
            StoreId = storeId;
            Error = error;
        }

        /// <summary>The way that led to the mail.</summary>
        public HitLocationTier Tier { get; }

        /// <summary>The mail's own entry id in Outlook, which opens it; null when it was not located.</summary>
        public string? EntryId { get; }

        /// <summary>The store it stands in; null when that is not known.</summary>
        public string? StoreId { get; }

        /// <summary>Why it was not located, without a word of the mail (<see cref="LocateFailureAdvice"/>).</summary>
        public string? Error { get; }
    }

    /// <summary>
    /// Finds the mail a search hit stands for. In a data file, and in an IMAP mailbox by what is known of its file, the id in the
    /// hit's address opens it. A mailbox on Exchange refuses that id (0x80040107): there the mail is looked for in its folder, by
    /// everything the index says of it (<see cref="SameMail"/>). What only looks like it is not taken for it: the hit is refused,
    /// and the mails it could be are named.
    /// <para>
    /// A hit in a shared mailbox has the address of the user's own mailbox (store type /1/), and the id in it names that mailbox
    /// too, so such a hit is never opened by its id. The first folder in the address is the shared mailbox.
    /// </para>
    /// </summary>
    public static class HitLocator
    {
        /// <summary>The folder is there, and no mail in it has the hit's subject and time.</summary>
        public const string NoSuchMail = "NoSubjectTimeMatch";

        /// <summary>
        /// There are mails with the hit's subject and time, and none is certainly the one: there is more than one, or its size or
        /// sender is another than the index says. Written with their entry ids behind it (<see cref="ComErrorTokens.With"/>).
        /// </summary>
        public const string NotCertain = "NotCertain";

        /// <summary>The index has the attachment, and not the mail it is in.</summary>
        public const string MailNotInIndex = "MailNotInIndex";

        /// <summary>
        /// Outlook did not list every folder, so the one a hit names can still be there. <c>FolderNotFound</c> says that it is
        /// gone.
        /// </summary>
        public const string FoldersNotAllRead = "FoldersNotAllRead";

        /// <summary>What stands in the reason between that of the hit's address and that of System.ItemPathDisplay.</summary>
        internal const string SecondWay = " fallback:";

        /// <summary>
        /// The most folders read when a folder is looked for by its name alone: as many as for a search of it, because the two use
        /// one list.
        /// </summary>
        public const int DelegateLeafWalkCap = Services.MailService.FolderWalkAbsoluteCap;

        /// <summary>How often the folders are listed when not all of them were read.</summary>
        public const int DelegateLeafWalkAttempts = 3;

        /// <summary>The wait before they are listed again.</summary>
        public const int DelegateLeafWalkRetryMs = 400;

        /// <summary>
        /// Looks for the mail of a hit. <paramref name="mailOfAttachment"/> gives the index's entry of the mail an attachment is
        /// in, null when it has none: the attachment's own entry has a subject and a size of its own. It is asked only when the
        /// id does not open the mail. <paramref name="keptPaths"/> has the folders of the mailboxes that were listed for another hit
        /// or a search, and gets those that are listed for this one.
        /// </summary>
        public static HitLocationResult Locate(
            IOutlookSession session, IndexHit hit, Func<IndexHit?>? mailOfAttachment = null, FolderPathLists? keptPaths = null)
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

                // The store knows ids of this kind and has no mail with this one, so no other mail can be it.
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
                        there.Concat(FindInFoldersNamed(session, storeName!, mail.StoreEntryId, folders![0], asked, keptPaths, ref urlError)).ToList());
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

            return Failed("url:" + urlError + SecondWay + fallbackError);
        }

        /// <summary>
        /// The one mail that is certainly the hit's; a refusal that names the mails it can be; null when there is none.
        /// </summary>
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

        /// <summary>The folders of this name in a mailbox, those nearest to its top first.</summary>
        public static IReadOnlyList<IReadOnlyList<string>> PathsTo(ComFolderPathList tree, string leafName)
        {
            return tree.Segments
                .Where(names => names.Count > 0 && string.Equals(names[names.Count - 1], leafName, StringComparison.OrdinalIgnoreCase))
                .OrderBy(names => names.Count)
                .ToList();
        }

        /// <summary>
        /// The mails in every folder of this name in a shared mailbox, but for the one right below its top, which was looked in
        /// already. The index files a mail in <c>Archive/Orders</c> under <c>Orders</c>, as if that stood right below the top.
        /// </summary>
        private static IReadOnlyList<ComMailCandidate> FindInFoldersNamed(
            IOutlookSession session, string storeDisplayName, string? storeEntryId, string leafName, ComMailMarks asked,
            FolderPathLists? keptPaths, ref string? error)
        {
            // A mail that is in none of the folders known by now can be in a newer one, so then they are listed anew.
            if (keptPaths?.Of(storeDisplayName, storeEntryId) is { } kept)
            {
                List<ComMailCandidate> there = FindIn(session, storeDisplayName, storeEntryId, PathsTo(kept, leafName), asked, ref error);
                if (there.Count > 0)
                {
                    return there;
                }
            }

            // A busy Outlook refuses some of the many calls of a walk, and the folder looked for can be among them. So a name
            // that was not found is looked for again when not every folder was read.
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
                    keptPaths?.Keep(storeDisplayName, storeEntryId, tree);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    notAllRead = true;
                }
            }

            List<ComMailCandidate> found = FindIn(session, storeDisplayName, storeEntryId, paths, asked, ref error);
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

        /// <summary>The mails in those of these folders that do not stand right below the top of the mailbox.</summary>
        private static List<ComMailCandidate> FindIn(
            IOutlookSession session, string storeDisplayName, string? storeEntryId, IReadOnlyList<IReadOnlyList<string>> paths,
            ComMailMarks asked, ref string? error)
        {
            List<ComMailCandidate> found = new List<ComMailCandidate>();
            foreach (IReadOnlyList<string> path in paths.Where(path => path.Count > 1))
            {
                found.AddRange(session.FindMails(storeDisplayName, storeEntryId, path, asked, out string? folderError));
                error = MoreInformative(error, folderError);
            }

            return found;
        }

        /// <summary>
        /// Of two reasons a mail was not found, the one to keep: the later one, unless it is <c>FolderNotFound</c>. That a folder
        /// is there and the mail is not in it says more.
        /// </summary>
        public static string? MoreInformative(string? kept, string? candidate)
        {
            return candidate != null && !string.Equals(candidate, "FolderNotFound", StringComparison.Ordinal)
                ? candidate
                : kept;
        }

        /// <summary>
        /// The mailbox and the folder that a hit's address names. In a hit of a shared mailbox (store type 1) the first folder is
        /// the mailbox.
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
