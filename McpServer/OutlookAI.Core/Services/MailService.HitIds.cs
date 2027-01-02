// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>The ids hits are handed out under, and how an id leads back to its mail.</summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// One call to Outlook for an item in the mailbox <paramref name="storeId"/>, or in none that is known. Null when it
        /// failed, for the reason in <paramref name="error"/>.
        /// </summary>
        private delegate T? CallForItem<out T>(string? storeId, out string? error)
            where T : class;

        /// <summary>
        /// Makes a call for an item, and where its mailbox is not known makes it again in each mailbox in turn, until the item
        /// opens (<see cref="ComErrorTokens.ItemNotFound"/>). The first mailbox that opens it has the last word, also when it
        /// refuses or fails then: the call can have saved a draft or a file, shown a window or attached something, and the next
        /// mailbox would do that again.
        /// </summary>
        private T? InItsMailbox<T>(IOutlookSession session, string? storeId, CallForItem<T> call, out string? error)
            where T : class
        {
            static bool DidNotOpen(T? result, string? error) => result == null && error == ComErrorTokens.ItemNotFound;

            T? result = call(storeId, out error);
            if (storeId == null && DidNotOpen(result, error))
            {
                foreach (ComStoreDetail store in GetStoreDetails(session))
                {
                    result = call(store.StoreId, out error);
                    if (!DidNotOpen(result, error))
                    {
                        break;
                    }
                }
            }

            return result;
        }

        private HitSummary RegisterIndexHit(IndexHit hit, int snippetChars)
        {
            string hitId = NextHitId();
            _hits[hitId] = new CachedHit { IndexHit = hit, ConversationId = hit.ConversationId };
            string? snippet = hit.AutoSummary;

            // Half of what is kept of a hit, which stays as long as the server runs, and nothing reads it again.
            hit.AutoSummary = null;
            if (snippet != null)
            {
                snippet = snippetChars == 0 ? null : TextCut.Start(snippet, snippetChars);
            }

            return new HitSummary
            {
                Id = hitId,
                Source = "index",
                Subject = hit.Subject,
                FromName = hit.FromName,
                FromAddress = hit.FromAddress,
                ReceivedUtc = hit.DateReceivedUtc,
                Store = FreshMerge.ResolveHitStore(hit),

                // The EntryID in the address of a hit in a shared mailbox names the mailbox of its owner.
                StoreId = hit.StoreType == 1 ? hit.StoreId : OutlookIds.StoreIdOfEntryId(hit.EntryIdHex),
                Folder = DescribeHitFolder(hit),
                Snippet = snippet,
                SizeBytes = hit.SizeBytes,
                IsRead = hit.IsRead,
                HasAttachments = hit.HasAttachments,
                IsAttachmentHit = hit.IsAttachmentHit,
                AttachmentFileName = hit.AttachmentFileName,
                ConversationId = hit.ConversationId,
                // Only when this is no ordinary mail. The index does not open the item, so this is its kind
                // (System.Kind), marked as such.
                ItemClass = MailItemAdmission.DescribeIndexRowClass(hit.Kinds, hit.IsAttachmentHit),
            };
        }

        private HitSummary RegisterLiveHit(ComMailBrief item, int snippetChars, string source = "live")
        {
            string hitId = NextHitId();
            _hits[hitId] = new CachedHit
            {
                ConversationId = item.ConversationId,
                WaitsToBeSent = WaitsToBeSent(item),
                LocatedEntryId = item.EntryId,
                LocatedStoreId = item.StoreId,
                LocatedVia = source == "live" ? "sweep" : "conversation",
            };

            string? snippet = null;
            if (snippetChars > 0 && item.Body != null)
            {
                snippet = TextCut.Start(item.Body.Replace("\r", " ").Replace("\n", " ").Trim(), snippetChars);
            }

            return new HitSummary
            {
                Id = hitId,
                Source = source,
                Subject = item.Subject,
                FromName = item.SenderName,
                FromAddress = item.SenderAddress,
                ReceivedUtc = item.ReceivedTime,
                Store = item.StoreDisplayName,
                StoreId = OutlookIds.StoreIdOfEntryId(item.FolderEntryId ?? item.EntryId),

                // The whole path in the mailbox, as for a hit of the index; the bare name only where the path is not
                // known.
                Folder = item.FolderPath ?? item.FolderName,
                FolderId = OutlookIds.FolderIdFromEntryId(item.FolderEntryId),
                FolderKind = item.FolderKind,
                Snippet = snippet,
                SizeBytes = item.SizeBytes,
                IsRead = item.IsRead,
                HasAttachments = item.HasAttachments,
                IsAttachmentHit = false,
                ConversationId = item.ConversationId,
                // Only when this is no ordinary mail. Outlook opened the item, so this is its real class.
                ItemClass = MailItemAdmission.DescribeComItemClass(item.MessageClass),
            };
        }

        /// <summary>The index's own entry of the mail an attachment is in; null when it has none, or no longer.</summary>
        private IndexHit? MailOf(IndexHit attachment)
        {
            if (attachment.StorePrefix == null || attachment.ParentItemUrl == null)
            {
                return null;
            }

            IndexHit? mail;
            try
            {
                mail = _index.FindItem(attachment.StorePrefix, attachment.ParentItemUrl, SearchIndexTimeoutSeconds);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // An error of its own: this runs inside a call to Outlook, which would take one of the index for an
                // Outlook that went away.
                throw new InvalidOperationException(
                    "The search index did not say which mail this attachment is in (" + ex.GetType().Name + "). Check outlook_health and retry.");
            }

            if (mail != null)
            {
                mail.StoreDisplayName = attachment.StoreDisplayName;
                mail.StoreEntryId = attachment.StoreEntryId;
                mail.StoreId = attachment.StoreId;
            }

            return mail;
        }

        /// <param name="budgetMs">The time finding the mail of a hit may take, for a caller with a time of its own; null for that of any call.</param>
        private (string EntryId, string? StoreId, string? LocatedVia, long LocateMs, string? HitId) ResolveToEntryId(string id, int? budgetMs = null)
        {
            if (_hits.TryGetValue(id, out CachedHit? cached))
            {
                if (cached.LocatedEntryId != null)
                {
                    // Outlook is not asked. What is reported is how this call found the mail; LocatedVia keeps how it
                    // was found first.
                    return (cached.LocatedEntryId, cached.LocatedStoreId, "cached", 0, id);
                }

                // Looked up only now, because it takes about 2 s for a hit.
                IndexHit hit = cached.IndexHit
                    ?? throw new InvalidOperationException("Hit cache entry is unlocatable.");
                Stopwatch stopwatch = Stopwatch.StartNew();
                FolderPathLists keptPaths = _folderPaths;
                HitLocationResult Locate(IOutlookSession s) => HitLocator.Locate(s, hit, () => MailOf(hit), keptPaths);
                HitLocationResult location = budgetMs.HasValue
                    ? _gateway.Run(Locate, budgetMs.Value, allowConnectFloor: true)
                    : _gateway.Run(Locate);
                stopwatch.Stop();
                if (location.EntryId == null)
                {
                    // What helps depends on the reason: for a folder that is gone, a new search gives the same hit
                    // again.
                    throw new InvalidOperationException(LocateFailureAdvice.Describe(location.Error));
                }

                // The mailbox it was found in. Null when Outlook did not say; then a later call looks in each mailbox,
                // as for a bare EntryID.
                string? storeId = string.IsNullOrEmpty(location.StoreId) ? null : location.StoreId;

                cached.LocatedEntryId = location.EntryId;
                cached.LocatedStoreId = storeId;
                cached.LocatedVia = location.Tier switch
                {
                    HitLocationTier.EntryId => "entryId",
                    HitLocationTier.UrlSegments => "urlSegments",
                    HitLocationTier.DelegateLeafName => "delegateLeafName",
                    _ => "itemPathDisplay",
                };
                return (cached.LocatedEntryId, storeId, cached.LocatedVia, stopwatch.ElapsedMilliseconds, id);
            }

            // An EntryID. Anything of this length that is hex goes to Outlook, which says whether it opens. Most are
            // far longer.
            if (id.Length >= MinRawEntryIdHexChars && id.Length % 2 == 0 && Hex.IsAllDigits(id))
            {
                return (id, null, "directEntryId", 0, null);
            }

            throw new ArgumentException(
                "Unknown id '" + id + "'. Pass the id of a hit this mail server gave, or a full EntryID in hex. An id from another chat, or "
                + "from before the mail server was started again, is not known here: search again for a fresh one.");
        }

        private string NextHitId()
        {
            int n = System.Threading.Interlocked.Increment(ref _hitIdsGiven);
            return _hitIdsBeginWith + n.ToString(CultureInfo.InvariantCulture);
        }

        private static string? DescribeHitFolder(IndexHit hit)
        {
            if (hit.StoreType == 1 && hit.FolderSegments.Count > 1)
            {
                return string.Join("/", hit.FolderSegments.Skip(1));
            }

            return hit.FolderSegments.Count > 0 ? string.Join("/", hit.FolderSegments) : null;
        }

        private sealed class CachedHit
        {
            /// <summary>
            /// The index's entry; null for a mail that was read from Outlook. Of that only what is below is kept: a hit
            /// stays as long as the server runs, and the mail's text can be half a million characters.
            /// </summary>
            public IndexHit? IndexHit { get; set; }

            public string? ConversationId { get; set; }

            /// <summary>Whether it stood in the Outbox.</summary>
            public bool WaitsToBeSent { get; set; }

            public string? LocatedEntryId { get; set; }

            public string? LocatedStoreId { get; set; }

            public string? LocatedVia { get; set; }
        }
    }
}
