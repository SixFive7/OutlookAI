using System;
using System.Threading;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    /// <summary>Which mapping path located an index hit as an openable Outlook item.</summary>
    public enum HitLocationTier
    {
        /// <summary>Not located.</summary>
        Failed = 0,

        /// <summary>Located via the item URL's store/type/folder segments (primary path).</summary>
        UrlSegments = 1,

        /// <summary>Located via the System.ItemPathDisplay-derived path (fallback path).</summary>
        ItemPathDisplay = 2,

        /// <summary>
        /// Delegate hit resolved by matching the FLAT index leaf name against the real
        /// (nested) COM folder tree - the delegate namespace drops every intermediate
        /// folder, so the URL path alone addresses nothing.
        /// </summary>
        DelegateLeafName = 3,
    }

    /// <summary>Outcome of locating one index hit through COM.</summary>
    public sealed class HitLocationResult
    {
        public HitLocationResult(HitLocationTier tier, ComOpenResult? located, string? storeDisplayName, string? error)
        {
            Tier = tier;
            Located = located;
            StoreDisplayName = storeDisplayName;
            Error = error;
        }

        /// <summary>Mapping path that succeeded (or Failed).</summary>
        public HitLocationTier Tier { get; }

        /// <summary>Snapshot of the located item; its EntryId is the REAL long-form COM EntryID.</summary>
        public ComOpenResult? Located { get; }

        /// <summary>COM store display name the item was located in.</summary>
        public string? StoreDisplayName { get; }

        /// <summary>Content-free error description when location failed.</summary>
        public string? Error { get; }
    }

    /// <summary>
    /// Maps a SystemIndex hit to an openable Outlook item. PHASE-1 DISCOVERY (this
    /// machine, all stores cached Exchange incl. delegates): the 24-byte id decoded from
    /// the index URL is the OST-internal short id, while the object model exposes 70-byte
    /// Exchange-style EntryIDs (same 16-byte store UID at bytes 4..19, then folder/message
    /// database GUIDs + counters) - Namespace.GetItemFromID rejects the short form with
    /// 0x80040107 (MAPI_E_INVALID_ENTRYID) in every store. The decode therefore
    /// identifies the STORE (UID match confirmed) but items are located via the narrow
    /// folder probe the v3.MD section-4 fallback prescribes: walk the folder path from
    /// the URL segments (or from ItemPathDisplay) and restrict on Subject plus a
    /// ReceivedTime tolerance. Returned items carry the real EntryID for direct
    /// GetItemFromID use afterwards.
    ///
    /// Delegate-store hits (URL store-type segment /1/) live in the OWNER account's URL
    /// subtree, but the item resides in the delegate's own COM store whose display name
    /// is the first folder segment.
    /// </summary>
    public static class HitLocator
    {
        /// <summary>Locates a hit; tries the URL-segment path first, then ItemPathDisplay.</summary>
        public static HitLocationResult Locate(IOutlookSession session, IndexHit hit, int toleranceSeconds = 120)
        {
            if (session == null)
            {
                throw new ArgumentNullException(nameof(session));
            }

            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            string lookupSubject = DeriveLookupSubject(hit);

            string? urlError = null;
            if (TryMapUrlTarget(hit, out string? storeName, out IReadOnlyList<string>? folders))
            {
                ComOpenResult? located = session.TryResolveByPath(
                    storeName!,
                    folders!,
                    lookupSubject,
                    hit.DateReceivedUtc,
                    out urlError,
                    toleranceSeconds);
                if (located != null)
                {
                    return new HitLocationResult(HitLocationTier.UrlSegments, located, storeName, null);
                }

                // The delegate index namespace is FLAT (D42): an item in the delegate's
                // 'Archive/AliExpress' is indexed as '<host>/1/<delegate>/AliExpress', so
                // walking that path from the delegate store root finds nothing and EVERY
                // delegate hit in a nested folder was unopenable - read, save_attachment,
                // open_in_outlook and the thread COM fallback all failed with
                // FolderNotFound. Resolve the flat leaf against the real COM tree instead.
                if (hit.StoreType == 1 && folders!.Count == 1 && urlError is "FolderNotFound" or FoldersNotAllRead)
                {
                    ComOpenResult? viaLeaf = TryResolveDelegateLeaf(
                        session, storeName!, folders[0], lookupSubject, hit, toleranceSeconds, ref urlError);
                    if (viaLeaf != null)
                    {
                        return new HitLocationResult(HitLocationTier.DelegateLeafName, viaLeaf, storeName, null);
                    }
                }
            }
            else
            {
                urlError = "UrlNotParsable";
            }

            if (ItemPathFallback.TryDerive(hit.ItemPathDisplay, out ItemPathFallback? fallback) && fallback != null)
            {
                ComOpenResult? located = session.TryResolveByPath(
                    fallback.StoreDisplayName,
                    fallback.FolderPath,
                    lookupSubject,
                    hit.DateReceivedUtc,
                    out string? fallbackError,
                    toleranceSeconds);
                if (located != null)
                {
                    return new HitLocationResult(HitLocationTier.ItemPathDisplay, located, fallback.StoreDisplayName, null);
                }

                return new HitLocationResult(
                    HitLocationTier.Failed, null, null, $"url:{urlError} fallback:{fallbackError}");
            }

            return new HitLocationResult(HitLocationTier.Failed, null, null, $"url:{urlError} fallback:NoItemPathDisplay");
        }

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

        /// <summary>The folders of this name in a mailbox, the ones nearest its top first; two folders can have one name.</summary>
        public static IReadOnlyList<IReadOnlyList<string>> PathsTo(ComFolderPathList tree, string leafName)
        {
            return (tree.Segments ?? Array.Empty<IReadOnlyList<string>>())
                .Where(names => names.Count > 0 && string.Equals(names[names.Count - 1], leafName, StringComparison.OrdinalIgnoreCase))
                .OrderBy(names => names.Count)
                .ToList();
        }

        private static ComOpenResult? TryResolveDelegateLeaf(
            IOutlookSession session,
            string storeDisplayName,
            string leafName,
            string lookupSubject,
            IndexHit hit,
            int toleranceSeconds,
            ref string? error)
        {
            // A busy Outlook refuses some of the many calls of a walk, and the folder looked for can be the one it refused:
            // a name that is not among the folders of a walk that did not read them all is looked for again.
            IReadOnlyList<IReadOnlyList<string>> candidates = Array.Empty<IReadOnlyList<string>>();
            bool notAllRead = true;
            for (int attempt = 0; attempt < DelegateLeafWalkAttempts && notAllRead && candidates.Count == 0; attempt++)
            {
                if (attempt > 0)
                {
                    Thread.Sleep(DelegateLeafWalkRetryMs);
                }

                try
                {
                    ComFolderPathList tree = session.ListFolderPaths(storeDisplayName, DelegateLeafWalkCap);
                    candidates = PathsTo(tree, leafName);
                    notAllRead = tree.Incomplete;
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    notAllRead = true;
                }
            }

            foreach (IReadOnlyList<string> candidate in candidates)
            {
                if (candidate.Count <= 1)
                {
                    continue; // The flat path itself - already tried and failed.
                }

                ComOpenResult? located = session.TryResolveByPath(
                    storeDisplayName, candidate, lookupSubject, hit.DateReceivedUtc, out string? leafError, toleranceSeconds);
                if (located != null)
                {
                    return located;
                }

                error = MoreInformative(error, leafError);
            }

            // Say WHICH shape of failure this was: the folder can be one that was not read, no folder of that name
            // anywhere, or a folder that exists but no longer holds the item.
            if (notAllRead)
            {
                error = FoldersNotAllRead;
            }
            else if (candidates.Count == 0)
            {
                error = "FolderNotFound";
            }

            return null;
        }

        /// <summary>
        /// Seconds apart below which an item's time IS its index row's - the probe stops there instead of
        /// looking for a closer one. Outlook's times carry fractions of a second, and items made in one batch
        /// sit tenths of a second apart (the test account's holiday appointments, measured on the Exchange
        /// guest 2026-11-18), so "within the tolerance" alone can name the wrong one of them.
        /// </summary>
        public const double ExactMatchSeconds = 0.05;

        /// <summary>
        /// The instant an item is matched on against its index row's <c>System.Message.DateReceived</c>: its
        /// <c>ReceivedTime</c> when it has one, else its <c>CreationTime</c>. The index files an appointment's
        /// and a task's creation time in that column (measured, Q98 (f), and for the Exchange guest's holiday
        /// appointments on 2026-11-18, within a second), and since gap B3 the index tier returns such items -
        /// which the locator could not open, because it compared their ReceivedTime, which they do not have.
        /// Pure.
        /// </summary>
        public static DateTime? IndexTimeOf(DateTime? receivedLocal, DateTime? creationLocal)
        {
            return receivedLocal ?? creationLocal;
        }

        /// <summary>
        /// How far an Outlook time (local wall clock) is from an index time (UTC), in seconds: the nearer of
        /// the two readings <see cref="OutlookComSession.ReceivedTimeMatches"/> accepts - the time as local,
        /// and as UTC already. Null when Outlook gave no time. Pure.
        /// </summary>
        public static double? SecondsApart(DateTime? comLocal, DateTime indexUtc)
        {
            return SecondsApart(comLocal, indexUtc, TimeZoneInfo.Local);
        }

        /// <summary>
        /// <see cref="SecondsApart(DateTime?, DateTime)"/> with the zone the Outlook time is read in passed in, so a
        /// test can hold it still; the product passes <see cref="TimeZoneInfo.Local"/> and nothing else. The local
        /// reading is <see cref="ComDateValue.FromItemValue(DateTime?, TimeZoneInfo)"/>'s.
        /// </summary>
        public static double? SecondsApart(DateTime? comLocal, DateTime indexUtc, TimeZoneInfo localZone)
        {
            if (localZone == null)
            {
                throw new ArgumentNullException(nameof(localZone));
            }

            if (!comLocal.HasValue)
            {
                return null;
            }

            DateTime wallTime = DateTime.SpecifyKind(comLocal.Value, DateTimeKind.Unspecified);
            double asLocal = Math.Abs((ComDateValue.FromItemValue(wallTime, localZone)!.Value - indexUtc).TotalSeconds);
            double asUtc = Math.Abs((DateTime.SpecifyKind(wallTime, DateTimeKind.Utc) - indexUtc).TotalSeconds);
            return Math.Min(asLocal, asUtc);
        }

        /// <summary>
        /// Of two reasons a hit was not found, the one worth keeping: "the folder exists, the item is
        /// not in it" - any reason but <c>FolderNotFound</c> - beats "no folder of that name", and a
        /// later such reason replaces an earlier one. Shared by the delegate leaf walk and the walk
        /// over every folder that shares a path (<see cref="OutlookComSession.TryResolveByPath"/>). Pure.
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

        /// <summary>
        /// The subject to probe folders with. For message hits this is System.Subject.
        /// Attachment (document) entries carry COMBINED display strings (probed live):
        /// System.Subject = "&lt;filename&gt; (&lt;parent subject&gt;)" and the
        /// ItemPathDisplay tail = "&lt;parent subject&gt; : &lt;filename&gt;" - the parent
        /// subject is recovered by stripping those decorations.
        /// </summary>
        public static string DeriveLookupSubject(IndexHit hit)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            if (hit.IsAttachmentHit && !string.IsNullOrEmpty(hit.AttachmentFileName))
            {
                string fileName = hit.AttachmentFileName!;

                if (ItemPathFallback.TryDerive(hit.ItemPathDisplay, out ItemPathFallback? pathFallback)
                    && pathFallback != null)
                {
                    string suffix = " : " + fileName;
                    string tail = pathFallback.ItemDisplayName;
                    if (tail.Length > suffix.Length && tail.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                    {
                        return tail.Substring(0, tail.Length - suffix.Length);
                    }
                }

                if (hit.Subject != null)
                {
                    string prefix = fileName + " (";
                    if (hit.Subject.Length > prefix.Length + 1
                        && hit.Subject.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                        && hit.Subject.EndsWith(")", StringComparison.Ordinal))
                    {
                        return hit.Subject.Substring(prefix.Length, hit.Subject.Length - prefix.Length - 1);
                    }
                }
            }

            if (hit.Subject != null)
            {
                return hit.Subject;
            }

            if (ItemPathFallback.TryDerive(hit.ItemPathDisplay, out ItemPathFallback? fallback) && fallback != null)
            {
                return fallback.ItemDisplayName;
            }

            return string.Empty;
        }
    }
}
