// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Com
{
    // The check for new mail: it reads the newest mail of folders from Outlook itself.
    public sealed partial class OutlookComSession
    {
        // 6 = olFolderInbox, 5 = olFolderSentMail, 3 = olFolderDeletedItems, 23 = olFolderJunk. Above the kinds, which are
        // read from it when the class is set up.
        internal static readonly IReadOnlyList<(int FolderId, string Kind)> DefaultSweepFolders = new[]
        {
            (6, "inbox"), (5, "sent"), (3, "deleted"), (23, "junk"), (SpecialFolders.OlFolderOutbox, WholeSweptFolderKind),
            (SpecialFolders.OlFolderDrafts, DraftsFolderKind),
        };

        /// <summary>
        /// The folders a check for new mail covers when no folder was asked for. Mail arrives in Inbox, Sent Items,
        /// Deleted Items and Junk Email without anybody moving it. Outbox and Drafts are read whole
        /// (<see cref="IsReadWhole"/>). To search another folder for new mail, search in that folder.
        /// <para>
        /// Not every folder of the mailbox: opening one takes about 10 ms, so a whole mailbox would add seconds to each
        /// search.
        /// </para>
        /// </summary>
        public static readonly IReadOnlyList<string> DefaultSweepFolderKinds = DefaultSweepFolders.Select(f => f.Kind).ToArray();

        /// <summary>
        /// How many folders a check of one folder and those below it opens at most (<see cref="ScopedSweepBound"/>).
        /// Each takes about 10 ms.
        /// </summary>
        public const int MaxScopedSweepFolders = 40;

        /// <summary>
        /// How many characters of one mail's text go to the server process. What is longer is cut, and the mail is
        /// marked <see cref="ComMailBrief.BodyTruncated"/>.
        /// <para>
        /// The answer for all folders together is one message to the server process, of at most
        /// <c>ComHostProtocol.MaxFrameBytes</c>. <see cref="SweepBodyBytesBudget"/> keeps it below that. This limit
        /// keeps one enormous mail from using up what the other mails need.
        /// </para>
        /// <para>
        /// Nobody reads these texts: the search looks for its words in them. A word behind the cut is not found, so a
        /// mail that was cut and did not match keeps the search from answering until the index has that mail. The
        /// number is that of <c>MailService.BodyCharsCap</c>, the longest text that <c>read</c> gives in one call; a
        /// long thread has about 80,000 characters.
        /// </para>
        /// </summary>
        public const int SweepBodyCharsCap = 500_000;

        /// <summary>
        /// How many bytes the texts of all mails in one answer may take. When they are used up, the mails that follow
        /// carry less text or none, and are marked <see cref="ComMailBrief.BodyTruncated"/>.
        /// <para>
        /// It is half of <c>ComHostProtocol.MaxFrameBytes</c>, which a test holds because Core cannot see that
        /// assembly. The other half is for the ids, subject, sender and folder of each mail, 1 to 2 KB a mail.
        /// <see cref="SweepBodyCharsCap"/> alone cannot keep the answer small enough, because nothing limits the number
        /// of mailboxes in a profile.
        /// </para>
        /// <para>
        /// It counts bytes because the message writes each character outside ASCII as <c>\uXXXX</c>, six bytes. A
        /// mailbox of 20,000 mails that is not in the index gave 10.2 MB for 758 mails, so five of those would fill a
        /// message.
        /// </para>
        /// </summary>
        public const long SweepBodyBytesBudget = 32L * 1024 * 1024;

        /// <summary>
        /// The most bytes that <paramref name="text"/> can take in a message to the server process. It may be too high,
        /// never too low: too low, and a message could come out larger than may be sent.
        /// <para>
        /// The JSON encoder writes ASCII letters, digits and spaces as they are and most other characters as
        /// <c>\uXXXX</c>, so this counts 1 for the first and 6 for all others. The encoder leaves some more characters
        /// alone; counting those as 6 stays safe when a later version escapes them.
        /// </para>
        /// </summary>
        public static long EncodedBodyByteCeiling(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return 0;
            }

            long bytes = 0;
            for (int i = 0; i < text!.Length; i++)
            {
                bytes += EncodedCharByteCeiling(text[i]);
            }

            return bytes;
        }

        /// <summary>
        /// The most bytes one character can take in a JSON string (<see cref="EncodedBodyByteCeiling"/>).
        /// </summary>
        private static int EncodedCharByteCeiling(char c)
        {
            bool plainAscii = (c >= 'a' && c <= 'z')
                || (c >= 'A' && c <= 'Z')
                || (c >= '0' && c <= '9')
                || c == ' ';
            return plainAscii ? 1 : 6;
        }

        /// <summary>
        /// Cuts the text of one mail to what <see cref="SweepBodyCharsCap"/> and the bytes that are left allow.
        /// <paramref name="truncated"/> says whether anything was cut off.
        /// </summary>
        public static string? CapSweepBody(
            string? body, long bytesRemaining, out long bytesSpent, out bool truncated)
        {
            bytesSpent = 0;
            truncated = false;
            if (string.IsNullOrEmpty(body))
            {
                return body;
            }

            int limit = Math.Min(body!.Length, SweepBodyCharsCap);
            long spent = 0;
            int kept = 0;
            while (kept < limit)
            {
                long cost = EncodedCharByteCeiling(body[kept]);
                if (spent + cost > bytesRemaining)
                {
                    break;
                }

                spent += cost;
                kept++;
            }

            bytesSpent = spent;
            truncated = kept < body.Length;
            return TextCut.Start(body, kept);
        }

        /// <summary>Whether the time for the whole check is up. A budget of 0 or less means no limit.</summary>
        public static bool SweepBudgetSpent(int timeBudgetMs, long elapsedMilliseconds)
        {
            return timeBudgetMs > 0 && elapsedMilliseconds > timeBudgetMs;
        }

        /// <summary>What a store answered when it was asked for one of its default folders.</summary>
        public enum DefaultFolderResolution
        {
            /// <summary>The folder opened.</summary>
            Resolved = 0,

            /// <summary>
            /// The store has no such folder, for example a data file without Junk Email. Nothing can be missing from
            /// the answer.
            /// </summary>
            Absent = 1,

            /// <summary>
            /// The store has the folder and did not give it, so mail in it can be missing from the answer.
            /// </summary>
            Unreadable = 2,
        }

        /// <summary>
        /// What one answer of <c>Store.GetDefaultFolder</c> means. Microsoft documents that it returns null when the
        /// store has no such folder, so null is <see cref="DefaultFolderResolution.Absent"/>, and
        /// <paramref name="failure"/>, the exception the call threw, is
        /// <see cref="DefaultFolderResolution.Unreadable"/>.
        /// <para>
        /// An error never counts as "no such folder", also when its code looks like "not found": a folder whose mail is
        /// missing from the answer would then go unmentioned.
        /// </para>
        /// <para>
        /// In a data file <c>GetDefaultFolder</c> can make the folder it is asked for. So whoever only reads asks
        /// <see cref="SpecialFolders.Resolve"/>, which makes the call only where that cannot happen.
        /// </para>
        /// </summary>
        public static DefaultFolderResolution ClassifyDefaultFolder(object? folder, Exception? failure)
        {
            if (failure != null)
            {
                return DefaultFolderResolution.Unreadable;
            }

            return folder == null ? DefaultFolderResolution.Absent : DefaultFolderResolution.Resolved;
        }

        /// <summary>
        /// Finds one of a store's default folders without making it (<see cref="SpecialFolders.Resolve"/>).
        /// <paramref name="folder"/> is set only for <see cref="DefaultFolderResolution.Resolved"/>, and the caller
        /// releases it. Runs on the STA thread.
        /// </summary>
        private static DefaultFolderResolution ResolveDefaultFolder(ISpecialFolderStore store, int olDefaultFolderId, out object? folder)
        {
            return SpecialFolders.Resolve(store, olDefaultFolderId, out folder, out _);
        }

        /// <summary>
        /// The check for new mail: gives the mails in the folders of a search that came in or were sent at or after a
        /// moment, with the EntryIDs by which they open. Texts are read only with <paramref name="includeBodies"/>, and
        /// <paramref name="perFolderCap"/> mails of each folder at most.
        /// <para>
        /// With <paramref name="folderEntryId"/> it covers that folder and, with <paramref name="includeSubfolders"/>,
        /// those below it, because a search of the index covers them too. Without it, it covers
        /// <see cref="DefaultSweepFolderKinds"/> in every store, or in <paramref name="onlyStore"/>. Stores are told
        /// apart by entry id, because two can have the same name.
        /// </para>
        /// <para>
        /// Each store has its own moment in <paramref name="perStoreSinceUtc"/>, by its entry id;
        /// <paramref name="sinceUtc"/> is for a store without one. The index can be days further with one store than
        /// with another.
        /// </para>
        /// <para>
        /// A folder or store that does not open throws nothing and is counted as skipped. A default folder that the
        /// store does not have is counted apart, in <see cref="ComSweepResult.FoldersAbsent"/>, because no mail can be
        /// missing from it (<see cref="ClassifyDefaultFolder"/>).
        /// </para>
        /// </summary>
        public ComSweepResult SweepFoldersNewerThan(
            DateTime sinceUtc,
            int perFolderCap,
            bool includeBodies,
            SweptStore? onlyStore,
            bool includeSubfolders = true,
            IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc = null,
            int timeBudgetMs = 0,
            string? folderEntryId = null,
            IReadOnlyCollection<string>? leaveOut = null)
        {
            EnsureNotDisposed();
            if (perFolderCap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(perFolderCap));
            }

            IReadOnlyDictionary<string, DateTime> windows = NormalizeSweepWindows(perStoreSinceUtc);
            bool Covers(string storeId) =>
                onlyStore != null ? onlyStore.Is(storeId) : leaveOut == null || !leaveOut.Contains(storeId, StringComparer.OrdinalIgnoreCase);

            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                SweepTally tally = new SweepTally(timeBudgetMs);
                List<ComMailBrief> items = new List<ComMailBrief>();
                List<string> sweptFolders = new List<string>();
                int skipped = 0;

                // Only counted for the default folders. A folder that was asked for and does not open is a skipped one.
                int absent = 0;

                if (!string.IsNullOrEmpty(folderEntryId))
                {
                    SweepScopedFolderById(
                        ns, folderEntryId!, windows, sinceUtc, perFolderCap, includeBodies,
                        includeSubfolders, items, sweptFolders, ref skipped, tally);
                    return BuildSweepResult(
                        tally,
                        items,
                        sweptFolders,
                        foldersSkipped: skipped,
                        foldersAbsent: 0);
                }

                object stores = ns.Stores;
                try
                {
                    using HeldStores held = HoldStoreEntries(stores);
                    IReadOnlyDictionary<int, IReadOnlyDictionary<int, DefaultFolder>> known = DefaultFoldersOf(held, windows, Covers, timeBudgetMs);

                    // Of a mailbox that is in the profile twice, one entry is read (StoreTwins). The other has the same
                    // mail.
                    for (int k = 0; k < held.Entries.Count; k++)
                    {
                        if (held.KeptEntryOf[k] >= 0)
                        {
                            continue;
                        }

                        ComStoreDetail entry = held.Entries[k];
                        if (entry.OpenFailure != null)
                        {
                            // Its folders count as skipped, and the search refuses for such a store by itself
                            // (MailboxObstacle.NotOpened). When one store was asked for, this is not that one.
                            if (onlyStore == null)
                            {
                                skipped += DefaultSweepFolders.Count;
                            }

                            continue;
                        }

                        dynamic store = held.Objects[k]!;

                        string storeName = entry.DisplayName;
                        string storeId = entry.StoreId;

                        if (!Covers(storeId))
                        {
                            // A store whose id did not read cannot be told from the one asked for. Reading it could
                            // answer with another mailbox's mail.
                            continue;
                        }

                        // Taken out again when Drafts is read, or turns out not to exist.
                        tally.DraftsNotRead.Add(storeId);

                        // Also checked for each store: in a large profile the time can run out in the first one.
                        if (tally.CheckSweepDeadline())
                        {
                            continue;
                        }

                        // Made once for each store, so that its type is read once. It does not own the store.
                        ISpecialFolderStore special = new ComSpecialFolderStore((object)store, (object)ns, storeId);

                        foreach ((int folderId, string folderKind) in DefaultSweepFolders)
                        {
                            // Stop between two folders and keep what was read. The time limit around this call would
                            // end the whole process and lose all of it.
                            if (tally.CheckSweepDeadline())
                            {
                                break;
                            }

                            DefaultFolder? own = known.TryGetValue(k, out IReadOnlyDictionary<int, DefaultFolder>? itsOwn)
                                && itsOwn.TryGetValue(folderId, out DefaultFolder? said) ? said : null;
                            if (own?.Items == 0)
                            {
                                AddEmptyFolder(own, folderKind, storeName, storeId, sweptFolders, tally);
                                continue;
                            }

                            object? folder = null;
                            try
                            {
                                folder = own == null ? null : TryGetFolder(ns, own.EntryId, storeId);
                                DefaultFolderResolution resolution = folder != null
                                    ? DefaultFolderResolution.Resolved
                                    : ResolveDefaultFolder(special, folderId, out folder);
                                if (folderKind == DraftsFolderKind
                                    && (resolution == DefaultFolderResolution.Absent
                                        || (resolution == DefaultFolderResolution.Unreadable && entry.ExchangeStoreType is StoreTypes.DelegateMailbox or StoreTypes.PublicFolders)))
                                {
                                    tally.DraftsNotRead.Remove(storeId);
                                }

                                if (resolution == DefaultFolderResolution.Absent)
                                {
                                    // No mail can be missing from a folder that does not exist.
                                    absent++;
                                    continue;
                                }

                                if (resolution == DefaultFolderResolution.Unreadable)
                                {
                                    // The folder exists, so mail in it can be missing from the answer.
                                    skipped++;
                                    continue;
                                }

                                string label = own != null ? storeName + "/" + own.Name : DescribeSweptFolder(storeName, folder!, folderKind);
                                SweepOutcome outcome = SweepFolder(
                                    ns, folder!, storeName, storeId, folderKind, null, own,
                                    WindowFor(windows, storeId, sinceUtc), perFolderCap, includeBodies, items,
                                    tally,
                                    out int rowsUnreadable,
                                    out bool sortRefused);
                                tally.SortRefused = AddSortRefusal(tally.SortRefused, sortRefused);

                                // Counted for a folder that failed too: it can have lost rows before it did.
                                tally.RowsUnreadable += rowsUnreadable;
                                if (outcome == SweepOutcome.Failed)
                                {
                                    // Nothing of this folder was read, so it counts as skipped.
                                    skipped++;
                                    tally.Failed++;
                                    continue;
                                }

                                sweptFolders.Add(label);
                                tally.StoresRead.Add(storeId);
                                if (outcome == SweepOutcome.ItemCapped)
                                {
                                    tally.ItemCapped.Add(label);
                                }
                            }
                            catch (Exception ex) when (IsRefusal(ex))
                            {
                                // The folder was found and then did not read.
                                skipped++;
                            }
                            finally
                            {
                                Release(folder);
                            }
                        }
                    }
                }
                finally
                {
                    Release(stores);
                }

                return BuildSweepResult(
                    tally,
                    items,
                    sweptFolders,
                    foldersSkipped: skipped,
                    foldersAbsent: absent);
            });
        }

        /// <summary>
        /// Reads the default folders of every mailbox in one MAPI question, which is faster than asking Outlook for
        /// each. The result is by the position of the mailbox in the list; Outlook is asked for the mailboxes that are
        /// not in it. Runs on the STA thread.
        /// <para>
        /// Two kinds of mailbox are left out. One that is in the profile twice, because an id does not say through
        /// which of the two entries it opens. And one that is read from its server, because a server that does not
        /// answer would keep this question, and every one after it, waiting. A mailbox has a moment in
        /// <paramref name="windows"/> when the index holds mail of it.
        /// </para>
        /// </summary>
        private IReadOnlyDictionary<int, IReadOnlyDictionary<int, DefaultFolder>> DefaultFoldersOf(
            HeldStores held, IReadOnlyDictionary<string, DateTime> windows, Func<string, bool> covers, int timeBudgetMs)
        {
            Dictionary<int, IReadOnlyDictionary<int, DefaultFolder>> known = new Dictionary<int, IReadOnlyDictionary<int, DefaultFolder>>();
            string? profile = TryGetString(() => (string?)((dynamic)_namespace!).CurrentProfileName);
            List<int> asked = Enumerable.Range(0, held.Entries.Count)
                .Where(k => held.Entries[k].OpenFailure == null && held.Entries[k].StoreId.Length > 0 && held.KeptEntryOf[k] < 0 && !held.KeptEntryOf.Contains(k)
                    && covers(held.Entries[k].StoreId) && held.Entries[k].IsOnThisPc(windows.ContainsKey(held.Entries[k].StoreId)))
                .ToList();
            if (string.IsNullOrEmpty(profile) || asked.Count == 0)
            {
                return known;
            }

            IReadOnlyList<IReadOnlyDictionary<int, DefaultFolder>> read = DefaultFolders.Read(
                profile!,
                asked.Select(k => new ComMailboxToCount(
                    held.Entries[k].StoreId, held.Entries[k].RootFolderEntryId, isShared: held.Entries[k].ExchangeStoreType == StoreTypes.DelegateMailbox)).ToList(),
                DefaultSweepFolders.Select(f => f.FolderId).ToList(),
                timeBudgetMs > 0 ? Math.Min(timeBudgetMs, MapiQuestions.TimeLimitMs) : MapiQuestions.TimeLimitMs);
            for (int i = 0; i < asked.Count; i++)
            {
                known.Add(asked[i], read[i]);
            }

            return known;
        }

        /// <summary>Counts a folder without mail as read to its end.</summary>
        private static void AddEmptyFolder(
            DefaultFolder folder, string folderKind, string storeName, string storeId, List<string> sweptFolders, SweepTally tally)
        {
            sweptFolders.Add(storeName + "/" + folder.Name);
            _ = tally.StoresRead.Add(storeId);
            if (IsReadWhole(folderKind))
            {
                tally.ReadWhole.Add(folder.EntryId);
            }

            if (folderKind == DraftsFolderKind)
            {
                _ = tally.DraftsNotRead.Remove(storeId);
            }
        }

        /// <summary>The folder with this id; null when Outlook does not open it.</summary>
        private static object? TryGetFolder(dynamic ns, string entryId, string storeId)
        {
            try
            {
                return ns.GetFolderFromID(entryId, storeId);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
        }

        /// <summary>
        /// Makes the result of both kinds of check from the counters in <paramref name="tally"/>. It is one method,
        /// because a counter that one of two copies forgets to pass would report 0, which is also what a healthy
        /// profile reports. <c>SweepRefusalTelemetryTests</c> calls it by reflection.
        /// </summary>
        private static ComSweepResult BuildSweepResult(
            SweepTally tally,
            IReadOnlyList<ComMailBrief> items,
            IReadOnlyList<string> sweptFolders,
            int foldersSkipped,
            int foldersAbsent)
        {
            return new ComSweepResult(
                items,
                sweptFolders.Count,
                foldersSkipped,
                sweptFolders,
                tally.Failed,
                tally.ItemCapped,
                foldersAbsent,
                tally.StoresRead.ToList(),
                tally.RowsUnreadable,
                tally.SortRefused,
                tally.StoppedEarly,
                tally.ReadWhole,
                tally.DraftsNotRead.ToList());
        }

        /// <summary>
        /// The moment for each store, by entry id without regard to capitals: JSON does not keep the comparer of the
        /// dictionary it was made from. A store that was not found here would silently get the moment meant for all
        /// stores. When two keys differ only in capitals, the earlier moment counts, because that cannot hide mail.
        /// </summary>
        public static IReadOnlyDictionary<string, DateTime> NormalizeSweepWindows(
            IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc)
        {
            if (perStoreSinceUtc == null || perStoreSinceUtc.Count == 0)
            {
                return EmptySweepWindows;
            }

            Dictionary<string, DateTime> normalized =
                new Dictionary<string, DateTime>(perStoreSinceUtc.Count, StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, DateTime> entry in perStoreSinceUtc)
            {
                if (normalized.TryGetValue(entry.Key, out DateTime existing) && existing <= entry.Value)
                {
                    continue;
                }

                normalized[entry.Key] = entry.Value;
            }

            return normalized;
        }

        /// <summary>
        /// The moment from which a store is checked: its own, or <paramref name="fallbackUtc"/> when it has none.
        /// </summary>
        public static DateTime WindowFor(
            IReadOnlyDictionary<string, DateTime>? windows, string? storeEntryId, DateTime fallbackUtc)
        {
            return storeEntryId != null && windows != null && windows.TryGetValue(storeEntryId, out DateTime since)
                ? since
                : fallbackUtc;
        }

        private static readonly IReadOnlyDictionary<string, DateTime> EmptySweepWindows =
            new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// What a check for new mail counts while it runs, so that the answer can say what it did not read.
        /// </summary>
        internal sealed class SweepTally
        {
            private readonly Stopwatch _clock = Stopwatch.StartNew();
            private readonly int _timeBudgetMs;

            internal SweepTally(int timeBudgetMs)
            {
                _timeBudgetMs = timeBudgetMs;
            }

            /// <summary>
            /// The Outbox and Drafts of the store in which one folder is checked, by entry id, with their kinds. One
            /// that the store does not have or did not name is not in it. Empty when the default folders are checked,
            /// because those are known by kind.
            /// </summary>
            internal Dictionary<string, string> FoldersToReadWhole { get; } = new Dictionary<string, string>(OutlookIds.OneFolder);

            /// <summary>See <see cref="ComSweepResult.FoldersReadWhole"/>.</summary>
            internal List<string> ReadWhole { get; } = new List<string>();

            /// <summary>See <see cref="ComSweepResult.DraftsNotRead"/>.</summary>
            internal HashSet<string> DraftsNotRead { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>See <see cref="ComSweepResult.StoresRead"/>.</summary>
            internal HashSet<string> StoresRead { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// Whether the time for the whole check is up. Asked before each store and folder, because a folder without
            /// new mail reaches no inner loop, and between two mails, each of which takes some tens of milliseconds and
            /// half a second when it is to many people.
            /// </summary>
            internal bool CheckSweepDeadline() => SweepBudgetSpent(_timeBudgetMs, _clock.ElapsedMilliseconds);

            /// <summary>
            /// The folders, by entry id, that were not read to their last mail, because of the cap or the time.
            /// </summary>
            internal List<string> StoppedEarly { get; } = new List<string>();

            internal int Failed { get; set; }

            /// <summary>Rows of a folder's table that did not read.</summary>
            internal int RowsUnreadable { get; set; }

            internal List<string> ItemCapped { get; } = new List<string>();

            /// <summary>Folders in which Outlook put the date column on the table and sorted by none of its names.</summary>
            internal int SortRefused { get; set; }

            /// <summary>
            /// How many bytes of text this check may still return (<see cref="SweepBodyBytesBudget"/>).
            /// </summary>
            internal long BodyBytesRemaining { get; set; } = SweepBodyBytesBudget;

            /// <summary>
            /// Cuts one mail's text to both limits and takes what it cost from what is left. Whether it was cut goes
            /// with the mail, in <see cref="ComMailBrief.BodyTruncated"/>.
            /// </summary>
            internal string? SpendOnBody(string? body, out bool truncated)
            {
                string? kept = CapSweepBody(body, BodyBytesRemaining, out long spent, out truncated);
                BodyBytesRemaining -= spent;
                return kept;
            }
        }

        /// <summary>Why the reading of one folder stopped.</summary>
        internal enum SweepOutcome
        {
            /// <summary>Every mail from the moment on was read.</summary>
            Complete = 0,

            /// <summary>There were more mails than the cap allows; the newest were read.</summary>
            ItemCapped = 1,

            /// <summary>
            /// The folder's table did not read, or stopped early without being sorted. Nothing of the folder counts as
            /// read.
            /// </summary>
            Failed = 2,

            /// <summary>
            /// The time was up between two mails; the newest were read (<see cref="SweepTally.StoppedEarly"/>).
            /// </summary>
            OutOfTime = 3,
        }

        /// <summary>
        /// Checks one folder, by its entry id, and with <paramref name="includeSubfolders"/> those below it, until
        /// <see cref="ScopedSweepBound"/> ends it. Only folders for mail are read, but the ones below any other kind of
        /// folder are visited too. A folder that does not open counts as one skipped. Runs on the STA thread.
        /// </summary>
        private void SweepScopedFolderById(
            dynamic ns,
            string folderEntryId,
            IReadOnlyDictionary<string, DateTime> windows,
            DateTime sinceUtc,
            int perFolderCap,
            bool includeBodies,
            bool includeSubfolders,
            List<ComMailBrief> items,
            List<string> sweptFolders,
            ref int skipped,
            SweepTally tally)
        {
            object? folder = OpenFolderByEntryId(ns, folderEntryId, null);
            if (folder == null)
            {
                skipped++;
                return;
            }

            object? store = null;
            try
            {
                object opened = folder;
                store = ((dynamic)opened).Store;
                object storeObject = store!;
                string storeName = TryGetString(() => (string?)((dynamic)storeObject).DisplayName) ?? string.Empty;
                string storeId = TryGetString(() => (string?)((dynamic)storeObject).StoreID) ?? string.Empty;
                TryReadRootFolder(storeObject, out _, out string? rootEntryId);
                (List<string> segments, bool complete, _) = ReadPathSegments(opened, TryReadFolderEntryId(opened) ?? folderEntryId, rootEntryId);
                ComSpecialFolderStore special = new ComSpecialFolderStore(storeObject, (object)ns, storeId);
                foreach ((int folderId, string folderKind) in DefaultSweepFolders.Where(f => IsReadWhole(f.Kind)))
                {
                    DefaultFolderResolution found = SpecialFolderGuards.ResolveEntryId(special, folderId, out string? wholeEntryId);
                    if (found == DefaultFolderResolution.Resolved)
                    {
                        tally.FoldersToReadWhole[wholeEntryId!] = folderKind;

                        // The walk starts at the top of the mailbox, so it has to come by Drafts.
                        if (folderKind == DraftsFolderKind && includeSubfolders && complete && segments.Count == 0 && MayHoldWaitingMail(special))
                        {
                            tally.DraftsNotRead.Add(storeId);
                        }
                    }
                    else if (folderKind == WholeSweptFolderKind && found == DefaultFolderResolution.Unreadable && MayHoldWaitingMail(special))
                    {
                        // Any folder here can be the Outbox then, and no mail that waits to be sent may be opened.
                        skipped++;
                        return;
                    }
                }

                int failed = 0;
                FolderWalk walk = new FolderWalk(
                    folder =>
                    {
                        List<string> names = segments.Concat(folder.Names).ToList();
                        string path = string.Join("/", names);

                        // Only when the path reaches the top of the store. A shorter one would name another folder.
                        string? hitFolderPath = complete ? path : null;

                        // A search says how many mails of this folder the index lacks. A mail read only in part here
                        // would make it refuse.
                        if (complete && SearchCheck.NotSearchableFolder.Holds(names))
                        {
                            return false;
                        }

                        // Without its id nobody knows whether it is the Outbox.
                        if (folder.Facts.IsMailFolder && folder.Facts.EntryId == null)
                        {
                            failed++;
                        }
                        else if (folder.Facts.IsMailFolder)
                        {
                            string label = storeName + "/" + path;
                            SweepOutcome outcome = SweepFolder(
                                ns, folder.Folder, storeName, storeId, null, string.IsNullOrEmpty(hitFolderPath) ? null : hitFolderPath,
                                new DefaultFolder(folder.Facts.EntryId!, folder.Facts.Name, folder.Facts.Items),
                                WindowFor(windows, storeId, sinceUtc), perFolderCap, includeBodies, items,
                                tally,
                                out int rowsUnreadable,
                                out bool sortRefused);
                            tally.SortRefused = AddSortRefusal(tally.SortRefused, sortRefused);
                            tally.RowsUnreadable += rowsUnreadable;
                            if (outcome == SweepOutcome.Failed)
                            {
                                failed++;
                            }
                            else
                            {
                                sweptFolders.Add(label);
                                tally.StoresRead.Add(storeId);
                                if (outcome == SweepOutcome.ItemCapped)
                                {
                                    tally.ItemCapped.Add(label);
                                }
                            }
                        }

                        return includeSubfolders;
                    },
                    ScopedSweepBound(tally));
                walk.From(opened);
                tally.Failed += failed;

                // A folder the walk did not reach counts as skipped, and the search then goes by the index's own count
                // of it.
                skipped += failed + walk.NotRead.Count + walk.LeftOut;
            }
            finally
            {
                Release(store);
                Release(folder);
            }
        }

        /// <summary>
        /// What ends the check of a folder and those below it: <see cref="MaxScopedSweepFolders"/> folders, the first
        /// one included, or the time. Every folder that is asked for counts, also one that is not for mail or does not
        /// open. Internal for the tests.
        /// </summary>
        internal static Func<bool> ScopedSweepBound(SweepTally tally)
        {
            int folders = 1;
            return () => ++folders <= MaxScopedSweepFolders && !tally.CheckSweepDeadline();
        }

        private static string DescribeSweptFolder(string storeName, object folderObject, string fallbackKind)
        {
            string? name = TryGetString(() => (string?)((dynamic)folderObject).Name);
            return storeName + "/" + (string.IsNullOrEmpty(name) ? fallbackKind : name!);
        }

        /// <summary>
        /// Reads the new mail of one folder, and returns whether that was all of it. <paramref name="own"/> is what was
        /// read of the folder before; null when nothing was, and Outlook is asked then.
        /// <para>
        /// A table sorted from new to old matters only when the reading stops before its end (<see cref="StopEarly"/>).
        /// That <c>Sort</c> did not throw is the only sign that it was sorted.
        /// </para>
        /// </summary>
        /// <param name="rowsUnreadable">
        /// Rows that gave no mail: without an EntryID, or with one that does not open. The result alone would say that
        /// such a folder was read whole.
        /// </param>
        /// <param name="folderPath">
        /// The folder's path within its store, as the tools print it; null when it is not known.
        /// </param>
        private SweepOutcome SweepFolder(
            dynamic ns,
            object folderObject,
            string storeName,
            string storeId,
            string? folderKind,
            string? folderPath,
            DefaultFolder? own,
            DateTime sinceUtc,
            int cap,
            bool includeBodies,
            List<ComMailBrief> results,
            SweepTally tally,
            out int rowsUnreadable,
            out bool sortRefused)
        {
            rowsUnreadable = 0;
            sortRefused = false;
            dynamic folder = folderObject;
            string? sweptFolderEntryId = own?.EntryId ?? TryReadFolderEntryId(folderObject);

            // Read once for a folder, and only when it has a hit.
            string? PathForHits()
            {
                string path = folderPath ?? ToStoreRelativeFolderPath(TryGetString(() => (string?)folder.FolderPath), storeName);
                return path.Length == 0 ? null : path;
            }

            string? wholeKind = IsReadWhole(folderKind) ? folderKind : null;
            if (wholeKind != null || (sweptFolderEntryId != null && tally.FoldersToReadWhole.TryGetValue(sweptFolderEntryId, out wholeKind)))
            {
                SweepOutcome waiting = ReadWaitingMail(
                    folderObject, wholeKind!, storeName, storeId, sweptFolderEntryId, PathForHits(), results, tally, out rowsUnreadable);
                if (waiting == SweepOutcome.Complete && rowsUnreadable == 0 && sweptFolderEntryId != null)
                {
                    tally.ReadWhole.Add(sweptFolderEntryId);
                }

                if (wholeKind == DraftsFolderKind)
                {
                    _ = waiting == SweepOutcome.Failed ? tally.DraftsNotRead.Add(storeId) : tally.DraftsNotRead.Remove(storeId);
                }

                return waiting;
            }

            // A date that Outlook reads wrongly here would find nothing, while the answer says that the folder was
            // checked. So the date is written in a form that reads the same everywhere (DaslDateLiteral).
            string filter = "@SQL=(\"urn:schemas:httpmail:datereceived\" >= '" + DaslDateLiteral.FormatUtc(sinceUtc)
                + "') OR (\"urn:schemas:httpmail:date\" >= '" + DaslDateLiteral.FormatUtc(sinceUtc) + "')";

            object? table = null;
            try
            {
                table = folder.GetTable(filter);
                dynamic t = (dynamic)table!;
                if ((bool)t.EndOfTable)
                {
                    // No new mail, as in nearly every folder. Saves some twenty calls to Outlook.
                    return SweepOutcome.Complete;
                }

                string? folderName = own?.Name ?? TryGetString(() => (string?)folder.Name);
                folderPath = PathForHits();

                TryOrderSweptTable(t, SweepSortProperties(folderKind), out bool columnAdded, out bool sortApplied);
                sortRefused = SweepSortWasRefused(columnAdded, sortApplied);

                int entryIdIndex = FindTableColumn(t, "EntryID");
                if (entryIdIndex < 0)
                {
                    return SweepOutcome.Failed;
                }

                // Rows that give no mail count too, or a folder of mails that do not open would be read to its end
                // whatever the cap.
                int rowsTried = 0;
                int readBefore = results.Count;
                while (!(bool)t.EndOfTable && rowsTried < cap)
                {
                    if (rowsTried > 0 && tally.CheckSweepDeadline())
                    {
                        return StopEarly(SweepOutcome.OutOfTime, results, readBefore, sortApplied, sweptFolderEntryId, tally);
                    }

                    rowsTried++;
                    object? row = null;
                    object? member = null;
                    try
                    {
                        row = t.GetNextRow();
                        object[] values = (object[])((dynamic)row!).GetValues();
                        if (entryIdIndex >= values.Length || values[entryIdIndex] is not string entryId || entryId.Length == 0)
                        {
                            // A new mail that will not be in the answer.
                            rowsUnreadable++;
                            continue;
                        }

                        try
                        {
                            member = ns.GetItemFromID(entryId, storeId);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            rowsUnreadable++;
                            continue;
                        }

                        // Items of every class are taken. One that does not read costs only itself and not the whole
                        // folder.
                        ComMailBrief brief;
                        try
                        {
                            brief = SnapshotBrief(
                                ns, member!, folderKind, folderName, includeBodies, storeName, storeId, tally, sweptFolderEntryId, folderPath);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            rowsUnreadable++;
                            continue;
                        }

                        results.Add(brief);
                    }
                    finally
                    {
                        Release(member);
                        Release(row);
                    }
                }

                // At the cap, mails are missing only when the table has more rows.
                return (bool)t.EndOfTable
                    ? SweepOutcome.Complete
                    : StopEarly(SweepOutcome.ItemCapped, results, readBefore, sortApplied, sweptFolderEntryId, tally);
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                // Nothing of this folder was read.
                return SweepOutcome.Failed;
            }
            finally
            {
                Release(table);
            }
        }

        /// <summary>
        /// Ends the reading of a folder before its last mail. In a sorted table nothing is missing from the oldest mail
        /// that was read up to now. In an unsorted one nobody knows which mails are missing, so what was read is taken
        /// out again and the folder counts as not read.
        /// </summary>
        private static SweepOutcome StopEarly(
            SweepOutcome why, List<ComMailBrief> results, int readBefore, bool sorted, string? folderEntryId, SweepTally tally)
        {
            if (sorted && folderEntryId != null)
            {
                tally.StoppedEarly.Add(folderEntryId);
                return why;
            }

            results.RemoveRange(readBefore, results.Count - readBefore);
            return SweepOutcome.Failed;
        }

        /// <summary>
        /// What a search or a thread needs to know of one mail. The hints are what the caller knows already, so that
        /// they are not read again for each mail. Runs on the STA thread.
        /// </summary>
        /// <param name="folderPathHint">
        /// The folder's path within its store, as the tools print it. Without it the path is read, but only when the
        /// mail's folder is read anyway.
        /// </param>
        /// <param name="bodyBudget">
        /// The check for new mail this is for, which limits how much text is returned; null for no limit.
        /// </param>
        /// <param name="receivedHint">The time to give a draft that has none of coming in: when it was made.</param>
        internal static ComMailBrief SnapshotBrief(
            dynamic ns,
            object itemObject,
            string? folderKind,
            string? folderName,
            bool includeBody,
            string? storeNameHint = null,
            string? storeIdHint = null,
            SweepTally? bodyBudget = null,
            string? folderEntryIdHint = null,
            string? folderPathHint = null,
            DateTime? receivedHint = null)
        {
            dynamic item = itemObject;
            string entryId = (string)item.EntryID;
            // Tells a bounce or a meeting request from a mail. Null only when the item does not read at all.
            string? messageClass = TryGetString(() => (string?)item.MessageClass);
            bool subjectRead = ComObjects.TryRead(() => (string?)item.Subject, out string? subject);
            ComRecipientInfo from = ReadFrom(itemObject, out _);
            bool? isRead = ComObjects.TryGetValue(() => !(bool)item.UnRead);
            long? size = ComObjects.TryGetValue(() => (int)item.Size);

            int? attachmentCount = ComObjects.TryCount(() => item.Attachments);
            bool? hasAttachments = attachmentCount.HasValue ? attachmentCount > 0 : null;

            string? storeName = storeNameHint;
            string? storeId = storeIdHint;
            string? resolvedFolderName = folderName;
            string? folderEntryId = folderEntryIdHint;
            string? folderPath = folderPathHint;
            if (storeName == null || resolvedFolderName == null || folderEntryId == null)
            {
                object? parent = null;
                object? parentStore = null;
                try
                {
                    parent = item.Parent;
                    if (parent != null)
                    {
                        resolvedFolderName ??= TryGetString(() => (string?)((dynamic)parent).Name);
                        folderEntryId ??= TryReadFolderEntryId(parent);
                        string? outlookFolderPath = folderPath == null
                            ? TryGetString(() => (string?)((dynamic)parent).FolderPath)
                            : null;
                        if (storeName == null)
                        {
                            parentStore = ((dynamic)parent).Store;
                            if (parentStore != null)
                            {
                                storeName = TryGetString(() => (string?)((dynamic)parentStore).DisplayName);
                                storeId ??= TryGetString(() => (string?)((dynamic)parentStore).StoreID);
                            }
                        }

                        // Written as read writes it (MailService.DescribeReadFolder). The top folder gives an empty
                        // path.
                        if (outlookFolderPath != null)
                        {
                            folderPath = ToStoreRelativeFolderPath(outlookFolderPath, storeName);
                        }
                    }
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
                finally
                {
                    Release(parentStore);
                    Release(parent);
                }
            }

            // Only here is a text cut before it goes to the server process, because one answer holds the texts of a
            // whole check (SweepBodyCharsCap, SweepBodyBytesBudget).
            string? body = null;
            bool? bodyTruncated = null;
            bool? headerOnly = null;
            ComSearchFields? searchFields = null;
            DateTime? deliveredUtc = null;
            if (includeBody)
            {
                string text = ReadText(itemObject, out string origin);
                bool bodyRead = origin != ComItemDetail.BodyUnreadable;
                if (origin != "text" && ComObjects.TryGetValue(() => (int)item.DownloadState) == HeaderOnlyState)
                {
                    // Nor does a header show whether the mail has attachments.
                    headerOnly = true;
                    hasAttachments = hasAttachments == true ? true : (bool?)null;
                }

                body = bodyRead && headerOnly == null ? text : null;
                bool attachmentsRead = true;
                IReadOnlyList<ComAttachmentInfo> attached = hasAttachments == false
                    ? Array.Empty<ComAttachmentInfo>()
                    : SnapshotAttachments(itemObject, out attachmentsRead);
                searchFields = ReadSearchFields(itemObject, subjectRead && bodyRead, attached, attachmentsRead, out deliveredUtc, out bool? marked);

                // As the index says it. The list counts a logo in the text too.
                hasAttachments = marked ?? hasAttachments;
                if (bodyBudget != null)
                {
                    body = bodyBudget.SpendOnBody(body, out bool cut);
                    bodyTruncated = cut ? true : (bool?)null;
                }

                bodyTruncated ??= headerOnly;
            }

            return new ComMailBrief(
                entryId,
                storeName ?? string.Empty,
                storeId,
                resolvedFolderName,
                folderKind,
                subject,
                from.Name,
                from.Address,
                deliveredUtc ?? receivedHint ?? ReceivedUtc(itemObject),
                isRead,
                hasAttachments,
                size,
                body,
                messageClass,
                bodyTruncated,
                folderEntryId,
                string.IsNullOrEmpty(folderPath) ? null : folderPath,
                searchFields,
                TryGetNonEmptyString(() => (string?)item.ConversationID),
                headerOnly: headerOnly);
        }

        /// <summary>olHeaderOnly: only the header of a mail is on this PC.</summary>
        private const int HeaderOnlyState = 0;

        /// <summary>
        /// The properties by which a folder's table is sorted from new to old, in the order they are tried. Microsoft
        /// documents that <c>Table.Sort</c> takes a property by its name and not by its namespace, and Outlook refused
        /// the namespace in every store tried. It comes last, for a provider that does take it.
        /// <c>sweep.sortRefusedFolders</c> shows when a sort was refused.
        /// </summary>
        private static readonly string[] DateSortProperties = { "ReceivedTime", "urn:schemas:httpmail:datereceived" };

        /// <summary>
        /// The same for Sent Items. A sent mail was submitted and can lack a delivery time. Sorted by
        /// <c>ReceivedTime</c> it would come last, and would be the first to fall behind the cap.
        /// </summary>
        private static readonly string[] SentDateSortProperties =
        {
            "SentOn", "ReceivedTime", "urn:schemas:httpmail:date", "urn:schemas:httpmail:datereceived",
        };

        /// <summary>
        /// The properties to sort a folder by in a check for new mail, in the order they are tried. The first is always
        /// a name and never a namespace, which a test holds.
        /// </summary>
        /// <param name="folderKind">
        /// One of <see cref="DefaultSweepFolderKinds"/>; null for a folder that the caller named. Whether that is a
        /// copy of Sent Items is not looked up, because that takes calls to Outlook for each folder and its name
        /// depends on the language.
        /// </param>
        public static IReadOnlyList<string> SweepSortProperties(string? folderKind)
        {
            return string.Equals(folderKind, "sent", StringComparison.OrdinalIgnoreCase)
                ? SentDateSortProperties
                : DateSortProperties;
        }

        /// <summary>
        /// Whether Outlook refused to sort a folder by a column that it had accepted. A column that it did not accept
        /// does not count, because then no sort was asked for. <c>sweep.sortRefusedFolders</c> counts these.
        /// </summary>
        public static bool SweepSortWasRefused(bool columnAdded, bool sortApplied)
        {
            return columnAdded && !sortApplied;
        }

        /// <summary>Counts one folder's refused sort.</summary>
        public static int AddSortRefusal(int refusedSoFar, bool sortRefused)
        {
            return sortRefused ? refusedSoFar + 1 : refusedSoFar;
        }

        /// <summary>
        /// Adds the column with the delivery time to a table and returns its position; -1 when Outlook accepts none of
        /// its names. <paramref name="property"/> is the name it was accepted under.
        /// </summary>
        private int TryAddDateColumn(dynamic table, out string? property)
        {
            property = null;
            for (int i = 0; i < DateSortProperties.Length; i++)
            {
                object? columns = null;
                object? column = null;
                try
                {
                    columns = table.Columns;

                    // Columns.Add returns the column, which has to be released before the table is.
                    column = ((dynamic)columns!).Add(DateSortProperties[i]);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    continue;
                }
                finally
                {
                    Release(column);
                    Release(columns);
                }

                int index = FindTableColumn(table, DateSortProperties[i]);
                if (index >= 0)
                {
                    // The name decides whether the column gives local time or UTC (ComDateValue.FromTableValue).
                    property = DateSortProperties[i];
                    return index;
                }
            }

            return -1;
        }

        /// <summary>
        /// Sorts a table from new to old by the first property that Outlook accepts both as a column and to sort by.
        /// <paramref name="columnAdded"/> tells a refused sort from a property that the table does not take at all
        /// (<see cref="SweepSortWasRefused"/>).
        /// </summary>
        private static void TryOrderSweptTable(
            dynamic table,
            IReadOnlyList<string> properties,
            out bool columnAdded,
            out bool sortApplied)
        {
            columnAdded = false;
            sortApplied = false;
            for (int i = 0; i < properties.Count; i++)
            {
                object? columns = null;
                object? column = null;
                try
                {
                    columns = table.Columns;
                    column = ((dynamic)columns!).Add(properties[i]);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // The table does not take this property, so it was not asked to sort by it.
                    continue;
                }
                finally
                {
                    Release(column);
                    Release(columns);
                }

                columnAdded = true;
                try
                {
                    table.Sort(properties[i], true);
                    sortApplied = true;
                    return;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // The column is there and the sort was refused. Try the next one; the caller counts the folder when
                    // none works.
                }
            }
        }

        private static int FindTableColumn(dynamic table, string columnName)
        {
            object? columns = null;
            try
            {
                columns = table.Columns;
                dynamic cols = (dynamic)columns!;
                int count = cols.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? column = null;
                    try
                    {
                        column = cols[i];
                        string name = (string)((dynamic)column!).Name;
                        if (string.Equals(name, columnName, StringComparison.OrdinalIgnoreCase))
                        {
                            return i - 1;
                        }
                    }
                    finally
                    {
                        Release(column);
                    }
                }

                return -1;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return -1;
            }
            finally
            {
                Release(columns);
            }
        }

        /// <summary>
        /// When the mail of a row came in, in UTC; null when the column is not there or has no usable value. The name
        /// of the column counts: <c>ReceivedTime</c> gives local time and the namespace gives UTC
        /// (<see cref="ComDateValue.FromTableValue(object?, string)"/>).
        /// </summary>
        private static DateTime? ReadRowDate(object[] values, int dateIndex, string? dateProperty)
        {
            if (dateIndex < 0 || dateIndex >= values.Length)
            {
                return null;
            }

            return dateProperty == null
                ? ComDateValue.FromTableValue(values[dateIndex])
                : ComDateValue.FromTableValue(values[dateIndex], dateProperty);
        }
    }
}
