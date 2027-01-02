// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>A folder of which the server holds more than this PC.</summary>
    internal sealed class ServerShortFolder
    {
        internal ServerShortFolder(string path, long here, long onServer, bool isInOutlook = true)
        {
            Path = path;
            Here = here;
            OnServer = onServer;
            IsInOutlook = isInOutlook;
        }

        /// <summary>The folder's path below the mailbox.</summary>
        internal string Path { get; }

        /// <summary>Items on this PC.</summary>
        internal long Here { get; }

        /// <summary>Items on the server.</summary>
        internal long OnServer { get; }

        /// <summary>How many of them this PC does not have.</summary>
        internal long Missing => OnServer - Here;

        /// <summary>False for a folder that is on the server alone: it is in no list of Outlook's, so nobody can open it there.</summary>
        internal bool IsInOutlook { get; }
    }

    /// <summary>
    /// Holds the server's own number of items per folder (<see cref="ComServerFolders"/>) against Outlook's, for the folders for mail
    /// that a search covers. Outlook's copy of a mailbox and the index can agree and both be short, while Outlook is still fetching the
    /// older mail, and Outlook has no word for that. More here than there is no shortage: Outlook has not sent everything on yet.
    /// <para>
    /// A folder that was seen whole once stays so for <see cref="WholeFor"/>. From then on its number on the server runs ahead for some
    /// seconds with every new mail, and for up to minutes with every mail that is deleted or moved here, and that says nothing of older mail.
    /// One that Outlook no longer lists is asked about again at once: a folder of somebody else's mailbox can leave Outlook's list while its
    /// server still has it.
    /// </para>
    /// <para>
    /// Where the first look at a folder falls in those minutes, the answer says that such mail counts too, and the server is not asked again:
    /// one was seen to have a folder still, five minutes after that was deleted here. So a second question at once wins nothing, and a wait
    /// that is long enough would hold up every first search of a mailbox whose older mail really is still to come.
    /// </para>
    /// In memory, for one server process.
    /// </summary>
    internal sealed class ServerCounts
    {
        /// <summary>
        /// How long a folder that held as much as the server is not asked about again. Older mail does not leave a mailbox that Outlook keeps
        /// whole; this is for a data file that Outlook makes anew while this server runs.
        /// </summary>
        internal static readonly TimeSpan WholeFor = TimeSpan.FromDays(1);

        /// <summary>After how long a server that gave no answer is asked again, so that not every search waits for it.</summary>
        internal static readonly TimeSpan AskAgainAfter = TimeSpan.FromMinutes(5);

        /// <summary>Stands for the folders a mailbox has on the server alone. No entry id is empty.</summary>
        private const string OnTheServerAlone = "";

        private readonly object _lock = new object();
        private readonly Dictionary<string, Dictionary<string, DateTime>> _whole = new Dictionary<string, Dictionary<string, DateTime>>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, DateTime> _noAnswer = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Whether every folder for mail among <paramref name="folders"/> was seen whole not long ago.</summary>
        internal bool WasWhole(string store, IReadOnlyList<OutlookFolderCount> folders, bool wholeMailbox, DateTime nowUtc)
        {
            lock (_lock)
            {
                if (!_whole.TryGetValue(store, out Dictionary<string, DateTime>? seen))
                {
                    return false;
                }

                HashSet<string> keys = KeysOf(folders);
                return keys.Concat(wholeMailbox ? new[] { OnTheServerAlone } : Array.Empty<string>())
                        .All(key => seen.TryGetValue(key, out DateTime at) && nowUtc - at < WholeFor)
                    && (!wholeMailbox || GoneFrom(seen, keys).Count == 0);
            }
        }

        /// <summary>Whether no server can be asked, because of the kind of program Outlook is here (<see cref="ComServerFolders.OutlookIs32Bit"/>).</summary>
        internal bool CannotAsk { get; private set; }

        /// <summary>Whether its server gave no answer so short a time ago that it is left alone.</summary>
        internal bool IsLeftAlone(string store, DateTime nowUtc)
        {
            lock (_lock)
            {
                return _noAnswer.TryGetValue(store, out DateTime at) && nowUtc - at < AskAgainAfter;
            }
        }

        /// <summary>
        /// Takes one answer into account. The folders of which the server is known to hold more; null when no answer came.
        /// <paramref name="everyNumber"/> is false when one lacks: what the list does not name can then be short as well.
        /// <paramref name="staysHere"/>: Outlook keeps all of it on this PC, so that a folder that was whole lacks no older mail since. Where
        /// that is not known, mail can leave this PC again, and the numbers of this moment count.
        /// </summary>
        internal IReadOnlyList<ServerShortFolder>? Take(
            string store, IReadOnlyList<OutlookFolderCount> folders, bool wholeMailbox, bool staysHere, ComServerFolders answer, DateTime nowUtc,
            out bool everyNumber)
        {
            lock (_lock)
            {
                everyNumber = answer.NotReadBecause == null;
                CannotAsk = answer.NotReadBecause == ComServerFolders.OutlookIs32Bit;
                if (answer.NotReadBecause != null)
                {
                    _noAnswer[store] = nowUtc;
                    return null;
                }

                _noAnswer.Remove(store);
                if (!_whole.TryGetValue(store, out Dictionary<string, DateTime>? seen))
                {
                    _whole[store] = seen = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
                }

                List<ServerShortFolder> shortOf = new List<ServerShortFolder>();
                void Look(string key, IReadOnlyList<ServerShortFolder> missing, bool counted = true)
                {
                    if (missing.Count == 0)
                    {
                        if (counted)
                        {
                            seen![key] = nowUtc;
                        }
                    }
                    else if (!staysHere || !seen!.TryGetValue(key, out DateTime at) || nowUtc - at >= WholeFor)
                    {
                        shortOf.AddRange(missing);
                    }
                }

                ServerFolderFinder server = new ServerFolderFinder(answer.Folders);
                HashSet<ComServerFolder> matched = new HashSet<ComServerFolder>();
                foreach (OutlookFolderCount folder in folders)
                {
                    ComServerFolder? there = server.Find(folder);
                    if (there == null)
                    {
                        continue;
                    }

                    matched.Add(there);
                    if (!IsCompared(folder))
                    {
                        continue;
                    }

                    if (folder.Items == null || there.Items == null)
                    {
                        everyNumber = false;
                        continue;
                    }

                    Look(KeyOf(folder), there.Items > folder.Items
                        ? new[] { new ServerShortFolder(folder.Path, folder.Items.Value, there.Items.Value) }
                        : Array.Empty<ServerShortFolder>());
                }

                if (wholeMailbox)
                {
                    List<ComServerFolder> alone = answer.Folders
                        .Where(f => f.IsMailFolder && !f.IsHidden && f.Items != 0 && !matched.Contains(f) && !NotSearchableFolder.Holds(f.Path)).ToList();
                    List<ComServerFolder> left = new List<ComServerFolder>();
                    foreach (string gone in GoneFrom(seen, KeysOf(folders)))
                    {
                        if (server.Find(gone) is ComServerFolder there && alone.Contains(there))
                        {
                            left.Add(there);
                        }
                        else
                        {
                            seen.Remove(gone); // deleted, on the server too
                        }
                    }

                    bool counted = alone.All(f => f.Items != null);
                    everyNumber &= counted;
                    shortOf.AddRange(OnlyThere(left));
                    Look(OnTheServerAlone, OnlyThere(alone.Except(left)), counted);
                }

                return shortOf;
            }
        }

        /// <summary>The folders for mail that hold what a search has to find: not the Outbox, whose mail is read from Outlook itself.</summary>
        private static IEnumerable<OutlookFolderCount> Compared(IEnumerable<OutlookFolderCount> folders) => folders.Where(IsCompared);

        private static bool IsCompared(OutlookFolderCount folder) => folder.IsMailFolder && !folder.IsOutbox && !folder.IsSyncIssues;

        private static string KeyOf(OutlookFolderCount folder) => folder.EntryId ?? folder.Path;

        private static HashSet<string> KeysOf(IEnumerable<OutlookFolderCount> folders) => new HashSet<string>(Compared(folders).Select(KeyOf), StringComparer.OrdinalIgnoreCase);

        /// <summary>The folders that were seen whole and are not among <paramref name="keys"/>, Outlook's folders of now.</summary>
        private static IReadOnlyList<string> GoneFrom(Dictionary<string, DateTime> seen, HashSet<string> keys) =>
            seen.Keys.Where(key => key != OnTheServerAlone && !keys.Contains(key)).ToList();

        private static IReadOnlyList<ServerShortFolder> OnlyThere(IEnumerable<ComServerFolder> folders) =>
            folders.Where(f => f.Items != null).Select(f => new ServerShortFolder(f.Path, 0, f.Items!.Value, isInOutlook: false)).ToList();

        /// <summary>
        /// Finds Outlook's folder among the server's: by the 22 bytes both sides have of it, bytes 22 to 43 of Outlook's own id, and by
        /// its path where one of the two does not say those.
        /// </summary>
        private sealed class ServerFolderFinder
        {
            private const int IdDigits = 92; // an Exchange folder's id has 46 bytes, [MS-OXCDATA] 2.2.4.1
            private readonly Dictionary<string, ComServerFolder> _byKey;
            private readonly Dictionary<string, ComServerFolder> _byPath;

            internal ServerFolderFinder(IReadOnlyList<ComServerFolder> folders)
            {
                _byKey = FirstOf(folders.Where(f => f.Key != null), f => f.Key!);
                _byPath = FirstOf(folders, f => f.Path);
            }

            internal ComServerFolder? Find(string entryId) =>
                ServersKey(entryId) is string key && _byKey.TryGetValue(key, out ComServerFolder? same) ? same : null;

            private static string? ServersKey(string? entryId) => entryId is { Length: IdDigits } id ? id.Substring(44, 44) : null;

            internal ComServerFolder? Find(OutlookFolderCount folder)
            {
                string? key = ServersKey(folder.EntryId);
                return key != null && _byKey.TryGetValue(key, out ComServerFolder? same) ? same
                    : _byPath.TryGetValue(folder.Path, out ComServerFolder? there) && (key == null || there.Key == null) ? there : null;
            }

            private static Dictionary<string, ComServerFolder> FirstOf(IEnumerable<ComServerFolder> folders, Func<ComServerFolder, string> by)
            {
                return folders.GroupBy(by, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            }
        }
    }
}
