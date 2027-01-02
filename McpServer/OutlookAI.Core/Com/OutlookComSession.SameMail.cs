// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // The mails a search hit can stand for, where Outlook does not take the hit's own id. Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>What <see cref="ComMailMarks"/> are read from, in a folder's table.</summary>
        internal static readonly string[] MarkColumns =
        {
            "EntryID", "Subject", DeliveryTimeColumn, CreationTimeColumn, MessageSizeColumn, FromNameColumn, SenderNameColumn, FromAddressColumn, SenderAddressColumn,
        };

        /// <inheritdoc />
        /// <remarks>
        /// Two folders of one name can stand side by side, as two <c>Conversation Action Settings</c> at the top of an
        /// Exchange mailbox do. The index keeps one path for both, and <c>Folders[name]</c> gives the first. The others
        /// are looked in only when that one is not found or has no such mail, because it takes reading the names of all
        /// folders beside it (<see cref="FolderPathCandidates"/>). That also reaches a folder whose own name holds
        /// <c>/</c>.
        /// </remarks>
        public IReadOnlyList<ComMailCandidate> FindMails(
            string storeDisplayName, string? storeEntryId, IReadOnlyList<string> folderPath, ComMailMarks asked, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            if (folderPath == null)
            {
                throw new ArgumentNullException(nameof(folderPath));
            }

            if (asked == null)
            {
                throw new ArgumentNullException(nameof(asked));
            }

            string? reason = null;
            IReadOnlyList<ComMailCandidate> found = _runner.Run(() =>
            {
                object? first = null;
                string? firstEntryId = null;
                try
                {
                    first = WalkToFolder(storeDisplayName, folderPath, out reason, storeEntryId);
                    if (first != null)
                    {
                        IReadOnlyList<ComMailCandidate> there = ReadMailsWith(asked, first);
                        if (there.Count > 0)
                        {
                            return there;
                        }

                        reason = HitLocator.NoSuchMail;
                        firstEntryId = TryReadFolderEntryId(first);
                    }
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    reason = DescribeComFailure(ex);
                }
                finally
                {
                    Release(first);
                }

                return MayTryNamesakes(folderPath, reason)
                    ? FindInNamesakes(storeDisplayName, storeEntryId, folderPath, firstEntryId, asked, ref reason)
                    : Array.Empty<ComMailCandidate>();
            });

            error = found.Count == 0 ? reason : null;
            return found;
        }

        /// <summary>
        /// Whether the other folders at a path are worth looking in after the first one failed with
        /// <paramref name="reason"/>. Never for the store's top folder, which has no namesake, nor when the store or
        /// its top folder is out of reach. Pure.
        /// </summary>
        internal static bool MayTryNamesakes(IReadOnlyList<string> folderPath, string? reason)
        {
            return folderPath != null && folderPath.Count > 0 && reason != null
                && (reason is "FolderNotFound" or HitLocator.NoSuchMail
                    || reason.StartsWith("COMException", StringComparison.Ordinal) || reason.EndsWith("Exception", StringComparison.Ordinal));
        }

        /// <summary>
        /// STA-side: the mails of the first other folder at <paramref name="folderPath"/> that has any. Leaves the most
        /// informative failure in <paramref name="reason"/> (<see cref="HitLocator.MoreInformative"/>), and "no folder
        /// of that name" only when it read every folder on the way (<see cref="HitLocator.FoldersNotAllRead"/>). When
        /// the walk as a whole fails, the first folder's answer stays.
        /// </summary>
        private IReadOnlyList<ComMailCandidate> FindInNamesakes(
            string storeDisplayName, string? storeEntryId, IReadOnlyList<string> folderPath, string? alreadyReadEntryId, ComMailMarks asked, ref string? reason)
        {
            object? root = null;
            IReadOnlyList<object> namesakes = Array.Empty<object>();
            bool allRead = true;
            IReadOnlyList<(string? Name, object Folder)> ChildrenOf(object folder)
            {
                IReadOnlyList<(string? Name, object Folder)> children = ReadChildFolders(folder, out bool every);
                allRead &= every;
                return children;
            }

            try
            {
                root = WalkToFolder(storeDisplayName, Array.Empty<string>(), out _, storeEntryId);
                if (root == null)
                {
                    return Array.Empty<ComMailCandidate>();
                }

                namesakes = FolderPathCandidates.FindAll<object>(root, folderPath, ChildrenOf, Release);
                foreach (object namesake in namesakes)
                {
                    if (alreadyReadEntryId != null
                        && string.Equals(TryReadFolderEntryId(namesake), alreadyReadEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string failure = HitLocator.NoSuchMail;
                    try
                    {
                        IReadOnlyList<ComMailCandidate> there = ReadMailsWith(asked, namesake);
                        if (there.Count > 0)
                        {
                            return there;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        failure = DescribeComFailure(ex);
                    }

                    reason = HitLocator.MoreInformative(reason, failure);
                }

                if (!allRead && string.Equals(reason, "FolderNotFound", StringComparison.Ordinal))
                {
                    reason = HitLocator.FoldersNotAllRead;
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                foreach (object namesake in namesakes)
                {
                    Release(namesake);
                }

                Release(root);
            }

            return Array.Empty<ComMailCandidate>();
        }

        /// <summary>
        /// STA-side: the mails of one folder that can be the one asked for (<see cref="SameMail.CanBe"/>), from its
        /// table, without opening one. An item that never came in is found by when it was made.
        /// </summary>
        private static IReadOnlyList<ComMailCandidate> ReadMailsWith(ComMailMarks asked, object folder)
        {
            string? storeId = TryGetString(() => (string?)((dynamic)folder).StoreID);
            foreach (string filter in FiltersFor(asked))
            {
                List<ComMailCandidate> found = new List<ComMailCandidate>();
                object? table = null;
                try
                {
                    table = ((dynamic)folder).GetTable(filter);
                    SetTableColumns(table!, MarkColumns);
                    dynamic t = table!;
                    while (!(bool)t.EndOfTable)
                    {
                        Array page = ReadTableRows(t, TableRowsPerCall);
                        found.AddRange(MailsIn(page, storeId).Where(mail => SameMail.CanBe(asked, mail.Marks)));
                    }
                }
                finally
                {
                    Release(table);
                }

                if (found.Count > 0)
                {
                    return found;
                }
            }

            return Array.Empty<ComMailCandidate>();
        }

        /// <summary>
        /// The rows to ask a folder's table for: those of the seconds around the time, as Outlook compares a moment to
        /// the second. For a mail the index has no time of, those with its subject. Pure.
        /// </summary>
        private static IEnumerable<string> FiltersFor(ComMailMarks asked)
        {
            if (!(asked.TimeUtc is DateTime time))
            {
                return new[] { "@SQL=\"urn:schemas:httpmail:subject\" = '" + EscapeDaslValue(asked.Subject ?? string.Empty) + "'" };
            }

            string from = DaslDateLiteral.FormatUtc(time.AddSeconds(-1));
            string to = DaslDateLiteral.FormatUtc(time.AddSeconds(2));
            return new[] { DeliveryTimeColumn, CreationTimeColumn }
                .Select(column => "@SQL=(\"" + column + "\" >= '" + from + "') AND (\"" + column + "\" <= '" + to + "')");
        }

        /// <summary>The mails in a page of a table with <see cref="MarkColumns"/>, a row without an id left out. Pure; internal so T1 can hand it a page.</summary>
        internal static IEnumerable<ComMailCandidate> MailsIn(Array page, string? storeId)
        {
            int first = page.GetLowerBound(1);
            for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
            {
                int row = r;
                object? At(string column) => page.GetValue(row, first + Array.IndexOf(MarkColumns, column));
                IReadOnlyList<string> Texts(string one, string other) =>
                    new[] { one, other }.SelectMany(column => TryReadTexts(At(column), out IReadOnlyList<string> texts) ? texts : Array.Empty<string>()).ToList();
                if (IdText(At("EntryID")) is string entryId)
                {
                    yield return new ComMailCandidate(entryId, storeId, new ComMailMarks(
                        At("Subject") as string,
                        ComDateValue.FromTableValue(At(DeliveryTimeColumn)) ?? ComDateValue.FromTableValue(At(CreationTimeColumn)),
                        At(MessageSizeColumn) is int size ? size : (long?)null,
                        Texts(FromNameColumn, SenderNameColumn),
                        Texts(FromAddressColumn, SenderAddressColumn)));
                }
            }
        }

        /// <summary>
        /// STA-side: a store by its entry id. By its name only where no id is known: two stores can have one name, and
        /// then none is taken (<see cref="StoreTwins.OnlyOneNamed"/>). Null with an error that holds nothing of the
        /// mailbox. The caller releases it.
        /// </summary>
        private object? FindStore(string displayName, string? storeEntryId, out string? error)
        {
            object? store = null;
            error = null;
            if (!string.IsNullOrEmpty(storeEntryId))
            {
                ComObjects.TryRead(() => (object?)((dynamic)_namespace!).GetStoreFromID(storeEntryId), out store);
            }
            else
            {
                object stores = ((dynamic)_namespace!).Stores;
                try
                {
                    using HeldStores held = HoldStoreEntries(stores);
                    int at = StoreTwins.OnlyOneNamed(held.Entries, displayName, out error);
                    store = at < 0 ? null : held.Take(at);
                }
                finally
                {
                    Release(stores);
                }
            }

            error = store == null ? error ?? "StoreNotFound" : null;
            return store;
        }
    }
}
