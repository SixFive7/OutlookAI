// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.Com
{
    // One mail's conversation as Outlook has it, for thread. It only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// The folders a conversation is not complete for. Outlook's table "does not include items in the conversation that
        /// have been moved to the Deleted Items folder" (Microsoft, <c>Conversation.GetTable</c>), and of drafts Microsoft
        /// says nothing, so they count as left out until a measurement shows them there. A mail in the Outbox is left out here:
        /// a program that opens it can stop it from being sent, and the new-mail check reads that folder without opening one.
        /// </summary>
        private static readonly int[] FoldersOutsideAConversation =
        {
            SpecialFolders.OlFolderDeletedItems, SpecialFolders.OlFolderDrafts, SpecialFolders.OlFolderOutbox,
        };

        /// <inheritdoc />
        public ComConversation? TryGetConversationItems(string entryIdHex, string? storeId, int maxItems, out string? error)
        {
            EnsureNotDisposed();
            if (maxItems < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(maxItems));
            }

            string? capturedError = null;
            ComConversation? result = _runner.Run<ComConversation?>(() =>
            {
                object? itemObject = null;
                object? conversation = null;
                object? table = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    object asked = itemObject!;
                    ComMailBrief anchor = SnapshotBrief(_namespace!, asked, null, null, includeBody: false);
                    try
                    {
                        conversation = ((dynamic)asked).GetConversation();
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        // A COM failure, or an item class the binder finds no GetConversation on - since gap B3
                        // the index tier hands out appointments, tasks and contacts as hits too.
                        conversation = null;
                    }

                    if (conversation == null)
                    {
                        // An unsent mail, a store without conversations, or conversations switched off (Microsoft,
                        // MailItem.GetConversation): Outlook knows this one mail, and says nothing of others.
                        return new ComConversation(
                            new[] { anchor }, false, anchor.ConversationId, anchor.StoreId, anchor.StoreDisplayName, ComConversation.NoConversation);
                    }

                    table = ((dynamic)conversation!).GetTable();
                    List<(string EntryId, DateTime? Received)>? rows = ReadConversationRows(table!, out bool dated);
                    if (rows == null)
                    {
                        capturedError = "ConversationTableWithoutEntryId";
                        return null;
                    }

                    string? notWhole = null;
                    HashSet<string> waiting = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    IReadOnlyList<ComDefaultFolderInfo> apart = FoldersApartOf(anchor.StoreId, waiting, ref notWhole);
                    if (notWhole != null)
                    {
                        // Which of them wait in the Outbox is not known either, so none is opened.
                        return new ComConversation(new[] { anchor }, false, anchor.ConversationId, anchor.StoreId, anchor.StoreDisplayName, notWhole, apart);
                    }

                    // The newest are wanted, and the table comes in the order of the replies. Without dates every member is
                    // opened to find them; one without a date is opened as well, because it may be the newest.
                    rows.RemoveAll(r => waiting.Contains(r.EntryId));
                    bool all = !dated || rows.Count <= maxItems;
                    List<ComMailBrief> members = new List<ComMailBrief>();
                    foreach ((string memberId, _) in rows.OrderByDescending(r => r.Received ?? DateTime.MaxValue).Take(all ? rows.Count : maxItems))
                    {
                        ComMailBrief? member = TryOpenMember(memberId, anchor.StoreId);
                        if (member == null)
                        {
                            notWhole = ComConversation.MemberNotOpened;
                            continue;
                        }

                        members.Add(member);
                    }

                    // The mail that was asked about can stand in a folder the table leaves out.
                    if (all && !members.Any(m => string.Equals(m.EntryId, anchor.EntryId, StringComparison.OrdinalIgnoreCase)))
                    {
                        members.Add(anchor);
                    }

                    List<ComMailBrief> newest = members.OrderByDescending(m => m.ReceivedTime ?? DateTime.MinValue).Take(maxItems).Reverse().ToList();
                    return new ComConversation(
                        newest, !all || members.Count > newest.Count, anchor.ConversationId, anchor.StoreId, anchor.StoreDisplayName, notWhole, apart);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(table);
                    Release(conversation);
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>STA-side: the id and the received date of every member; null when the table has no ids.</summary>
        private List<(string EntryId, DateTime? Received)>? ReadConversationRows(object table, out bool dated)
        {
            dynamic t = table;
            int dateIndex = TryAddDateColumn(t, out string? dateProperty);
            int entryIdIndex = FindTableColumn(t, "EntryID");
            dated = dateIndex >= 0;
            if (entryIdIndex < 0)
            {
                return null;
            }

            List<(string EntryId, DateTime? Received)> rows = new List<(string EntryId, DateTime? Received)>();
            while (!(bool)t.EndOfTable)
            {
                object? row = null;
                try
                {
                    row = t.GetNextRow();
                    object[] values = (object[])((dynamic)row!).GetValues();
                    rows.Add((
                        (entryIdIndex < values.Length ? IdText(values[entryIdIndex]) : null) ?? string.Empty,
                        ReadRowDate(values, dateIndex, dateProperty)));
                }
                finally
                {
                    Release(row);
                }
            }

            return rows;
        }

        /// <summary>STA-side: a member of a conversation; null when Outlook does not open it.</summary>
        private ComMailBrief? TryOpenMember(string entryId, string? storeId)
        {
            // Outlook finds the mailbox by the id alone where it can, and a member may stand in another one than the
            // mail that was asked about; the second try names the mailbox for an id that does not lead there by itself.
            foreach (string? store in new[] { null, storeId }.Distinct())
            {
                object? member = null;
                try
                {
                    member = entryId.Length == 0 ? null : OpenItem(entryId, store);
                    if (member != null)
                    {
                        return SnapshotBrief(_namespace!, member, null, null, includeBody: false);
                    }
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
                finally
                {
                    Release(member);
                }
            }

            return null;
        }

        /// <summary>
        /// STA-side: <see cref="FoldersOutsideAConversation"/> of one mailbox, looked up without making one (Q84), and the ids of
        /// what waits in its Outbox. <paramref name="notWhole"/> is set when one of these could not be read.
        /// </summary>
        private IReadOnlyList<ComDefaultFolderInfo> FoldersApartOf(string? storeId, HashSet<string> waiting, ref string? notWhole)
        {
            List<ComDefaultFolderInfo> found = new List<ComDefaultFolderInfo>();
            object? store = null;
            try
            {
                store = storeId == null ? null : ((dynamic)_namespace!).GetStoreFromID(storeId);
                if (store == null)
                {
                    notWhole = notWhole ?? ComConversation.FolderNotRead;
                    return found;
                }

                ComSpecialFolderStore special = new ComSpecialFolderStore(store, _namespace!, storeId);
                foreach (int id in FoldersOutsideAConversation)
                {
                    object? folder = null;
                    try
                    {
                        DefaultFolderResolution resolution = ResolveDefaultFolder(special, id, out folder);
                        string? entryId = folder == null ? null : TryReadFolderEntryId(folder);
                        if (entryId != null)
                        {
                            object read = folder!;
                            found.Add(new ComDefaultFolderInfo(entryId, TryGetString(() => (string?)((dynamic)read).Name) ?? string.Empty));
                            if (id == SpecialFolders.OlFolderOutbox)
                            {
                                ReadItemIds(read, waiting);
                            }
                        }
                        else if (resolution != DefaultFolderResolution.Absent)
                        {
                            notWhole = notWhole ?? ComConversation.FolderNotRead;
                        }
                    }
                    finally
                    {
                        Release(folder);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex) || ex is InvalidOperationException)
            {
                notWhole = notWhole ?? ComConversation.FolderNotRead;
            }
            finally
            {
                Release(store);
            }

            return found;
        }

        /// <summary>STA-side: the ids of a folder's items, or of those a filter lets through, from its table alone.</summary>
        private static void ReadItemIds(object folder, HashSet<string> ids, string? filter = null)
        {
            object? table = null;
            try
            {
                table = filter == null ? ((dynamic)folder).GetTable() : ((dynamic)folder).GetTable(filter);
                dynamic t = table!;
                SetTableColumns(table!, new[] { "EntryID" });
                while (!(bool)t.EndOfTable)
                {
                    Array page = ReadTableRows(t, TableRowsPerCall);
                    for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
                    {
                        string? id = IdText(page.GetValue(r, page.GetLowerBound(1)));
                        if (id != null)
                        {
                            ids.Add(id);
                        }
                    }
                }
            }
            finally
            {
                Release(table);
            }
        }
    }
}
