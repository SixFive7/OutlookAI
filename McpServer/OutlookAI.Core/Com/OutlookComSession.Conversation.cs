// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Com
{
    // One mail's conversation as Outlook has it, for <c>thread</c>. It only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// The folders a conversation is not complete for. Outlook's table "does not include items in the conversation
        /// that have been moved to the Deleted Items folder" (Microsoft, <c>Conversation.GetTable</c>). Of drafts
        /// Microsoft says nothing, so they count as left out. A mail in the Outbox is left out here: a program that
        /// opens it can stop it from being sent, and the new-mail check reads that folder without opening one.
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
                    // Before anything is opened, the mail that was asked about included.
                    IReadOnlyList<ComDefaultFolderInfo> apart = FoldersApartOf(storeId, out HashSet<string>? waiting, out string? notWhole);
                    if (waiting == null || waiting.Contains(entryIdHex))
                    {
                        capturedError = waiting == null ? ComConversation.OutboxNotRead : ComErrorTokens.WaitsInOutbox;
                        return null;
                    }
                    itemObject = OpenItem(entryIdHex, storeId);
                    object asked = itemObject!;
                    ComMailBrief anchor = SnapshotBrief(_namespace!, asked, null, null, includeBody: false);
                    try
                    {
                        conversation = ((dynamic)asked).GetConversation();
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        // A COM failure, or an item without GetConversation: the index also gives appointments, tasks
                        // and contacts.
                        conversation = null;
                    }

                    if (conversation == null)
                    {
                        // An unsent mail, a store without conversations, or conversations switched off (Microsoft,
                        // MailItem.GetConversation).
                        // Outlook knows this one mail, and says nothing of others.
                        return new ComConversation(
                            new[] { anchor }, false, anchor.ConversationId, anchor.StoreId, anchor.StoreDisplayName, ComConversation.NoConversation);
                    }

                    table = ((dynamic)conversation!).GetTable();
                    List<(string EntryId, DateTime? Received)>? rows = ReadConversationRows(table!);
                    if (rows == null)
                    {
                        capturedError = "ConversationTableWithoutEntryId";
                        return null;
                    }
                    if (notWhole != null)
                    {
                        // Outlook's conversation does not answer for the mailbox then, so no other member is opened.
                        return new ComConversation(new[] { anchor }, false, anchor.ConversationId, anchor.StoreId, anchor.StoreDisplayName, notWhole, apart);
                    }

                    // The newest are wanted, and the table comes in the order of the replies. Without dates every
                    // member is opened to find them. One without a date is opened as well, because it may be the newest.
                    rows.RemoveAll(r => waiting.Contains(r.EntryId));
                    List<(string EntryId, DateTime? Received)> wanted = rows.Where(r => r.Received == null)
                        .Concat(rows.Where(r => r.Received != null).OrderByDescending(r => r.Received).Take(maxItems)).ToList();
                    bool all = wanted.Count == rows.Count;
                    List<ComMailBrief> members = new List<ComMailBrief>();
                    foreach ((string memberId, _) in wanted)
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
        private List<(string EntryId, DateTime? Received)>? ReadConversationRows(object table)
        {
            dynamic t = table;
            int dateIndex = TryAddDateColumn(t, out string? dateProperty);
            int entryIdIndex = FindTableColumn(t, "EntryID");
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
            // By the id alone Outlook finds the mailbox where it can, and a member may stand in another one than the
            // mail that was asked about. The second try names the mailbox, for an id that does not lead there by itself.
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
        /// STA-side: <see cref="FoldersOutsideAConversation"/> of one mailbox, looked up without making one, and the
        /// ids of what waits in its Outbox, null when that is not known. <paramref name="notWhole"/> is set when one of
        /// these could not be read. What is sent from somebody else's mailbox waits in the sender's own.
        /// </summary>
        private IReadOnlyList<ComDefaultFolderInfo> FoldersApartOf(string? storeId, out HashSet<string>? waiting, out string? notWhole)
        {
            List<ComDefaultFolderInfo> found = new List<ComDefaultFolderInfo>();
            waiting = null;
            notWhole = null;
            object? store = null;
            try
            {
                store = storeId == null ? null : ((dynamic)_namespace!).GetStoreFromID(storeId);
                if (store == null)
                {
                    notWhole = ComConversation.FolderNotRead;
                    return found;
                }

                ComSpecialFolderStore special = new ComSpecialFolderStore(store, _namespace!, storeId);
                HashSet<string> ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                waiting = MayHoldWaitingMail(special) ? null : ids;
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
                            if (id == SpecialFolders.OlFolderOutbox && ReadItemIds(read, ids))
                            {
                                waiting = ids;
                            }
                        }
                        else if (resolution != DefaultFolderResolution.Absent)
                        {
                            notWhole = ComConversation.FolderNotRead;
                        }
                        else if (id == SpecialFolders.OlFolderOutbox)
                        {
                            waiting = ids;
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
                notWhole = ComConversation.FolderNotRead;
            }
            finally
            {
                Release(store);
            }

            return found;
        }

        /// <summary>
        /// STA-side: the ids of a folder's items, or of those a filter lets through, from its table alone. False when a row
        /// has none.
        /// </summary>
        private static bool ReadItemIds(object folder, HashSet<string> ids, string? filter = null)
        {
            bool all = true;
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
                        all &= id != null;
                        if (id != null)
                        {
                            ids.Add(id);
                        }
                    }
                }

                return all;
            }
            finally
            {
                Release(table);
            }
        }
    }
}
