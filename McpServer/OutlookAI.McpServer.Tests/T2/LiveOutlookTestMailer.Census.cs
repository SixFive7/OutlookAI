// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's count of every store, which <see cref="LiveStoreCountTripwire"/> compares before and after a run. It only
/// reads, from tables.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// What is in every mail folder, every contacts folder and every calendar of <paramref name="storeDisplayName"/>,
    /// by the folder's path, for the count of every store before and after a run. Deleted Items, the Outbox and the
    /// Sync Issues folders are mail folders. Tasks, notes and the journal are left out: no test and no tool writes
    /// there. Read-only.
    /// <para>
    /// Contacts folders and calendars are listed whole (<see cref="CaptureContactsOrCalendar"/>). Every mail folder is
    /// counted, and one that <paramref name="plan"/> has room for is also read item by item. A count alone cannot tell
    /// a deleted mail from one that was filed, and misses a mail that went while another came. A subject becomes one
    /// yes or no, whether it carries <see cref="SubjectTag"/>, and is dropped, so nothing of another mailbox's mail is
    /// kept or logged.
    /// </para>
    /// <para>
    /// Throws when the store cannot be read: without this count no live test may run. A folder whose items do not read
    /// well is only counted, and so is one that the plan's time does not reach.
    /// </para>
    /// </summary>
    public static IReadOnlyDictionary<string, FolderCensus> CaptureMailFolderCensus(
        string storeDisplayName, CensusIdentityPlan plan)
    {
        ArgumentNullException.ThrowIfNull(plan);
        string purpose = "the count tripwire: '" + storeDisplayName + "'";
        return WithStore<IReadOnlyDictionary<string, FolderCensus>>(storeDisplayName, purpose, (ns, store) =>
        {
            dynamic? root = null;
            try
            {
                root = store.GetRootFolder();

                // Folders that get smaller by themselves: Deleted Items ages out, junk mail expires by a rule of the
                // server, and Outlook removes its own sync reports. Fewer items there are noted and do not fail the
                // run.
                //
                // Looked up without making them: GetDefaultFolder makes a missing one in a data file, and this count
                // must not change a mailbox. One that is not found this way is not marked, so a change there fails the
                // run.
                HashSet<string> volatileIds = new(StringComparer.OrdinalIgnoreCase);
                foreach (int volatileFolderId in new[] { 3, 20, 19, 21, 22, 23 })
                {
                    if (ResolveWithoutCreating((object)ns, (object)store, volatileFolderId, out object? volatileFolder, out _)
                        != OutlookComSession.DefaultFolderResolution.Resolved)
                    {
                        continue;
                    }

                    try
                    {
                        volatileIds.Add((string)((dynamic)volatileFolder!).EntryID);
                    }
                    catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                    {
                    }
                    finally
                    {
                        Release(volatileFolder);
                    }
                }

                Dictionary<string, FolderCensus> census = new(StringComparer.OrdinalIgnoreCase);
                CollectMailFolderCensus(root, string.Empty, census, 0, volatileIds, false, plan);
                if (census.Count == 0)
                {
                    throw new InvalidOperationException(
                        "The count tripwire found no mail folder in '" + storeDisplayName + "'.");
                }

                return census;
            }
            finally
            {
                Release(root);
            }
        }, CensusStaBudget);
    }

    internal static void CollectMailFolderCensus(
        dynamic folder,
        string parentPath,
        Dictionary<string, FolderCensus> census,
        int depth,
        HashSet<string> volatileFolderIds,
        bool parentIsVolatile,
        CensusIdentityPlan plan)
    {
        if (depth > 32)
        {
            throw new InvalidOperationException("'" + parentPath + "' lies too deep to be counted, so a loss below it could go unseen.");
        }

        dynamic? children = null;
        try
        {
            string name = StoreCountTripwire.KeyPart((string)folder.Name);
            string path = parentPath.Length == 0 ? name : parentPath + "/" + name;
            bool isVolatile = parentIsVolatile;
            if (!isVolatile)
            {
                try
                {
                    isVolatile = volatileFolderIds.Contains((string)folder.EntryID);
                }
                catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                {
                }
            }

            if (depth > 0)
            {
                CensusFolderKind? kind;
                try
                {
                    kind = KindOfFolder(folder);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    if (!isVolatile && !plan.CountsOnly)
                    {
                        throw new InvalidOperationException(
                            "'" + path + "' did not say what it holds, so a change to its contacts or appointments could go unseen.", ex);
                    }

                    kind = null;
                }

                isVolatile = isVolatile || (kind == CensusFolderKind.Contacts && IsExchangesOwnContactsFolder(folder));
                string key = (isVolatile ? StoreCountTripwire.VolatilePrefix : string.Empty) + path;
                if (census.ContainsKey(key))
                {
                    // A mailbox on a server can hold two folders of one name side by side.
                    key += " [" + (string)folder.EntryID + "]";
                }

                if (kind == CensusFolderKind.Mail)
                {
                    census[key] = CaptureFolder(folder, key, isVolatile, plan);
                }
                else if (kind != null)
                {
                    census[key] = CaptureContactsOrCalendar(folder, key, isVolatile, kind.Value, plan);
                }
            }

            children = folder.Folders;
            int childCount = children.Count;
            for (int i = 1; i <= childCount; i++)
            {
                dynamic child = children[i];
                try
                {
                    CollectMailFolderCensus(
                        child, depth == 0 ? string.Empty : path, census, depth + 1, volatileFolderIds, isVolatile,
                        plan);
                }
                finally
                {
                    Release(child);
                }
            }
        }
        finally
        {
            Release(children);
        }
    }

    /// <summary>
    /// One folder's entry: its count, and its items when <paramref name="plan"/> has room for them. Items that did not
    /// read well are read once more, because mail that came in meanwhile or one failed call is over by then. When that
    /// fails too, the folder is only counted, and is still guarded.
    /// </summary>
    internal static FolderCensus CaptureFolder(dynamic folder, string key, bool isVolatile, CensusIdentityPlan plan)
    {
        plan.NoteFolderMeasured();
        for (bool secondRead = false; ; secondRead = true)
        {
            dynamic? items = null;
            try
            {
                items = folder.Items;
                int count = (int)items.Count;

                // The reason goes with the count, so that the verdict on this folder names the right limit.
                if (!plan.TryIdentify(key, isVolatile, count, out CensusCountReason refused))
                {
                    return FolderCensus.CountOnly(count, refused);
                }

                List<CensusItem>? walked = WalkFolderItems(folder, items, count);
                if (walked != null)
                {
                    plan.Spend(walked.Count);
                    return FolderCensus.WithItems(walked);
                }

                if (secondRead)
                {
                    plan.NoteDegradedToCount();
                    return FolderCensus.CountOnly(count, CensusCountReason.TableUnusable);
                }
            }
            finally
            {
                Release(items);
            }
        }
    }

    /// <summary>
    /// Reads a folder's items from its table, or returns null when the folder changed meanwhile or the table does not
    /// give what is needed. Null means that the folder is only counted, and never that nothing changed.
    /// <para>
    /// Not from the items themselves: that is five calls for each, and in an Exchange mailbox that is not cached every
    /// call goes to the server. And not with <c>Items.SetColumns</c>, which can leave an item's properties empty: one
    /// without an EntryID would look like one that is gone. A table's row without one is seen here.
    /// </para>
    /// <para>
    /// Three things have to agree: the table gives as many rows as the folder's count said, no EntryID comes twice, and
    /// the count is the same afterwards. Otherwise the reading is of two moments and is dropped.
    /// </para>
    /// </summary>
    private static List<CensusItem>? WalkFolderItems(dynamic folder, dynamic items, int expectedCount)
    {
        if (expectedCount < 0)
        {
            return null;
        }

        // An empty folder needs no table, and there are many. Its count is read again all the same: a mail can have
        // come in meanwhile.
        if (expectedCount == 0)
        {
            return ConfirmUnchanged(items, 0) ? new List<CensusItem>() : null;
        }

        dynamic? table = null;
        try
        {
            try
            {
                table = folder.GetTable();
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
                return null;
            }

            dynamic t = table!;
            AddCensusColumn(t, CensusTableRow.ReceivedColumnNames);
            AddCensusColumn(t, CensusTableRow.SizeColumnNames);

            CensusColumnMap columns = MapCensusColumns(t);
            if (!columns.IsUsable)
            {
                // Without the time, the size and the tag an item cannot be told from a filed one or from a test's, so
                // the folder is only counted.
                return null;
            }

            List<CensusItem> walked = new(expectedCount);
            HashSet<string> seen = new(StringComparer.Ordinal);
            while (walked.Count < expectedCount)
            {
                int wanted = Math.Min(CensusTableRowBatch, expectedCount - walked.Count);
                object? batch;
                try
                {
                    batch = t.GetArray(wanted);
                }
                catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
                {
                    return null;
                }

                // The shape of the rows is checked in CensusTableRow, where a test without Outlook reaches it.
                if (!CensusTableRow.TryReadBlock(batch, wanted, columns.ColumnCount, out Array? rows)
                    || !CensusTableRow.ProjectRows(rows!, columns, walked, seen))
                {
                    return null;
                }
            }

            // More rows than the count said: the folder grew while it was read.
            try
            {
                if (!(bool)t.EndOfTable)
                {
                    return null;
                }
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
                return null;
            }

            return ConfirmUnchanged(items, expectedCount) ? walked : null;
        }
        finally
        {
            Release(table);
        }
    }

    /// <summary>
    /// Whether the folder still holds as many items as when the reading began. Otherwise the list is of two moments.
    /// </summary>
    private static bool ConfirmUnchanged(dynamic items, int expectedCount)
    {
        try
        {
            return (int)items.Count == expectedCount;
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return false;
        }
    }

    /// <summary>
    /// Adds one column to a table, by the first of its spellings that the table takes. It says nothing when none is
    /// taken: <see cref="MapCensusColumns"/> reads the columns back, and that decides.
    /// </summary>
    private static void AddCensusColumn(dynamic table, IReadOnlyList<string> spellings)
    {
        foreach (string spelling in spellings)
        {
            dynamic? columns = null;
            object? column = null;
            try
            {
                columns = table.Columns;

                // Add returns the Column it made. Released here, so that it does not wait for the garbage collector
                // until after the table is gone.
                column = columns!.Add(spelling);
                return;
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
            }
            finally
            {
                Release(column);
                Release(columns);
            }
        }
    }

    /// <summary>
    /// Reads the names of the table's columns, once for a folder, because each name is a call to Outlook.
    /// </summary>
    private static CensusColumnMap MapCensusColumns(dynamic table)
    {
        dynamic? columns = null;
        try
        {
            columns = table.Columns;
            int count = (int)columns!.Count;
            List<string> names = new(count);
            for (int i = 1; i <= count; i++)
            {
                dynamic? column = null;
                try
                {
                    column = columns[i];
                    names.Add((string)column!.Name);
                }
                finally
                {
                    Release(column);
                }
            }

            return CensusTableRow.MapColumns(names);
        }
        catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
        {
            // A map that cannot be used: the caller then only counts the folder.
            return new CensusColumnMap(-1, -1, -1, -1, 0, null);
        }
        finally
        {
            Release(columns);
        }
    }
}
