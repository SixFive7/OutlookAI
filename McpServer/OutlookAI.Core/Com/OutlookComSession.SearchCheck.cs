using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // What the search check asks Outlook (question 260). Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>The longest text a folder table hands over; Outlook cuts a longer subject off there (Table object, Microsoft).</summary>
        public const int TableTextLimit = 255;

        /// <summary>
        /// Rows asked for in one call of the table. 110,000 rows took 2.5 s (measured 2026-12-26), so a thousand keep
        /// Outlook busy for about 25 ms, under the tenth of a second after which a person notices a window waiting.
        /// </summary>
        private const int TableRowsPerCall = 1_000;

        private const string DeliveryTimeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E060040";
        private const string MessageSizeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E080003";
        private const string LastChangeColumn = "http://schemas.microsoft.com/mapi/proptag/0x30080040";

        /// <inheritdoc />
        public ComConnectionModes ReadConnectionModes()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                object ns = _namespace!;
                List<ComAccountConnection> found = new List<ComAccountConnection>();
                object? accounts = null;
                try
                {
                    accounts = ((dynamic)ns).Accounts;
                    int count = ((dynamic)accounts!).Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object? account = null;
                        object? store = null;
                        try
                        {
                            account = ((dynamic)accounts!)[i];
                            object probe = account!;
                            string? address = TryGetString(() => (string?)((dynamic)probe).SmtpAddress);
                            int? mode = null;
                            try
                            {
                                mode = (int)((dynamic)probe).ExchangeConnectionMode;
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                            }

                            string? storeId = null;
                            try
                            {
                                store = ((dynamic)probe).DeliveryStore;
                                object? delivery = store;
                                storeId = delivery == null ? null : TryGetString(() => (string?)((dynamic)delivery).StoreID);
                            }
                            catch (Exception ex) when (IsComCallFailure(ex))
                            {
                            }

                            found.Add(new ComAccountConnection(address, storeId, mode));
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                        finally
                        {
                            Release(store);
                            Release(account);
                        }
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
                finally
                {
                    Release(accounts);
                }

                return new ComConnectionModes(TryReadConnectionMode(ns), found);
            });
        }

        /// <summary>What <see cref="CountFolders"/> asks of a folder, in one call: its name, its number of items, whether it has folders below it, its id.</summary>
        private static readonly object[] FolderCountProperties =
        {
            "http://schemas.microsoft.com/mapi/proptag/0x3001001F", // PR_DISPLAY_NAME_W
            "http://schemas.microsoft.com/mapi/proptag/0x36020003", // PR_CONTENT_COUNT
            "http://schemas.microsoft.com/mapi/proptag/0x360A000B", // PR_SUBFOLDERS
            "http://schemas.microsoft.com/mapi/proptag/0x0FFF0102", // PR_ENTRYID
        };

        /// <inheritdoc />
        public ComFolderCounts CountFolders(string storeEntryId, string? folderEntryId, bool includeSubfolders, int maxFolders)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeEntryId))
            {
                throw new ArgumentException("A store's entry id is required.", nameof(storeEntryId));
            }

            if (maxFolders < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(maxFolders));
            }

            return _runner.Run(() =>
            {
                object? store = null;
                object? start = null;
                try
                {
                    if (folderEntryId == null)
                    {
                        store = ((dynamic)_namespace!).GetStoreFromID(storeEntryId);
                        start = ((dynamic)store!).GetRootFolder();
                    }
                    else
                    {
                        start = OpenFolderByEntryId(_namespace!, folderEntryId, storeEntryId);
                    }

                    if (start == null)
                    {
                        throw new InvalidOperationException("Outlook opens no folder with this id.");
                    }

                    List<ComFolderCount> counts = new List<ComFolderCount>();
                    bool allRead = true;
                    if (folderEntryId != null)
                    {
                        FolderFacts own = ReadFolderFacts(start);
                        counts.Add(new ComFolderCount(string.Empty, own.Name, folderEntryId, own.Items));
                    }

                    if (folderEntryId == null || includeSubfolders)
                    {
                        allRead = CountFoldersBelow(start, string.Empty, 1, maxFolders, counts);
                    }

                    return new ComFolderCounts(counts, allRead);
                }
                finally
                {
                    Release(start);
                    Release(store);
                }
            });
        }

        /// <summary>STA-side: counts every folder below this one. False when one would not open or the walk's bounds ended it.</summary>
        private static bool CountFoldersBelow(object folder, string path, int depth, int maxFolders, List<ComFolderCount> counts)
        {
            if (depth > FolderWalkDepthGuard)
            {
                return false;
            }

            bool allRead = true;
            object? children = null;
            try
            {
                children = ((dynamic)folder).Folders;
                int count = ((dynamic)children!).Count;
                for (int i = 1; i <= count; i++)
                {
                    if (counts.Count >= maxFolders)
                    {
                        return false;
                    }

                    object? child = null;
                    try
                    {
                        child = ((dynamic)children!)[i];
                        FolderFacts facts = ReadFolderFacts(child!);
                        string childPath = path.Length == 0 ? facts.Name : path + "/" + facts.Name;
                        counts.Add(new ComFolderCount(childPath, facts.Name, facts.EntryId, facts.Items));
                        if (facts.HasFolders)
                        {
                            allRead &= CountFoldersBelow(child!, childPath, depth + 1, maxFolders, counts);
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        allRead = false;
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

            return allRead;
        }

        /// <summary>
        /// STA-side: <see cref="FolderCountProperties"/> of one folder. A property the folder does not have comes back as
        /// an error number in its place: no count is then an unknown count, and an unknown "has folders" is a yes, so
        /// that nothing below it is missed.
        /// </summary>
        private static FolderFacts ReadFolderFacts(object folder)
        {
            object? accessor = null;
            try
            {
                accessor = ((dynamic)folder).PropertyAccessor;
                Array values = (Array)((dynamic)accessor!).GetProperties(FolderCountProperties);
                int first = values.GetLowerBound(0);
                string name = values.GetValue(first) as string ?? (string)((dynamic)folder).Name;
                return new FolderFacts(
                    name,
                    values.GetValue(first + 1) is int items && items >= 0 ? items : (long?)null,
                    !(values.GetValue(first + 2) is bool hasFolders) || hasFolders,
                    IdText(values.GetValue(first + 3)) ?? TryReadFolderEntryId(folder));
            }
            finally
            {
                Release(accessor);
            }
        }

        /// <summary>An id as Outlook hands it over, as text or as bytes, in hex; null when there is none. Pure.</summary>
        private static string? IdText(object? value)
        {
            if (value is string text)
            {
                return text.Length > 0 ? text : null;
            }

            byte[]? bytes = BinaryValue(value);
            return bytes == null || bytes.Length == 0 ? null : Hex.Upper(bytes);
        }

        /// <summary>One folder's answer to <see cref="FolderCountProperties"/>.</summary>
        private sealed class FolderFacts
        {
            internal FolderFacts(string name, long? items, bool hasFolders, string? entryId)
            {
                Name = name;
                Items = items;
                HasFolders = hasFolders;
                EntryId = entryId;
            }

            internal string Name { get; }

            internal long? Items { get; }

            internal bool HasFolders { get; }

            internal string? EntryId { get; }
        }

        /// <inheritdoc />
        public ComFolderRows ReadFolderRows(string folderEntryId, string? storeEntryId, int skipRows, int maxRows)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(folderEntryId))
            {
                throw new ArgumentException("A folder's entry id is required.", nameof(folderEntryId));
            }

            if (skipRows < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(skipRows));
            }

            if (maxRows < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(maxRows));
            }

            return _runner.Run(() =>
            {
                object? folder = null;
                object? table = null;
                try
                {
                    folder = OpenFolderByEntryId(_namespace!, folderEntryId, storeEntryId)
                        ?? throw new InvalidOperationException("Outlook opens no folder with this id.");
                    table = ((dynamic)folder).GetTable();
                    dynamic t = table!;
                    SetTableColumns(table!, FolderRowColumns);

                    int left = skipRows;
                    while (left > 0 && !(bool)t.EndOfTable)
                    {
                        left -= ReadTableRows(t, Math.Min(left, TableRowsPerCall)).GetLength(0);
                    }

                    List<ComFolderRow> rows = new List<ComFolderRow>();
                    while (rows.Count < maxRows && !(bool)t.EndOfTable)
                    {
                        rows.AddRange(FolderRowsOf(ReadTableRows(t, Math.Min(maxRows - rows.Count, TableRowsPerCall))));
                    }

                    return new ComFolderRows(rows, !(bool)t.EndOfTable);
                }
                finally
                {
                    Release(table);
                    Release(folder);
                }
            });
        }

        /// <summary>
        /// The columns of <see cref="ReadFolderRows"/>, in the order <see cref="FolderRowsOf"/> reads them. The two dates go
        /// by their MAPI tags, because a table hands those over in UTC and a date by its short name in local time (Q11).
        /// </summary>
        private static readonly string[] FolderRowColumns =
        {
            "EntryID", "Subject", "MessageClass", MessageSizeColumn, DeliveryTimeColumn, LastChangeColumn,
        };

        /// <summary>A page of the folder table, rows by columns, as rows. Pure; internal so T1 can hand it a page.</summary>
        internal static List<ComFolderRow> FolderRowsOf(Array page)
        {
            List<ComFolderRow> rows = new List<ComFolderRow>(page.GetLength(0));
            int column0 = page.GetLowerBound(1);
            for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
            {
                object? size = page.GetValue(r, column0 + 3);
                rows.Add(new ComFolderRow(
                    IdText(page.GetValue(r, column0)) ?? string.Empty,
                    page.GetValue(r, column0 + 1) as string,
                    page.GetValue(r, column0 + 2) as string,
                    size is int || size is long ? Convert.ToInt64(size, CultureInfo.InvariantCulture) : (long?)null,
                    ComDateValue.FromTableValue(page.GetValue(r, column0 + 4)),
                    ComDateValue.FromTableValue(page.GetValue(r, column0 + 5))));
            }

            return rows;
        }

        /// <summary>STA-side: the table's next rows as rows by columns. Never empty while the table has not ended.</summary>
        private static Array ReadTableRows(dynamic table, int rows)
        {
            object? read = table.GetArray(rows);
            return read is Array page && page.Rank == 2 && page.GetLength(0) > 0
                ? page
                : throw new InvalidOperationException("Outlook's folder table answered no rows before its end.");
        }

        /// <summary>STA-side: replaces a table's columns with these, in this order.</summary>
        private static void SetTableColumns(object table, string[] names)
        {
            object? columns = null;
            try
            {
                columns = ((dynamic)table).Columns;
                ((dynamic)columns!).RemoveAll();
                foreach (string name in names)
                {
                    object? column = null;
                    try
                    {
                        column = ((dynamic)columns!).Add(name);
                    }
                    finally
                    {
                        Release(column);
                    }
                }
            }
            finally
            {
                Release(columns);
            }
        }
    }
}
