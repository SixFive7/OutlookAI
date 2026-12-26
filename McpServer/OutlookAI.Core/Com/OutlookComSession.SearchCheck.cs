using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // What the search check asks Outlook beyond its folder list (question 260). Both calls only read.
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
                    TableIdText(page.GetValue(r, column0)) ?? string.Empty,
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
