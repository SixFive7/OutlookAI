using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // The Outbox for a search's check of new mail (question 260). Every call here only reads.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// What <see cref="ComMailBrief.FolderKind"/> says of the Outbox, the one folder a sweep reads from its first item to
        /// its last whenever each was written: nothing promises that Windows Search takes in a mail that is waiting to be sent.
        /// </summary>
        public const string WholeSweptFolderKind = "outbox";

        /// <summary>The Outbox's columns, in the order <see cref="WaitingMailOf"/> reads them; <see cref="WaitingMailText"/> comes after them where Outlook gives it.</summary>
        private static readonly string[] WaitingMailColumns =
        {
            "EntryID", "Subject", "MessageClass", MessageSizeColumn, LastChangeColumn,
            "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F", // PR_SENDER_NAME_W
            "http://schemas.microsoft.com/mapi/proptag/0x5D01001F", // PR_SENDER_SMTP_ADDRESS_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E04001F", // PR_DISPLAY_TO_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E03001F", // PR_DISPLAY_CC_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E02001F", // PR_DISPLAY_BCC_W
            "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B", // PR_HASATTACH
        };

        private const string WaitingMailText = "Body";

        /// <summary>
        /// STA-side: every item of the Outbox, from the folder's table alone. No item is opened, because a program that
        /// touches a mail in the Outbox can stop it from being sent. The table gives the first
        /// <see cref="TableTextLimit"/> characters of a text, so a longer one counts as cut.
        /// </summary>
        private static SweepOutcome ReadWaitingMail(
            object outbox, string storeName, string storeId, string? folderEntryId, string? folderPath, int cap, List<ComMailBrief> results,
            out int rowsUnreadable)
        {
            rowsUnreadable = 0;
            string? folderName = TryGetString(() => (string?)((dynamic)outbox).Name);
            object? table = null;
            try
            {
                table = ((dynamic)outbox).GetTable();
                dynamic t = table!;
                SetTableColumns(table!, WaitingMailColumns);
                bool withText = TryAddTableColumn(table!, WaitingMailText);
                int taken = 0;
                while (!(bool)t.EndOfTable && taken < cap)
                {
                    Array page = ReadTableRows(t, Math.Min(cap - taken, TableRowsPerCall));
                    foreach (ComMailBrief? mail in WaitingMailOf(page, withText, storeName, storeId, folderName, folderEntryId, folderPath))
                    {
                        taken++;
                        if (mail == null)
                        {
                            rowsUnreadable++;
                        }
                        else
                        {
                            results.Add(mail);
                        }
                    }
                }

                return (bool)t.EndOfTable ? SweepOutcome.Complete : SweepOutcome.ItemCapped;
            }
            catch (Exception ex) when (IsComCallFailure(ex) || ex is InvalidOperationException)
            {
                return SweepOutcome.Failed;
            }
            finally
            {
                Release(table);
            }
        }

        /// <summary>
        /// A page of the Outbox's table as mails, null for a row without an id. A mail with an attachment counts as cut as
        /// well, because the names of its attachments are not in the table. Its time is its last change, as it was not sent
        /// yet. Pure; internal so T1 can hand it a page.
        /// </summary>
        internal static List<ComMailBrief?> WaitingMailOf(
            Array page, bool withText, string storeName, string storeId, string? folderName, string? folderEntryId, string? folderPath)
        {
            List<ComMailBrief?> mails = new List<ComMailBrief?>(page.GetLength(0));
            int first = page.GetLowerBound(1);
            for (int r = page.GetLowerBound(0); r <= page.GetUpperBound(0); r++)
            {
                object? At(int column) => page.GetValue(r, first + column);
                string? entryId = IdText(At(0));
                if (entryId == null)
                {
                    mails.Add(null);
                    continue;
                }

                DateTime? changedUtc = ComDateValue.FromTableValue(At(4));
                string? text = withText ? At(WaitingMailColumns.Length) as string : null;
                bool? hasAttachments = At(10) as bool?;
                List<string> recipients = new[] { At(7), At(8), At(9) }
                    .OfType<string>()
                    .SelectMany(names => names.Split(';'))
                    .Select(name => name.Trim())
                    .Where(name => name.Length > 0)
                    .ToList();
                mails.Add(new ComMailBrief(
                    entryId,
                    storeName,
                    storeId,
                    folderName,
                    WholeSweptFolderKind,
                    At(1) as string,
                    At(5) as string,
                    At(6) as string,
                    // An opened item gives its times by the clock on the wall, and so does every other mail of a sweep.
                    changedUtc.HasValue ? DateTime.SpecifyKind(changedUtc.Value.ToLocalTime(), DateTimeKind.Unspecified) : (DateTime?)null,
                    isRead: true,
                    hasAttachments,
                    At(3) is int size ? size : (long?)null,
                    text,
                    At(2) as string,
                    bodyTruncated: text == null || text.Length >= TableTextLimit || hasAttachments != false ? true : (bool?)null,
                    folderEntryId,
                    folderPath,
                    new ComSearchFields(null, null, recipients, recipients.Where(r => r.IndexOf('@') >= 0).ToList(), null)));
            }

            return mails;
        }

        /// <summary>STA-side: adds one column at the end; false when Outlook does not give it.</summary>
        private static bool TryAddTableColumn(object table, string name)
        {
            object? columns = null;
            object? column = null;
            try
            {
                columns = ((dynamic)table).Columns;
                column = ((dynamic)columns!).Add(name);
                return true;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return false;
            }
            finally
            {
                Release(column);
                Release(columns);
            }
        }
    }
}
