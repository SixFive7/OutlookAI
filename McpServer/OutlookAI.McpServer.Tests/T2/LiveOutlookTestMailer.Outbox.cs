// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's look into the Outbox: a mail of this run that waits there, and what the folder's table says of it.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The conversation ID and the whole text of the one mail in a store's Outbox with exactly
    /// <paramref name="subject"/>, or null when it is not there. Read-only, but it opens the mail, which can stop it from
    /// being sent: only for a mail that the test takes back.
    /// </summary>
    public static (string? ConversationId, string? Text)? OpenInTheOutbox(string storeDisplayName, string subject)
    {
        if (!CarriesSubjectTag(subject))
        {
            throw new ArgumentException($"Only a mail that carries the {SubjectTag} tag is opened in the Outbox.", nameof(subject));
        }

        return InTheOutboxOf<(string?, string?)?>(storeDisplayName, (ns, store, folder) =>
        {
            if (RowInTheOutbox(folder, subject).EntryId is not string entryId)
            {
                return null;
            }

            dynamic? mail = null;
            try
            {
                mail = ns.GetItemFromID(entryId, (string)store.StoreID);
                return ((string?)mail.ConversationID, (string?)mail.Body);
            }
            finally
            {
                Release((object?)mail);
            }
        });
    }

    /// <summary>
    /// What is wrong with a list of the store's Outbox with each of <paramref name="columns"/> alone, and with all of
    /// them together, or null where Outlook gives the row of the one mail with exactly <paramref name="subject"/>.
    /// Opens no mail. A column that Outlook refuses takes the whole list with it.
    /// </summary>
    public static IReadOnlyList<(string Columns, string? Wrong)> TheListOfTheOutbox(string storeDisplayName, string subject, IReadOnlyList<string> columns)
    {
        return InTheOutboxOf<IReadOnlyList<(string, string?)>>(storeDisplayName, (_, _, folder) =>
        {
            List<(string, string?)> lists = new() { ("the ID and the subject alone", Wrong(RowInTheOutbox(folder, subject))) };
            lists.AddRange(columns.Select(column => (column, Wrong(RowInTheOutbox(folder, subject, column)))));
            lists.Add(("all of them together", Wrong(RowInTheOutbox(folder, subject, columns.ToArray()))));
            return lists;
        });

        static string? Wrong((string? Refused, string? EntryId) row) => row.Refused ?? (row.EntryId == null ? "the mail is not in it" : null);
    }

    /// <summary>
    /// The EntryID of the one mail with exactly this subject, from a list of the folder with
    /// <paramref name="columns"/>, or null when it is not in the list; or the failure, when Outlook refuses the list or
    /// its rows.
    /// </summary>
    private static (string? Refused, string? EntryId) RowInTheOutbox(object folder, string subject, params string[] columns)
    {
        dynamic? table = null;
        dynamic? given = null;
        try
        {
            table = ((dynamic)folder).GetTable();
            given = table.Columns;
            given.RemoveAll();
            foreach (string column in new[] { "EntryID", "Subject" }.Concat(columns.Where(c => c is not ("EntryID" or "Subject"))))
            {
                Release((object?)given.Add(column));
            }

            while (!(bool)table.EndOfTable)
            {
                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    object?[] values = (object?[])row.GetValues();
                    if (values[0] is string entryId && string.Equals(values[1] as string, subject, StringComparison.Ordinal))
                    {
                        return (null, entryId);
                    }
                }
                finally
                {
                    Release((object?)row);
                }
            }

            return (null, null);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return ($"{ex.GetType().Name} 0x{ex.HResult:X8}", null);
        }
        finally
        {
            Release((object?)given);
            Release((object?)table);
        }
    }

    /// <summary>Hands the session, the store and its Outbox to <paramref name="read"/>. The Outbox is looked up without
    /// making it.</summary>
    private static T InTheOutboxOf<T>(string storeDisplayName, Func<dynamic, dynamic, object, T> read)
    {
        const int Outbox = 4; // olFolderOutbox
        return WithStore(storeDisplayName, "the read of its Outbox", (ns, store) =>
        {
            object? folder = null;
            try
            {
                if (ResolveWithoutCreating((object)ns, (object)store, Outbox, out folder, out _) != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException(DescribeUnprovenFolder(Outbox));
                }

                return (T)read(ns, store, folder!);
            }
            finally
            {
                Release(folder);
            }
        });
    }
}
