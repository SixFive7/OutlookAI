using System.Diagnostics;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What Outlook says of one mail, by the ways a search hit could be known again by.</summary>
/// <param name="EntryId">The mail's own id.</param>
/// <param name="ReceivedWall"><c>ReceivedTime</c>, Outlook's local time.</param>
/// <param name="CreatedWall"><c>CreationTime</c>, Outlook's local time.</param>
/// <param name="DeliveredUtc">The delivery time as MAPI holds it, in UTC.</param>
/// <param name="Size"><c>Size</c>.</param>
/// <param name="SenderName"><c>SenderName</c>.</param>
/// <param name="ItemKeys">Two keys of its row, asked of the item: the instance key and the row's id.</param>
/// <param name="TableKeys">The same two, and the size, as the folder's table gives them, or what it answered.</param>
/// <param name="AccessorMs">How long the one question for the delivery time took.</param>
public sealed record MailFacts(
    string EntryId, DateTime? ReceivedWall, DateTime? CreatedWall, DateTime? DeliveredUtc, long? Size, string? SenderName,
    string ItemKeys, string TableKeys, double AccessorMs);

public static partial class LiveOutlookTestMailer
{
    private const string PropertyTag = "http://schemas.microsoft.com/mapi/proptag/";

    /// <summary>Reads <see cref="MailFacts"/> of some mails of one store, and nothing else: no text, and nothing is written.</summary>
    public static IReadOnlyList<MailFacts> ReadMailFacts(string storeDisplayName, IReadOnlyList<string> entryIds)
    {
        return WithStore<IReadOnlyList<MailFacts>>(storeDisplayName, "the reading of some mails", (ns, store) =>
        {
            string storeId = (string)store.StoreID;
            var facts = new List<MailFacts>();
            foreach (string entryId in entryIds)
            {
                object? item = null;
                object? accessor = null;
                object? folder = null;
                try
                {
                    item = ns.GetItemFromID(entryId, storeId);
                    dynamic mail = item!;
                    accessor = mail.PropertyAccessor;
                    object held = accessor!;
                    var stopwatch = Stopwatch.StartNew();
                    object? delivered = Value(() => ((dynamic)held).GetProperty(PropertyTag + "0x0E060040"));
                    double took = stopwatch.Elapsed.TotalMilliseconds;
                    folder = mail.Parent;
                    object? subject = Value(() => mail.Subject);
                    facts.Add(new MailFacts(
                        (string)mail.EntryID,
                        Value(() => mail.ReceivedTime) as DateTime?,
                        Value(() => mail.CreationTime) as DateTime?,
                        ComDateValue.FromTableValue(delivered),
                        Value(() => mail.Size) is int size ? size : null,
                        Value(() => mail.SenderName) as string,
                        Told(Value(() => ((dynamic)held).GetProperty(PropertyTag + "0x0FF60102"))) + " "
                            + Told(Value(() => ((dynamic)held).GetProperty(PropertyTag + "0x67F20003"))),
                        KeysInTable(folder!, (string)mail.EntryID, subject as string),
                        took));
                }
                finally
                {
                    Release(folder);
                    Release(accessor);
                    Release(item);
                }
            }

            return facts;
        });
    }

    private static string KeysInTable(object folder, string entryId, string? subject)
    {
        object? table = null;
        object? columns = null;
        try
        {
            table = ((dynamic)folder).GetTable("@SQL=\"urn:schemas:httpmail:subject\" = '" + (subject ?? string.Empty).Replace("'", "''", StringComparison.Ordinal) + "'");
            columns = ((dynamic)table!).Columns;
            var added = new List<string>();
            foreach (string tag in new[] { "0x0FF60102", "0x67F20003", "0x0E080003", "0x0E060040" })
            {
                object? told = Value(() => ((dynamic)columns!).Add(PropertyTag + tag));
                added.Add(tag + "=" + (told is string refused ? refused : "ok"));
                Release(told is string ? null : told);
            }

            if (added.Exists(a => !a.EndsWith("=ok", StringComparison.Ordinal)))
            {
                return string.Join(" ", added);
            }

            while (!(bool)((dynamic)table!).EndOfTable)
            {
                object? row = null;
                try
                {
                    row = ((dynamic)table).GetNextRow();
                    object[] values = (object[])((dynamic)row!).GetValues();
                    if (string.Equals(values[0] as string, entryId, StringComparison.OrdinalIgnoreCase))
                    {
                        return string.Join(" ", values.Skip(values.Length - 4).Select(Told));
                    }
                }
                finally
                {
                    Release(row);
                }
            }

            return "no row of this id";
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return "0x" + ex.HResult.ToString("X8", System.Globalization.CultureInfo.InvariantCulture);
        }
        finally
        {
            Release(columns);
            Release(table);
        }
    }

    /// <summary>A value of Outlook's, or the number of the error it gave in its place, as text.</summary>
    private static object? Value(Func<object?> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return "0x" + ex.HResult.ToString("X8", System.Globalization.CultureInfo.InvariantCulture);
        }
    }

    private static string Told(object? value) => value switch
    {
        null => "null",
        byte[] bytes => Convert.ToHexString(bytes),
        DateTime moment => moment.ToString("HH:mm:ss.fffffff", System.Globalization.CultureInfo.InvariantCulture),
        _ => Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty,
    };
}
