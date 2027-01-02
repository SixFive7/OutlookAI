// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where the four columns of the census sit in a row of a folder's table, -1 for a column that the table does not have, and
/// the name the table gives its received-time column. Worked out once per folder: <c>Table.Columns</c> is a COM collection,
/// and each look at it costs a call to Outlook, which is slow for an Exchange mailbox.
/// </summary>
public readonly struct CensusColumnMap
{
    /// <summary>
    /// Every index is a zero-based position in a row's values, or -1. <paramref name="receivedSpelling"/> is the
    /// received-time column's name as the table reports it, or null when the table has none.
    /// </summary>
    public CensusColumnMap(int id, int subject, int received, int size, int columnCount, string? receivedSpelling)
    {
        Id = id;
        Subject = subject;
        Received = received;
        Size = size;
        ColumnCount = columnCount;
        ReceivedSpelling = receivedSpelling;
    }

    /// <summary>Position of the EntryID. A row without one names no item.</summary>
    public int Id { get; }

    /// <summary>
    /// Position of the subject, which is read to set one boolean and is never kept. The column has to be there: without it
    /// every item would read as untagged, and the message about an item that the tests removed themselves would say that
    /// nobody can tell who did.
    /// </summary>
    public int Subject { get; }

    /// <summary>Position of the received time: half of the fingerprint that survives a move.</summary>
    public int Received { get; }

    /// <summary>
    /// The received-time column's name as the table reports it, one of <see cref="CensusTableRow.ReceivedColumnNames"/>, or
    /// null when the table has none. It decides the zone of the dates: a table gives local time under the name
    /// <c>ReceivedTime</c> and UTC under <c>urn:schemas:httpmail:datereceived</c>.
    /// </summary>
    public string? ReceivedSpelling { get; }

    /// <summary>Position of the size: the other half.</summary>
    public int Size { get; }

    /// <summary>How many columns the table has, to check the shape of a block of rows.</summary>
    public int ColumnCount { get; }

    /// <summary>
    /// True when the table has all that the census needs; without one of the four the folder is counted. Without a
    /// fingerprint a mail that somebody files during a run would look removed and fail the run, and without a subject nobody
    /// could tell whose item it was. Without the name of the received-time column its dates could be in either of two zones,
    /// so one item could get two fingerprints. Only a map made by hand can lack that name.
    /// </summary>
    public bool IsUsable => Id >= 0 && Subject >= 0 && Received >= 0 && Size >= 0 && ReceivedSpelling != null;
}

/// <summary>
/// Turns one row of a folder's <c>Table</c> into a <see cref="CensusItem"/>.
/// <para>
/// A subject comes in, sets one boolean and is dropped. Nothing made here holds a subject, a sender or a body, so nothing of
/// another mailbox can reach a log or a message.
/// </para>
/// <para>
/// Apart from the COM calls, so that T1 holds what the tripwire compares and what is dropped.
/// </para>
/// </summary>
public static class CensusTableRow
{
    /// <summary>
    /// The names tried for the received-time column, in order. Microsoft documents the second for <c>Columns.Add</c>; the
    /// first is what the object model calls the property.
    /// </summary>
    public static IReadOnlyList<string> ReceivedColumnNames { get; } =
        new[] { "ReceivedTime", "urn:schemas:httpmail:datereceived" };

    /// <summary>
    /// The names tried for the size. The second is the MAPI property behind it (PR_MESSAGE_SIZE, 0x0E08, a long), for a
    /// table that does not know <c>Size</c>, which Outlook computes.
    /// </summary>
    public static IReadOnlyList<string> SizeColumnNames { get; } =
        new[] { "Size", "http://schemas.microsoft.com/mapi/proptag/0x0E080003" };

    /// <summary>The name of the EntryID column, which every table has.</summary>
    public static IReadOnlyList<string> IdColumnNames { get; } = new[] { "EntryID" };

    /// <summary>The names tried for the subject column, which every table has too.</summary>
    public static IReadOnlyList<string> SubjectColumnNames { get; } =
        new[] { "Subject", "urn:schemas:httpmail:subject" };

    /// <summary>
    /// Finds the columns by the names the table reports after they were added: <c>Columns.Add</c> can accept a name that the
    /// rows then do not have.
    /// </summary>
    public static CensusColumnMap MapColumns(IReadOnlyList<string> names)
    {
        ArgumentNullException.ThrowIfNull(names);
        int received = IndexOfColumn(names, ReceivedColumnNames);
        return new CensusColumnMap(
            IndexOfColumn(names, IdColumnNames),
            IndexOfColumn(names, SubjectColumnNames),
            received,
            IndexOfColumn(names, SizeColumnNames),
            names.Count,
            received >= 0 ? names[received] : null);
    }

    /// <summary>
    /// Accepts a block of rows only when it has exactly the rows that were asked for and the table's number of columns.
    /// <para>
    /// The array has no labels, so rows and columns the wrong way round would not fail: they would read as items that do not
    /// exist. Only a block with as many rows as columns passes this check when it is turned round, and the checks on the
    /// EntryID in <see cref="ProjectRows(Array, CensusColumnMap, List{CensusItem}, HashSet{string})"/> refuse that one.
    /// </para>
    /// <para>
    /// A block with fewer rows than asked for is refused too: the folder changed while it was read.
    /// </para>
    /// </summary>
    public static bool TryReadBlock(object? batch, int wantedRows, int columnCount, out Array? rows)
    {
        rows = batch as Array;
        if (rows == null
            || rows.Rank != 2
            || rows.GetLength(0) != wantedRows
            || rows.GetLength(1) != columnCount)
        {
            rows = null;
            return false;
        }

        return true;
    }

    /// <summary>
    /// Adds the items of one block to <paramref name="walked"/>, or returns false when a row names no item. An item that the
    /// census did not record looks exactly like one that was deleted, so one bad row gives up the list of the whole folder.
    /// <para>
    /// The first index comes from the array: a COM array may start at any number.
    /// </para>
    /// <para>
    /// Dates under the name <c>ReceivedTime</c> are read in this machine's zone, which is the zone Outlook gives them in.
    /// The other overload takes the zone, so that a test can set its own.
    /// </para>
    /// </summary>
    public static bool ProjectRows(Array rows, CensusColumnMap columns, List<CensusItem> walked, HashSet<string> seen)
    {
        return ProjectRows(rows, columns, walked, seen, TimeZoneInfo.Local);
    }

    /// <summary>The same, with the zone in which a <c>ReceivedTime</c> column gives its dates.</summary>
    public static bool ProjectRows(
        Array rows, CensusColumnMap columns, List<CensusItem> walked, HashSet<string> seen, TimeZoneInfo localZone)
    {
        ArgumentNullException.ThrowIfNull(rows);
        ArgumentNullException.ThrowIfNull(walked);
        ArgumentNullException.ThrowIfNull(seen);
        ArgumentNullException.ThrowIfNull(localZone);
        if (rows.Rank != 2)
        {
            return false;
        }

        foreach (object?[] values in Rows(rows))
        {
            CensusItem? item = Project(values, columns, localZone);
            if (item == null || !seen.Add(item.Value.Id))
            {
                // A row without an id, or the same item twice: the folder changed while it was read.
                return false;
            }

            walked.Add(item.Value);
        }

        return true;
    }

    /// <summary>The rows of a two-dimensional block, each as an array.</summary>
    internal static IEnumerable<object?[]> Rows(Array block)
    {
        int rowBase = block.GetLowerBound(0);
        int columnBase = block.GetLowerBound(1);
        int columnCount = block.GetLength(1);
        for (int r = 0; r < block.GetLength(0); r++)
        {
            object?[] values = new object?[columnCount];
            for (int c = 0; c < columnCount; c++)
            {
                values[c] = block.GetValue(rowBase + r, columnBase + c);
            }

            yield return values;
        }
    }

    /// <summary>
    /// One row of a contacts folder's or a calendar's table (EntryID, subject, last change, size), or null when it names no
    /// item. A contact's row (<paramref name="withState"/>) without a last change or a size gives null too: a change would
    /// go unseen. The last change is only compared with itself, so its zone does not matter.
    /// </summary>
    internal static CensusItem? ProjectContactOrAppointment(object?[] values, bool withState)
    {
        if (values.Length < 4 || values[0] is not string id || id.Length == 0)
        {
            return null;
        }

        string? state = null;
        if (withState)
        {
            if (values[2] is not DateTime changed || ReadSize(values[3]) is not long size)
            {
                return null;
            }

            state = changed.Ticks.ToString(CultureInfo.InvariantCulture) + "/" + size.ToString(CultureInfo.InvariantCulture);
        }

        return new CensusItem(id, null, LiveOutlookTestMailer.MentionsSubjectTag(values[1] as string), state);
    }

    /// <summary>
    /// The item of one row, or null when the row names none. Null is no row to pass over: the caller gives up the folder's
    /// list and counts it, because an item that is not recorded looks like one that was deleted.
    /// </summary>
    /// <param name="values">One row's values, in the order of the table's columns.</param>
    /// <param name="columns">Where the columns sit. Has to be <see cref="CensusColumnMap.IsUsable"/>.</param>
    /// <param name="localZone">The zone in which a <c>ReceivedTime</c> column gives its dates: the machine's, or a test's own.</param>
    public static CensusItem? Project(object?[] values, CensusColumnMap columns, TimeZoneInfo localZone)
    {
        ArgumentNullException.ThrowIfNull(values);
        ArgumentNullException.ThrowIfNull(localZone);
        if (!columns.IsUsable || columns.Id >= values.Length || columns.Subject >= values.Length)
        {
            return null;
        }

        if (values[columns.Id] is not string id || id.Length == 0)
        {
            return null;
        }

        string? subject = values[columns.Subject] as string;
        bool tagged = LiveOutlookTestMailer.MentionsSubjectTag(subject);

        return new CensusItem(
            id,
            Fingerprint(Value(values, columns.Received), Value(values, columns.Size), columns.ReceivedSpelling!, localZone),
            tagged);
    }

    /// <summary>
    /// The key that survives a move: the moment an item was received and its size. Null when one is missing, which is normal
    /// for a draft and for a report, and means only that the item cannot be followed to another folder.
    /// </summary>
    /// <param name="received">The row's received time.</param>
    /// <param name="size">The row's size.</param>
    /// <param name="receivedSpelling">The received-time column's name as the table reports it.</param>
    /// <param name="localZone">The zone in which a <c>ReceivedTime</c> column gives its dates.</param>
    public static string? Fingerprint(object? received, object? size, string receivedSpelling, TimeZoneInfo localZone)
    {
        ArgumentNullException.ThrowIfNull(receivedSpelling);
        ArgumentNullException.ThrowIfNull(localZone);
        DateTime? utc = ReadUtc(received, receivedSpelling, localZone);
        long? bytes = ReadSize(size);
        if (utc == null || bytes == null)
        {
            return null;
        }

        return utc.Value.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture)
            + "/" + bytes.Value.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// A table's date as UTC, by the function that the product uses. The name under which the column was added decides the
    /// zone: local time under <c>ReceivedTime</c>, UTC under <c>urn:schemas:httpmail:datereceived</c>. Without the name, an
    /// item read under one name in one folder and under the other in the next would get two fingerprints, and a mail that
    /// was only filed would look lost.
    /// </summary>
    private static DateTime? ReadUtc(object? value, string receivedSpelling, TimeZoneInfo localZone)
    {
        return OutlookAI.Core.Com.ComDateValue.FromTableValue(value, receivedSpelling, localZone);
    }

    /// <summary>
    /// A table's size in bytes. COM may hand it over as any of these types, and a conversion that depends on the machine's
    /// language must not decide whether two censuses agree.
    /// </summary>
    private static long? ReadSize(object? value)
    {
        return value switch
        {
            int i => i,
            long l => l,
            short s => s,
            uint u => u,
            double d => (long)d,
            string text when long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long parsed)
                => parsed,
            _ => null,
        };
    }

    private static object? Value(object?[] values, int index)
    {
        return index >= 0 && index < values.Length ? values[index] : null;
    }

    /// <summary>Position of the first accepted name that the table has, or -1. When it has both, the object model's own name wins.</summary>
    private static int IndexOfColumn(IReadOnlyList<string> names, IReadOnlyList<string> spellings)
    {
        foreach (string spelling in spellings)
        {
            for (int i = 0; i < names.Count; i++)
            {
                if (string.Equals(names[i], spelling, StringComparison.OrdinalIgnoreCase))
                {
                    return i;
                }
            }
        }

        return -1;
    }
}
