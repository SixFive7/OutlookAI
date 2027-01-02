// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The table of a folder or a conversation of a <see cref="StandInOutlook"/>: rows by the names of the columns, where a cell without a
/// value is null. Public, with public members, because the session's calls are bound from another assembly.
/// </summary>
public sealed class StandInMailTable
{
    private readonly List<IReadOnlyDictionary<string, object?>> _rows;
    private int _next;

    internal StandInMailTable(IEnumerable<IReadOnlyDictionary<string, object?>> rows) => _rows = rows.ToList();

    public StandInColumns Columns { get; } = new(refused: null);

    public bool EndOfTable => _next >= _rows.Count;

    public object?[,] GetArray(int rows)
    {
        object?[,] page = new object?[Math.Min(rows, _rows.Count - _next), Columns.Count];
        for (int r = 0; r < page.GetLength(0); r++)
        {
            object?[] row = Next();
            for (int c = 0; c < row.Length; c++)
            {
                page[r, c] = row[c];
            }
        }

        return page;
    }

    public StandInMailRow GetNextRow() => new(Next());

    /// <summary>It is in this order already.</summary>
    public void Sort(string property, bool descending)
    {
    }

    private object?[] Next()
    {
        IReadOnlyDictionary<string, object?> row = _rows[_next++];
        return Enumerable.Range(1, Columns.Count).Select(c => row.GetValueOrDefault(Columns[c].Name)).ToArray();
    }
}

/// <summary>One row of it.</summary>
public sealed class StandInMailRow
{
    private readonly object?[] _values;

    internal StandInMailRow(object?[] values) => _values = values;

    public object?[] GetValues() => _values;
}

/// <summary>The conversation of a mail: the members Outlook lists, each with the date its table has, null where it has none.</summary>
public sealed class StandInConversation
{
    private readonly (StandInMailItem Mail, DateTime? Dated)[] _members;

    internal StandInConversation(params (StandInMailItem, DateTime?)[] members) => _members = members;

    public StandInMailTable GetTable() => new(_members.Select(
        m => new Dictionary<string, object?> { ["EntryID"] = m.Mail.EntryID, ["ReceivedTime"] = m.Dated }));
}

/// <summary>What a folder of a <see cref="StandInMailbox"/> says of itself when it is asked for several properties at once.</summary>
public sealed class StandInMailFolderProperties
{
    private readonly StandInMailFolder _folder;

    internal StandInMailFolderProperties(StandInMailFolder folder) => _folder = folder;

    public object GetProperty(string name) => throw StandInStore.NotFound();

    public object[] GetProperties(object[] names) => names.Select(name => ((string)name)[^10..] switch
    {
        "0x3001001F" => _folder.Name,
        "0x360A000B" => false,
        "0x0FFF0102" => Convert.FromHexString(_folder.Id),
        "0x3613001F" => "IPF.Note",
        _ => (object)unchecked((int)0x8004010F),
    }).ToArray();
}
