// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What MAPI allocates for an answer belongs to whoever asked, and nothing else frees it: not the session, not the table. So
/// every buffer is given back once, also when a value in it does not read.
/// </summary>
public sealed class MapiBuffersTests : IDisposable
{
    private const uint Number = 0x36020003; // PR_CONTENT_COUNT
    private const uint ManyBytes = 0x36D81102; // PR_ADDITIONAL_REN_ENTRYIDS
    private static readonly int Value = 8 + (2 * IntPtr.Size);

    private readonly List<IntPtr> _made = new();
    private readonly List<IntPtr> _freed = new();
    private readonly OutlookMapiLibrary _mapi;

    public MapiBuffersTests()
    {
        _mapi = new OutlookMapiLibrary(buffer =>
        {
            _freed.Add(buffer);
            return 0;
        });
    }

    public void Dispose() => _made.ForEach(Marshal.FreeHGlobal);

    private IntPtr Make(int bytes)
    {
        IntPtr made = Marshal.AllocHGlobal(bytes);
        Marshal.Copy(new byte[bytes], 0, made, bytes);
        _made.Add(made);
        return made;
    }

    /// <summary>One SPropValue. A list of entries whose length is below zero is the one that does not read.</summary>
    private IntPtr Values(uint tag)
    {
        IntPtr values = Make(Value);
        Marshal.WriteInt32(values, (int)tag);
        Marshal.WriteInt32(values + 8, tag == ManyBytes ? -1 : 7);
        return values;
    }

    /// <summary>One SRowSet, each row with one value.</summary>
    private IntPtr Rows(params uint[] tags)
    {
        IntPtr set = Make(IntPtr.Size + (tags.Length * (8 + IntPtr.Size)));
        Marshal.WriteInt32(set, tags.Length);
        for (int r = 0; r < tags.Length; r++)
        {
            IntPtr row = set + IntPtr.Size + (r * (8 + IntPtr.Size));
            Marshal.WriteInt32(row + 4, 1);
            Marshal.WriteIntPtr(row + 8, Values(tags[r]));
        }

        return set;
    }

    [Fact]
    public void Rows_AreRead_AndEachBufferIsGivenBackOnce()
    {
        List<object?[]> rows = MapiRows.Read(new Table(Rows(Number, Number), Rows()), _mapi, Number);

        Assert.Equal(new object?[] { 7, 7 }, rows.Select(r => r[0]));
        EachIsGivenBackOnce();
    }

    [Fact]
    public void ARowThatDoesNotRead_KeepsNothing_OfItselfOrOfTheRowsAfterIt()
    {
        _ = Assert.ThrowsAny<Exception>(() => MapiRows.Read(new Table(Rows(Number, ManyBytes, Number)), _mapi, Number));
        EachIsGivenBackOnce();
    }

    [Fact]
    public void APropertyThatDoesNotRead_KeepsNothing()
    {
        int Answers(uint[] tags, uint flags, out uint count, out IntPtr values)
        {
            count = 1;
            values = Values(tags[1]);
            return 0;
        }

        Assert.Equal(new object?[] { 7 }, MapiRows.PropertiesOf(Answers, _mapi, Number));
        _ = Assert.ThrowsAny<Exception>(() => MapiRows.PropertiesOf(Answers, _mapi, ManyBytes));
        _ = Assert.ThrowsAny<Exception>(() => MapiRows.PropertyOf(Answers, _mapi, ManyBytes));
        EachIsGivenBackOnce();
    }

    private void EachIsGivenBackOnce() => Assert.Equal(_made.Order(), _freed.Order());

    /// <summary>A table that gives these sets of rows, one after the other.</summary>
    private sealed class Table(params IntPtr[] sets) : IMapiTable
    {
        private int _asked;

        public int SetColumns(uint[] tags, uint flags) => 0;

        public int QueryRows(int count, uint flags, out IntPtr rows)
        {
            rows = sets[_asked++];
            return 0;
        }

        public void GetLastError() => throw new NotSupportedException();

        public void Advise() => throw new NotSupportedException();

        public void Unadvise() => throw new NotSupportedException();

        public void GetStatus() => throw new NotSupportedException();

        public void QueryColumns() => throw new NotSupportedException();

        public void GetRowCount() => throw new NotSupportedException();

        public void SeekRow() => throw new NotSupportedException();

        public void SeekRowApprox() => throw new NotSupportedException();

        public void QueryPosition() => throw new NotSupportedException();

        public void FindRow() => throw new NotSupportedException();

        public void Restrict() => throw new NotSupportedException();

        public void CreateBookmark() => throw new NotSupportedException();

        public void FreeBookmark() => throw new NotSupportedException();

        public void SortTable() => throw new NotSupportedException();

        public void QuerySortOrder() => throw new NotSupportedException();
    }
}
