using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The thread that asks mailboxes something through MAPI, and the restriction to mails since a moment as MAPI reads it (question 260). What
/// mailboxes answer is measured live.
/// </summary>
public sealed class MapiQuestionTests
{
    private const int Patiently = 30_000;

    [Fact]
    public void OneQuestionIsAnsweredAfterTheOther_OnOneThread()
    {
        WaitingLine line = new("test");
        List<(int Question, int Thread)> asked = new();

        for (int i = 1; i <= 3; i++)
        {
            Assert.Null(line.Ask(Patiently, _ => asked.Add((i, Environment.CurrentManagedThreadId))));
        }

        Assert.Equal(new[] { 1, 2, 3 }, asked.Select(a => a.Question));
        int thread = Assert.Single(asked.Select(a => a.Thread).Distinct());
        Assert.NotEqual(Environment.CurrentManagedThreadId, thread);
    }

    [Fact]
    public async Task TwoAtOnce_AreBothAnswered()
    {
        WaitingLine line = new("test");
        using ManualResetEventSlim begun = new();
        using ManualResetEventSlim goOn = new();
        Task<string?> first = Task.Run(() => line.Ask(Patiently, _ =>
        {
            begun.Set();
            goOn.Wait();
        }));
        begun.Wait();
        bool answered = false;
        Task<string?> second = Task.Run(() => line.Ask(Patiently, _ => answered = true));

        goOn.Set();

        Assert.Null(await first);
        Assert.Null(await second);
        Assert.True(answered);
    }

    [Fact]
    public void BehindAQuestionThatHangs_NobodyWaits_AndItIsToldThatItsCallerIsGone()
    {
        WaitingLine line = new("test");
        using ManualResetEventSlim goOn = new();
        using ManualResetEventSlim ended = new();
        bool toldSo = false;

        string? hung = line.Ask(50, isGivenUp =>
        {
            goOn.Wait();
            toldSo = isGivenUp();
            ended.Set();
        });
        bool answered = false;
        string? next = line.Ask(Patiently, _ => answered = true);

        Assert.Equal("no answer in 0.05 seconds", hung);
        Assert.Equal("an earlier question has had no answer yet", next);
        Assert.False(answered);

        goOn.Set();
        Assert.True(ended.Wait(Patiently));
        Assert.True(toldSo);
        Assert.True(SpinWait.SpinUntil(() => line.Ask(Patiently, _ => answered = true) == null, Patiently), "the line never went on");
        Assert.True(answered);
    }

    [Fact]
    public void WhatWentWrong_IsTheAnswer_AndTheNextQuestionIsAsked()
    {
        WaitingLine line = new("test");

        Assert.Equal("it broke", line.Ask(Patiently, _ => throw new InvalidOperationException("it broke")));
        Assert.Null(line.Ask(Patiently, _ => { }));
    }

    [Fact]
    public void MailsSinceAMoment_AreThoseReceivedOrSentThenOrLater()
    {
        DateTime since = new(2026, 12, 29, 4, 30, 0, DateTimeKind.Utc);
        TableOfRestrictions table = new();

        MapiRows.RestrictToSince(table, since, 0x0E060040, 0x00390040);

        // RES_OR (1) of two RES_PROPERTY (4), each RELOP_GE (3) with the property and its value.
        Assert.Equal("1[4 3 0E060040 0E060040=" + since.ToFileTimeUtc() + ", 4 3 00390040 00390040=" + since.ToFileTimeUtc() + "]", table.Asked);
    }

    [Theory]
    [InlineData(SpecialFolders.ValidFolderMaskSchema, 0x35DF0003)]
    [InlineData(SpecialFolders.DraftsEntryIdSchema, 0x36D70102)]
    [InlineData(SpecialFolders.AdditionalRenEntryIdsSchema, 0x36D81102)]
    [InlineData(SpecialFolders.ParentEntryIdSchema, 0x0E090102)]
    public void APropertyOutlookNamesByItsTag_IsAskedOfMapiByThatTag(string schemaName, uint tag)
    {
        Assert.Equal(tag, MapiSpecialFolderStore.TagOf(schemaName));
    }

    [Fact]
    public void APropertyWithAnotherKindOfName_IsRefused()
    {
        Assert.Throws<ArgumentException>(() => MapiSpecialFolderStore.TagOf("urn:schemas:httpmail:subject"));
    }

    /// <summary>A table that writes down how it is restricted.</summary>
    private sealed class TableOfRestrictions : IMapiTable
    {
        internal string? Asked { get; private set; }

        public int Restrict(IntPtr restriction, uint flags)
        {
            int size = 4 * IntPtr.Size;
            IntPtr parts = Marshal.ReadIntPtr(restriction + (2 * IntPtr.Size));
            Asked = Marshal.ReadInt32(restriction) + "[" + string.Join(", ", Enumerable.Range(0, Marshal.ReadInt32(restriction + IntPtr.Size)).Select(i =>
            {
                IntPtr part = parts + (i * size);
                IntPtr value = Marshal.ReadIntPtr(part + IntPtr.Size + 8);
                return $"{Marshal.ReadInt32(part)} {Marshal.ReadInt32(part + IntPtr.Size)} {Marshal.ReadInt32(part + IntPtr.Size + 4):X8} "
                    + $"{Marshal.ReadInt32(value):X8}={Marshal.ReadInt64(value + 8)}";
            })) + "]";
            return 0;
        }

        public void GetLastError() => throw new NotSupportedException();

        public void Advise() => throw new NotSupportedException();

        public void Unadvise() => throw new NotSupportedException();

        public void GetStatus() => throw new NotSupportedException();

        public int SetColumns(uint[] tags, uint flags) => throw new NotSupportedException();

        public void QueryColumns() => throw new NotSupportedException();

        public void GetRowCount() => throw new NotSupportedException();

        public void SeekRow() => throw new NotSupportedException();

        public void SeekRowApprox() => throw new NotSupportedException();

        public void QueryPosition() => throw new NotSupportedException();

        public void FindRow() => throw new NotSupportedException();

        public void CreateBookmark() => throw new NotSupportedException();

        public void FreeBookmark() => throw new NotSupportedException();

        public void SortTable() => throw new NotSupportedException();

        public void QuerySortOrder() => throw new NotSupportedException();

        public int QueryRows(int count, uint flags, out IntPtr rows) => throw new NotSupportedException();
    }
}
