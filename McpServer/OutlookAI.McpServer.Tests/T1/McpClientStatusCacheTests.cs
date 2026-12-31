// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The RegisterAI reading outlook_health shows (Q246; the coordinator's rule of 2026-12-15, under the
/// maintainer's): never taken inside a call, at most ten minutes old, one new reading at a time and,
/// across the user's processes, one at a time too. A store in memory, a clock and a background queue
/// the test runs itself stand in for the registry, the time and the thread pool.
/// </summary>
public sealed class McpClientStatusCacheTests
{
    private sealed class MemoryStore : IMcpClientStatusStore
    {
        public McpClientStatusReading? Reading { get; set; }

        public DateTime ReadUtc { get; set; }

        public int Writes { get; private set; }

        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc)
        {
            reading = Reading!;
            readUtc = ReadUtc;
            return Reading != null;
        }

        public void Write(McpClientStatusReading reading, DateTime readUtc)
        {
            Reading = reading;
            ReadUtc = readUtc;
            Writes++;
        }

        public void Forget()
        {
            Reading = null;
        }
    }

    private sealed class Rig
    {
        public MemoryStore Store { get; } = new MemoryStore();

        public DateTime Now { get; set; } = new DateTime(2026, 12, 15, 12, 0, 0, DateTimeKind.Utc);

        public List<Action> Queued { get; } = new();

        public int Taken { get; private set; }

        public bool ClaimFree { get; set; } = true;

        /// <summary>How long each claim was waited for.</summary>
        public List<TimeSpan> Waited { get; } = new();

        /// <summary>What the process that has the claim does before it lets go.</summary>
        public Action WhileWaiting { get; set; } = () => { };

        public McpClientStatusCache Cache()
        {
            return new McpClientStatusCache(
                Store,
                () =>
                {
                    Taken++;
                    return new McpClientStatusReading(null, null);
                },
                () => Now,
                Queued.Add,
                wait =>
                {
                    Waited.Add(wait);
                    WhileWaiting();
                    return ClaimFree ? new Claim() : null;
                });
        }

        public void RunQueued()
        {
            List<Action> run = Queued.ToList();
            Queued.Clear();
            foreach (Action action in run)
                action();
        }
    }

    private sealed class Claim : IDisposable
    {
        public void Dispose()
        {
        }
    }

    private static McpClientStatusReading Answered() => new McpClientStatusReading(null, null);

    [Fact]
    public void AFreshReadingIsShown_AndRegisterAiIsNotAsked()
    {
        var rig = new Rig();
        rig.Store.Reading = Answered();
        rig.Store.ReadUtc = rig.Now.AddMinutes(-9);

        McpClientStatusSnapshot snapshot = rig.Cache().Current();

        Assert.True(snapshot.Fresh);
        Assert.False(snapshot.Refreshing);
        Assert.Same(rig.Store.Reading, snapshot.Reading);
        Assert.Empty(rig.Queued);
        Assert.Equal(0, rig.Taken);
    }

    [Fact]
    public void AnOlderReadingIsNotShown_AndANewOneIsTakenInTheBackground_NotInTheCall()
    {
        var rig = new Rig();
        rig.Store.Reading = Answered();
        rig.Store.ReadUtc = rig.Now.AddMinutes(-11);
        McpClientStatusCache cache = rig.Cache();

        McpClientStatusSnapshot snapshot = cache.Current();

        Assert.False(snapshot.Fresh);
        Assert.True(snapshot.Refreshing);
        Assert.Null(snapshot.Reading);
        Assert.Equal(rig.Now.AddMinutes(-11), snapshot.ReadUtc);
        Assert.Equal(0, rig.Taken);
        Assert.Single(rig.Queued);

        rig.RunQueued();

        Assert.Equal(1, rig.Taken);
        Assert.Equal(rig.Now, rig.Store.ReadUtc);
        Assert.True(cache.Current().Fresh);
    }

    [Fact]
    public void ManyCallsWhileOneReadingIsBeingTakenStartOnlyThatOne()
    {
        var rig = new Rig();
        McpClientStatusCache cache = rig.Cache();

        for (int i = 0; i < 5; i++)
            Assert.True(cache.Current().Refreshing);

        Assert.Single(rig.Queued);
        rig.RunQueued();
        Assert.Equal(1, rig.Taken);
    }

    [Fact]
    public void WhileAnotherProcessHoldsTheClaim_NothingIsTaken_AndTheNextCallTriesAgain()
    {
        var rig = new Rig { ClaimFree = false };
        McpClientStatusCache cache = rig.Cache();

        Assert.True(cache.Current().Refreshing);
        rig.RunQueued();
        Assert.Equal(0, rig.Taken);
        Assert.Equal(0, rig.Store.Writes);
        Assert.Equal(TimeSpan.Zero, Assert.Single(rig.Waited));

        rig.ClaimFree = true;
        Assert.True(cache.Current().Refreshing);
        rig.RunQueued();
        Assert.Equal(1, rig.Taken);
    }

    [Fact]
    public void AReadingAnotherProcessTookMeanwhileIsNotTakenAgain()
    {
        var rig = new Rig();
        McpClientStatusCache cache = rig.Cache();
        Assert.True(cache.Current().Refreshing);

        rig.Store.Write(Answered(), rig.Now);
        rig.RunQueued();

        Assert.Equal(0, rig.Taken);
        Assert.Equal(1, rig.Store.Writes);
    }

    /// <summary>OutlookAI Settings wait for the answer: for a pass that is going, whose own reading they then show, and else for a new one.</summary>
    [Fact]
    public void APersonWaitsForTheReading_AndGetsTheOneOfThePassThatRan()
    {
        var rig = new Rig();
        McpClientStatusReading taken = rig.Cache().Read();
        Assert.Equal((1, 1), (rig.Taken, rig.Store.Writes));
        Assert.Same(taken, rig.Store.Reading);
        Assert.Equal(McpClientReconciler.ClaimWait, Assert.Single(rig.Waited));
        Assert.Empty(rig.Queued);

        rig.Store.Forget();
        McpClientStatusReading passed = Answered();
        rig.WhileWaiting = () => rig.Store.Write(passed, rig.Now);
        Assert.Same(passed, rig.Cache().Read());
        Assert.Equal(1, rig.Taken);

        rig.ClaimFree = false;
        Assert.Contains("another OutlookAI process is still busy", rig.Cache().Read().Problem, StringComparison.Ordinal);
        rig.WhileWaiting = () => throw new IOException("no mutex.");
        Assert.Equal("no mutex", rig.Cache().Read().Problem);
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(-10, true)]
    [InlineData(-11, false)]
    [InlineData(1, true)]
    [InlineData(2, false)]
    public void AReadingIsFreshForTenMinutes_AndOneFromTheFutureOnlyWithinAMinute(int minutesAgoSigned, bool fresh)
    {
        var now = new DateTime(2026, 12, 15, 12, 0, 0, DateTimeKind.Utc);

        Assert.Equal(fresh, McpClientStatusCache.IsFresh(now.AddMinutes(minutesAgoSigned), now));
        Assert.Equal(TimeSpan.FromMinutes(10), McpClientStatusCache.MaxAge);
    }

    [Fact]
    public void AStoreThatThrowsIsNoReading_AndTheCallStillAnswers()
    {
        var cache = new McpClientStatusCache(new ThrowingStore(), () => Answered(), () => DateTime.UtcNow, _ => { }, _ => null);

        McpClientStatusSnapshot snapshot = cache.Current();

        Assert.False(snapshot.Fresh);
        Assert.Null(snapshot.ReadUtc);
    }

    private sealed class ThrowingStore : IMcpClientStatusStore
    {
        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc) => throw new IOException("the key is locked");

        public void Write(McpClientStatusReading reading, DateTime readUtc) => throw new IOException("the key is locked");

        public void Forget() => throw new IOException("the key is locked");
    }
}
