// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook's list of mailboxes, which one call reads and all others use for five minutes.
/// <para>
/// The Outlook that comes after this one can run with another profile, so the list goes when Outlook does. Otherwise a tool
/// would look for a mail in mailboxes that are not there, and know nothing of the ones that are.
/// </para>
/// <para>
/// No call waits without end for a list that another one reads. When Outlook hangs, outlook_health, which has 5 seconds, has to
/// answer while a search still waits.
/// </para>
/// </summary>
public sealed class StoreListAfterOutlookTests
{
    private static readonly TimeSpan Ample = TimeSpan.FromSeconds(30);

    [Fact]
    public void TheMailboxesAreAskedForAgain_OnceOutlookHasGone()
    {
        using Scene scene = new();
        scene.Move();
        scene.Move();
        Assert.Equal(1, scene.Asked);

        scene.Gateway.SayOutlookIsGone();

        scene.Move();
        scene.Move();
        Assert.Equal(2, scene.Asked);
    }

    [Fact]
    public async Task AListAskedForBeforeOutlookWent_IsOld_AlsoWhenItComesLater()
    {
        using Scene scene = new(waits: 1);
        Task first = scene.StartMove();
        await Task.Run(scene.Gateway.SayOutlookIsGone).WaitAsync(Ample);
        scene.LetOutlookAnswer();
        await first.WaitAsync(Ample);

        scene.Move();
        Assert.Equal(2, scene.Asked);
    }

    [Fact]
    public async Task TwoCallsOfOneMoment_AskOnce()
    {
        using Scene scene = new(waits: 1);

        // Longer than the product's second: on a busy machine this test can take more than that to go on, and the second call then
        // asks by itself, as it should.
        scene.Service.StoreListWaitMs = (int)Ample.TotalMilliseconds;
        Task first = scene.StartMove();
        Task second = Threads.StartedAndWaiting(scene.Move);
        scene.LetOutlookAnswer();

        await Task.WhenAll(first, second).WaitAsync(Ample);
        Assert.Equal(1, scene.Asked);
    }

    [Fact]
    public async Task ACallDoesNotWaitWithoutEnd_ForTheListAnotherOneReads()
    {
        using Scene scene = new(waits: 1);
        Task first = scene.StartMove();

        await Task.Run(scene.Move).WaitAsync(Ample);
        Assert.Equal(2, scene.Asked);
        Assert.False(first.IsCompleted, "the first call should still wait for its list; without that this test proves nothing");

        scene.LetOutlookAnswer();
        await first.WaitAsync(Ample);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public async Task WithAListThatDoesNotCome_OutlookHealthAnswers_AndSaysThatOutlookDoesNot()
    {
        using Scene scene = new(waits: int.MaxValue);
        Task search = scene.StartMove();
        scene.Service.OutlookRuns = () => true;
        scene.Service.LookAtOutlook = () => new OutlookStartObservation(
            DateTime.UtcNow, new OutlookLivenessSnapshot(OutlookLivenessState.Hung, "what a test saw", null, null, IntPtr.Zero, true), null,
            AddInStartupStamp.Evaluate(null, null, null, null, null, null), connectLockHeldElsewhere: false, connectLockAbandoned: false, connect: null);

        Stopwatch took = Stopwatch.StartNew();
        HealthOutcome health = await Task.Run(scene.Service.Health).WaitAsync(Ample);

        Assert.True(took.Elapsed < TimeSpan.FromSeconds(15), $"it took {took.Elapsed.TotalSeconds:F1} s");
        Assert.False(search.IsCompleted, "the call before it should still wait for Outlook; without that this test proves nothing");
        Assert.False(health.Outlook.Responding);
        Assert.Equal("degraded", health.Status);
        Assert.Contains(health.Problems!, p => p.Contains("not respond", StringComparison.Ordinal));
        Assert.Equal(1, scene.Asked);

        scene.LetOutlookAnswer();
        await search.WaitAsync(Ample);
    }

    /// <summary>An Outlook with no mailbox beside the one it opens by itself, and a call that needs the list of them.</summary>
    private sealed class Scene : IDisposable
    {
        private readonly ManualResetEventSlim _answers = new();
        private readonly SemaphoreSlim _isAsked = new(0);
        private readonly int _waits;
        private int _asked;

        /// <param name="waits">How many of the questions for the list wait for <see cref="LetOutlookAnswer"/>, from the first on.</param>
        internal Scene(int waits = 0)
        {
            _waits = waits;
            Gateway = new DirectGateway(ForwardingSession.Create(Answer, defaultsForTheRest: true));
            Service = new MailService(Gateway, null, new StubIndexClient(Array.Empty<string>(), DateTime.UtcNow));
        }

        internal DirectGateway Gateway { get; }

        internal MailService Service { get; }

        /// <summary>How often Outlook was asked for its mailboxes.</summary>
        internal int Asked => Volatile.Read(ref _asked);

        internal void LetOutlookAnswer() => _answers.Set();

        internal void Move() => _ = Service.MoveMail(new[] { new string('A', 96) }, TestFolders.FolderId("Work", "Archive"));

        /// <summary>The same on a thread of its own, once Outlook has the question.</summary>
        internal Task StartMove()
        {
            Task move = Task.Run(Move);
            Assert.True(_isAsked.Wait(Ample), "Outlook was not asked for its mailboxes");
            return move;
        }

        public void Dispose()
        {
            // The event outlives the call that still waits for it.
            LetOutlookAnswer();
            Service.Dispose();
        }

        private object? Answer(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    int asked = Interlocked.Increment(ref _asked);
                    _isAsked.Release();
                    if (asked <= _waits)
                    {
                        _answers.Wait();
                    }

                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryMoveItemToFolder):
                    // Not in the mailbox Outlook opens by itself, so the others are asked for.
                    args![3] = "ItemNotFound";
                    return null;
                default:
                    return null;
            }
        }
    }
}
