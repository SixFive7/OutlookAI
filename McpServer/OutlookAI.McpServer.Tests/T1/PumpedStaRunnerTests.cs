// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one thread that talks to Outlook (<see cref="PumpedStaRunner"/>). Every call waits for it, so work that it never runs
/// and never refuses would leave its caller waiting for good.
/// </summary>
public sealed class PumpedStaRunnerTests
{
    private const uint AnyMessage = 0x8001;
    private static readonly TimeSpan TooLong = TimeSpan.FromSeconds(10);

    [Fact]
    public void Work_RunsOnTheOneThread_AndItsFailureReachesTheCaller()
    {
        using PumpedStaRunner runner = new("test");
        int thread = runner.Run(() => Environment.CurrentManagedThreadId);
        Assert.NotEqual(Environment.CurrentManagedThreadId, thread);
        Assert.Equal(ApartmentState.STA, runner.Run(() => Thread.CurrentThread.GetApartmentState()));
        Assert.Equal("what went wrong", Assert.Throws<InvalidOperationException>(() => runner.Run(() => throw new InvalidOperationException("what went wrong"))).Message);
        Assert.Equal(thread, runner.Run(() => Environment.CurrentManagedThreadId));
    }

    [Fact]
    public async Task WorkFromTheThreadItself_RunsAtOnce()
    {
        using PumpedStaRunner runner = new("test");
        Assert.Equal(7, await Task.Run(() => runner.Run(() => runner.Run(() => 7))).WaitAsync(TooLong));
    }

    /// <summary>Outlook's answers come as messages, so a wait inside a call has to let them through.</summary>
    [Fact]
    public void AWaitInsideWork_TakesTheThreadsMessages()
    {
        using PumpedStaRunner runner = new("test");
        bool left = runner.Run(() =>
        {
            Assert.True(PostThreadMessageW(GetCurrentThreadId(), AnyMessage, IntPtr.Zero, IntPtr.Zero));
            PumpedStaRunner.PumpedWait(50);
            return PeekMessageW(out _, IntPtr.Zero, AnyMessage, AnyMessage, 0);
        });
        Assert.False(left);
    }

    [Fact]
    public async Task WorkForAThreadThatHasEnded_IsRefused()
    {
        PumpedStaRunner disposed = new("test");
        disposed.Dispose();
        _ = Assert.Throws<ObjectDisposedException>(() => disposed.Run(() => 1));

        // Somebody else's code on the thread can end it, with the message that ends every message loop.
        using PumpedStaRunner quit = new("test");
        Thread ended = quit.Run(() =>
        {
            PostQuitMessage(0);
            return Thread.CurrentThread;
        });
        Assert.True(ended.Join(TooLong));
        _ = await Assert.ThrowsAsync<ObjectDisposedException>(() => Task.Run(() => quit.Run(() => 1)).WaitAsync(TooLong));
    }

    /// <summary>A message can be handled at the moment the thread is told to end: both the message and the word to end count.</summary>
    [Fact]
    public async Task AThreadToldToEndWhileItHandlesAMessage_Ends()
    {
        FieldInfo toldToEnd = typeof(PumpedStaRunner).GetField("_shutdown", BindingFlags.Instance | BindingFlags.NonPublic)!;
        PumpedStaRunner runner = new("test");
        using ManualResetEventSlim handling = new();
        bool sawIt = false;
        TimerCall handler = (_, _, timer, _) =>
        {
            _ = KillTimer(IntPtr.Zero, timer);
            handling.Set();
            sawIt = SpinWait.SpinUntil(() => (bool)toldToEnd.GetValue(runner)!, TooLong);
        };
        Thread thread = runner.Run(() =>
        {
            Assert.NotEqual(UIntPtr.Zero, SetTimer(IntPtr.Zero, UIntPtr.Zero, 10, handler));
            return Thread.CurrentThread;
        });
        Assert.True(handling.Wait(TooLong), "the thread never took the message");

        Task told = Task.Run(runner.Dispose);

        Assert.True(thread.Join(TooLong), "the thread goes on after it was told to end");
        Assert.True(sawIt);
        await told;
        GC.KeepAlive(handler);
    }

    private delegate void TimerCall(IntPtr window, uint message, UIntPtr timer, uint time);

    [DllImport("user32.dll")]
    private static extern UIntPtr SetTimer(IntPtr window, UIntPtr timer, uint milliseconds, TimerCall call);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool KillTimer(IntPtr window, UIntPtr timer);

    [StructLayout(LayoutKind.Sequential)]
    private struct Message
    {
        public IntPtr Window;
        public uint Number;
        public IntPtr WParam;
        public IntPtr LParam;
        public uint Time;
        public int X;
        public int Y;
    }

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostThreadMessageW(uint thread, uint message, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PeekMessageW(out Message message, IntPtr window, uint first, uint last, uint remove);

    [DllImport("user32.dll")]
    private static extern void PostQuitMessage(int exitCode);
}
