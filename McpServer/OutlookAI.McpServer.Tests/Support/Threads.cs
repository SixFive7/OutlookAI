// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>A second thread for a test, where the thread itself is what counts.</summary>
internal static class Threads
{
    /// <summary>
    /// What <paramref name="ask"/> gives on a thread of its own. A mutex belongs to the thread that took it, so whoever else
    /// asks for it has to be another one.
    /// </summary>
    public static T Another<T>(Func<T> ask)
    {
        T answer = default!;
        Exception? thrown = null;
        var thread = new Thread(() =>
        {
            try
            {
                answer = ask();
            }
            catch (Exception ex)
            {
                thrown = ex;
            }
        });
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(30)), "the other thread did not come back");
        Assert.Null(thrown);
        return answer;
    }

    /// <summary>
    /// Starts <paramref name="work"/> on a thread of its own and comes back once that thread waits for something: a lock, an
    /// event, another thread. With that, a test of a wait needs no pause that is long enough on every machine.
    /// </summary>
    public static Thread StartedAndWaiting(Action work)
    {
        var thread = new Thread(() => work());
        thread.Start();
        Waits(thread);
        return thread;
    }

    /// <summary>Comes back once <paramref name="thread"/> waits for something, and fails when it ends or never does.</summary>
    public static void Waits(Thread thread)
    {
        Assert.True(
            SpinWait.SpinUntil(() => (thread.ThreadState & (ThreadState.WaitSleepJoin | ThreadState.Stopped)) != 0, TimeSpan.FromSeconds(30)),
            "the other thread never came to its wait");
        Assert.True(thread.IsAlive, "the other thread ended without having waited");
    }
}
