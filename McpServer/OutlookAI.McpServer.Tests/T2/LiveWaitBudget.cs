// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How long a live test may wait, on a clock that only goes forward. The time of day can jump: a time server or a person sets it,
/// and a virtual machine comes back from a checkpoint. A jump back would make the wait longer, which looks like a test that
/// hangs, and a jump forward would end it before a mail can have arrived.
/// <para>
/// <see cref="DateTime.UtcNow"/> is for a moment, such as when a mail was sent, and never for how long something takes.
/// <c>OutlookAI.Core.Services.MonotonicClock</c> does the same in the product.
/// </para>
/// </summary>
public readonly struct LiveWaitBudget
{
    private readonly long _startTimestamp;

    private LiveWaitBudget(TimeSpan budget)
    {
        Budget = budget;
        _startTimestamp = Stopwatch.GetTimestamp();
    }

    /// <summary>How long this wait was given.</summary>
    public TimeSpan Budget { get; }

    /// <summary>How long it has been waiting. Never negative, and never jumps.</summary>
    public TimeSpan Elapsed => Stopwatch.GetElapsedTime(_startTimestamp);

    /// <summary>True while the budget has not run out - the loop condition.</summary>
    public bool HasTimeLeft => Elapsed < Budget;

    /// <summary>Starts a wait of <paramref name="budget"/>.</summary>
    public static LiveWaitBudget Of(TimeSpan budget)
    {
        return new LiveWaitBudget(budget);
    }

    /// <summary>Starts a wait of <paramref name="seconds"/> seconds.</summary>
    public static LiveWaitBudget OfSeconds(double seconds)
    {
        return new LiveWaitBudget(TimeSpan.FromSeconds(seconds));
    }
}
