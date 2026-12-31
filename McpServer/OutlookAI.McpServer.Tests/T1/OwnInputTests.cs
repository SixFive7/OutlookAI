// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The keys and clicks that a live test sends itself are not taken for a person's, and a person's are never taken for the
/// test's (<see cref="OwnInput"/>): on that rests whether a live run may close an Outlook window.
/// </summary>
public sealed class OwnInputTests
{
    private readonly OwnInput _own = new();
    private int _now;
    private int _last;

    [Fact]
    public void WhatTheRunSentItself_IsNobodys()
    {
        _last = 1_000;
        SendAt(200_000);
        Assert.Equal(1_000, _own.LastOfAPerson(_last));

        SendAt(200_020);
        SendAt(260_000);
        Assert.Equal(1_000, _own.LastOfAPerson(_last));
    }

    [Fact]
    public void APersonsInput_CountsBeforeBetweenAndAfterTheRunsOwn()
    {
        Assert.Equal(5_000, _own.LastOfAPerson(5_000));

        _last = 5_000;
        SendAt(200_000);
        _last = 230_000;
        Assert.Equal(230_000, _own.LastOfAPerson(_last));

        SendAt(240_000);
        Assert.Equal(230_000, _own.LastOfAPerson(_last));
        Assert.Equal(240_000 + OwnInput.SettlesWithinMs + 11, _own.LastOfAPerson(240_000 + OwnInput.SettlesWithinMs + 11));
    }

    [Fact]
    public void WhenWindowsDoesNotSay_NobodyKnows()
    {
        Assert.Null(_own.LastOfAPerson(null));
        Assert.True(_own.Send(() => true, () => null, () => 200_000));
        Assert.Null(_own.LastOfAPerson(200_000));
    }

    /// <summary>
    /// The sending is timed by the clock Windows times the input by. .NET's own was up to 16 ms ahead of it, so what the run sent
    /// counted as a person's, and a live run stood aside for somebody who was not there (2026-12-30).
    /// </summary>
    [Fact]
    public void TheClock_IsTheOneWindowsTimesTheInputBy()
    {
        for (int i = 0; i < 200_000; i++)
        {
            int before = TestWin32.GetTickCount();
            int now = OwnInput.Clock();
            int after = TestWin32.GetTickCount();
            Assert.True(now - before >= 0 && after - now >= 0, $"{now} is not between {before} and {after}");
        }
    }

    /// <summary>The tick is a number of 32 bits that starts again below zero after 24.9 days.</summary>
    [Fact]
    public void TheClockThatStartsAgain_ChangesNothing()
    {
        _last = int.MaxValue - 90_000;
        SendAt(int.MaxValue - 5);
        Assert.Equal(int.MaxValue - 90_000, _own.LastOfAPerson(_last));
        Assert.Equal(int.MaxValue - 90_000, _own.LastOfAPerson(int.MinValue + 20));
        Assert.Equal(int.MinValue + 5_000, _own.LastOfAPerson(int.MinValue + 5_000));
    }

    private void SendAt(int tick)
    {
        _now = tick;
        Assert.True(_own.Send(
            () =>
            {
                _last = _now;
                _now = unchecked(_now + 10);
                return true;
            },
            () => _last,
            () => _now));
    }
}
