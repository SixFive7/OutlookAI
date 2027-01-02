// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The turns of a run that OutlookAI Settings start and then may not live to see the end of: whatever is asked for is done, by the run
/// that goes or by a new one, and never by two at once.
/// </summary>
public sealed class OneRunAtATimeTests
{
    [Fact]
    public void WhatIsAskedForWhileARunGoesIsDoneByThatRun()
    {
        var runs = new OneRunAtATime();

        Assert.True(runs.Ask());
        Assert.True(runs.GoOn());
        Assert.False(runs.Ask());
        Assert.False(runs.Ask());
        Assert.True(runs.GoOn());
        Assert.False(runs.GoOn());
        Assert.False(runs.Runs);
    }

    /// <summary>
    /// A run is over the moment it finds nothing left, and not once the window has its answer: a change made in between starts a run,
    /// and the window can be closed before the answer comes.
    /// </summary>
    [Fact]
    public void AChangeMadeAfterTheRunFoundNothingLeftStartsARun()
    {
        var runs = new OneRunAtATime();
        runs.Ask();
        runs.GoOn();

        Assert.False(runs.GoOn());

        Assert.True(runs.Ask());
        Assert.True(runs.GoOn());
    }

    /// <summary>A run that only reads what the apps hold does no pass of its own, and takes up one that is asked for meanwhile.</summary>
    [Fact]
    public void ARunThatOnlyReadsTakesUpAChangeToo()
    {
        var runs = new OneRunAtATime();

        Assert.True(runs.Start());
        Assert.False(runs.Start());
        Assert.True(runs.Runs);
        Assert.False(runs.Ask());
        Assert.True(runs.GoOn());
        Assert.False(runs.GoOn());

        Assert.True(runs.Start());
        Assert.False(runs.GoOn());
    }
}
