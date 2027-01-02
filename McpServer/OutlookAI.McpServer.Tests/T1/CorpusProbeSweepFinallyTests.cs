// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// After its probes the corpus tool looks in the other stores of the profile for items that a probe left there, also when a
/// probe throws: that is the one that leaves something behind. Only while a probe may still be at work it does not look, for a
/// second session beside it could delete what the first one writes.
/// </summary>
public sealed class CorpusProbeSweepFinallyTests
{
    private readonly List<string> _done = new();
    private readonly StringWriter _output = new();

    private bool Run(Func<bool> probes, bool cleanBefore = true, bool cleanAfter = true) => CorpusCommands.BetweenSweeps(
        when =>
        {
            _done.Add("sweep " + when);
            return when == "before the probes" ? cleanBefore : cleanAfter;
        },
        () =>
        {
            _done.Add("probes");
            return probes();
        },
        _output);

    private static readonly string[] Whole = { "sweep before the probes", "probes", "sweep after the probes" };

    [Fact]
    public void TheProbesPass_OnlyWhenTheLastSweepFoundNothingLeftToo()
    {
        Assert.True(Run(() => true));
        Assert.Equal(Whole, _done);

        // What lay there before the probes is what the sweep is for.
        Assert.True(Run(() => true, cleanBefore: false));
        Assert.False(Run(() => true, cleanAfter: false));
    }

    [Fact]
    public void ProbesThatAreRefused_AreSweptAfterAllTheSame()
    {
        Assert.False(Run(() => false));
        Assert.Equal(Whole, _done);
    }

    [Fact]
    public void AProbeThatThrows_IsSweptAfter_AndItsReasonIsSaid()
    {
        InvalidTimeZoneException failure = new("the store said no");

        Assert.Same(failure, Assert.Throws<InvalidTimeZoneException>(() => Run(() => throw failure)));

        Assert.Equal(Whole, _done);
        Assert.Contains("the store said no", _output.ToString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AProbeThatWasGivenUp_IsSweptAfter_OnlyWhenItStopped(bool acknowledged)
    {
        ComStaTimeoutException timeout = new("no sign of life", acknowledged, ComStaPhase.Working, "a probe", null);

        Assert.Same(timeout, Assert.Throws<ComStaTimeoutException>(() => Run(() => throw timeout)));

        Assert.Equal(acknowledged ? Whole : Whole[..2], _done);
        Assert.Equal(acknowledged ? 0 : 1, SourceText.Count(_output.ToString(), "NOT swept after the probes"));
    }

    [Fact]
    public void NothingFoundInAnyOtherStore_IsSaidOnlyWhenEveryOneWasRead()
    {
        Assert.Equal(
            "Cross-store residue sweep (teardown): no probe item of 'vm1' in any other store.",
            Assert.Single(Lines()));

        IReadOnlyList<string> lines = Lines(
            new ComCorpusMailbox.ResidueSweep("archive", 0, 0, new[] { "Drafts - COMException: busy" }),
            new ComCorpusMailbox.ResidueSweep("store 3 of the profile", 0, 0, new[] { "its name could not be read" }));
        Assert.Equal(3, lines.Count);
        Assert.DoesNotContain(lines, line => line.Contains("in any other store", StringComparison.Ordinal));
        Assert.EndsWith("NOT READ, so a probe item there would not be known - 'archive': Drafts - COMException: busy", lines[1], StringComparison.Ordinal);
        Assert.EndsWith("'store 3 of the profile': its name could not be read", lines[2], StringComparison.Ordinal);
    }

    [Fact]
    public void WhatWasFoundInAnotherStore_IsSaidWithItsCounts_BesideWhatWasNotRead()
    {
        IReadOnlyList<string> lines = Lines(
            new ComCorpusMailbox.ResidueSweep("archive", 2, 1, new[] { "Deleted Items - COMException: busy" }));
        Assert.Equal(2, lines.Count);
        Assert.Contains("2 probe item(s) of 'vm1' found in 'archive', which is NOT the target; 1 still there", lines[0], StringComparison.Ordinal);
        Assert.Contains("NOT READ", lines[1], StringComparison.Ordinal);
    }

    private static IReadOnlyList<string> Lines(params ComCorpusMailbox.ResidueSweep[] swept)
        => CorpusCommands.OtherStoreSweepLines(swept, "vm1", "teardown");
}
