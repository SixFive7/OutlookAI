// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Host;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// An answer of the stand-in for the Outlook session that comes when the test lets it, and not after a time that may be too short
/// or too long. The test also learns when the COM host has the request. Without the test's word it comes after a minute.
/// </summary>
internal sealed class HeldAnswer : IDisposable
{
    private readonly string _name = "OutlookAI-T3-" + Guid.NewGuid().ToString("N");
    private readonly EventWaitHandle _asked;
    private readonly EventWaitHandle _answer;

    internal HeldAnswer()
    {
        _asked = new EventWaitHandle(false, EventResetMode.ManualReset, _name + ComHostFaultInjection.AskedSuffix);
        _answer = new EventWaitHandle(false, EventResetMode.ManualReset, _name + ComHostFaultInjection.AnswerSuffix);
    }

    /// <summary>What to inject, so that the answer to <paramref name="operation"/> is held.</summary>
    internal string To(string operation) => ComHostFaultInjection.SessionAnswerKind + ":" + _name + ":" + operation;

    /// <summary>Comes back once the stand-in has the request.</summary>
    internal void AwaitAsked() => Assert.True(_asked.WaitOne(TimeSpan.FromMinutes(1)), "the stand-in was not asked");

    internal void Answer() => _answer.Set();

    /// <summary>Lets an answer go that a failed test still holds.</summary>
    public void Dispose()
    {
        Answer();
        _asked.Dispose();
        _answer.Dispose();
    }
}
