// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Runs operations straight on a stand-in <see cref="IOutlookSession"/>, where the product has <c>ComGateway</c>: no COM host,
/// no pipe and no time limits.
/// <para>
/// With <c>connected: false</c> Outlook reads as not connected and still runs what it is given, for code that has to decide
/// without asking Outlook. With <see cref="Down"/> every operation is refused, as by an Outlook that does not answer.
/// </para>
/// </summary>
internal sealed class DirectGateway : IComGateway
{
    private readonly IOutlookSession _session;

    private readonly bool _connected;

    internal DirectGateway(IOutlookSession session, bool connected = true)
    {
        _session = session;
        _connected = connected;
    }

    /// <summary>A gateway with no Outlook behind it: <see cref="Down"/> from the start, for a test that asks Outlook nothing.</summary>
    internal static DirectGateway WithoutOutlook() => new(ForwardingSession.Create((_, _) => null, defaultsForTheRest: true)) { Down = true };

    public event Action? OutlookGone;

    /// <summary>Says that Outlook has gone, as the gateway of a session does.</summary>
    internal void SayOutlookIsGone() => OutlookGone?.Invoke();

    /// <summary>While true, Outlook reads as not connected and every operation throws <see cref="OutlookUnavailableException"/>.</summary>
    public bool Down { get; set; }

    public bool IsConnected => _connected && !Down;

    public bool? ProbeConnected() => _connected && !Down;

    /// <summary>How many operations came without a limit, which can keep every other one waiting for minutes.</summary>
    public int WithoutALimit { get; private set; }

    public T Run<T>(Func<IOutlookSession, T> operation)
    {
        WithoutALimit++;
        return Invoke(operation);
    }

    public T Run<T>(Func<IOutlookSession, T> operation, ComSessionRecovery recovery) => Run(operation);

    /// <summary>The time each operation that came with one was given, in order.</summary>
    public List<int> Budgets { get; } = new List<int>();

    public T Run<T>(Func<IOutlookSession, T> operation, int budgetMilliseconds, bool allowConnectFloor = false)
    {
        Budgets.Add(budgetMilliseconds);
        return Invoke(operation);
    }

    public ComHostDiagnostics GetDiagnostics() => new ComHostDiagnostics("in-process", "ready");

    public void Dispose()
    {
    }

    private T Invoke<T>(Func<IOutlookSession, T> operation)
    {
        if (Down)
        {
            throw new OutlookUnavailableException("Outlook is not answering (T1 stand-in).");
        }

        return operation(_session);
    }
}
