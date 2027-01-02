// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What to do about one observed state of Outlook.</summary>
public enum LivePreflightVerdict
{
    /// <summary>Outlook can be used, or does not run, and then the tests may start it.</summary>
    Proceed = 0,

    /// <summary>Outlook is starting. Wait and look again.</summary>
    Settle = 1,

    /// <summary>Outlook does not respond. Refuse the live tests before they touch COM.</summary>
    Refuse = 2,
}

/// <summary>
/// Asks Windows whether Outlook responds, before any fixture opens a COM session, and refuses every live test when it
/// does not.
/// <para>
/// Without this, the tests would find out by hanging: a COM call to an Outlook that does not respond does not come back
/// and cannot be cut short. Somebody then ends the run by hand, and a run that is ended so skips the sweep and leaves
/// its test mails in a real mailbox.
/// </para>
/// <para>
/// <see cref="OutlookLiveness"/> asks Windows (<c>IsHungAppWindow</c>) and uses no COM, so it cannot hang itself. The
/// server asks the same before each request (<c>ComHostSupervisor</c>).
/// </para>
/// <para>
/// It fails and does not skip. The constructor of an xunit 2.9.3 fixture can only return or throw, and a skip would
/// report a run as good that tested nothing. Somebody asked for this run, and the message says what is wrong and what
/// to do.
/// </para>
/// </summary>
public static class LiveOutlookPreflight
{
    /// <summary>
    /// Makes this process believe that Outlook is in a given state. It is the variable that the server reads too
    /// (<c>ComHostSupervisor.LivenessOverrideVariable</c>), so that both always believe the same.
    /// <para>
    /// Read at every call, because a test sets it after the assembly was loaded to see the refusal on a machine whose
    /// Outlook is healthy.
    /// </para>
    /// </summary>
    public const string LivenessOverrideVariable = "OUTLOOKAI_COMHOST_LIVENESS";

    /// <summary>
    /// How long an Outlook that is starting is given. Long, because a cold start on a large profile takes a while and a
    /// refusal a few seconds too early would be worse than none. It is spent once per run at most.
    /// </summary>
    internal const int SettleBudgetMilliseconds = 30_000;

    /// <summary>The pause between two looks while Outlook starts.</summary>
    internal const int SettlePollMilliseconds = 500;

    /// <summary>
    /// The pause before the second look at an Outlook that seems hung. Windows calls a window hung when its thread has
    /// not read its messages for a while, and one long operation looks the same for a moment. That passes within two
    /// seconds; a hang does not.
    /// </summary>
    internal const int ConfirmationDelayMilliseconds = 2_000;

    /// <summary>What one observed state means for the live tests.</summary>
    public static LivePreflightVerdict Decide(OutlookLivenessState state)
    {
        switch (state)
        {
            case OutlookLivenessState.Hung:
                // The only refusal. OutlookLiveness says this only when every window it looks at is hung.
                return LivePreflightVerdict.Refuse;

            case OutlookLivenessState.Starting:
                return LivePreflightVerdict.Settle;

            case OutlookLivenessState.NotRunning:
                // No fault: the fixtures start Outlook when they connect. This check never starts it itself.
                return LivePreflightVerdict.Proceed;

            case OutlookLivenessState.Responsive:
            default:
                return LivePreflightVerdict.Proceed;
        }
    }

    /// <summary>The text of a refusal: what was seen, what would happen otherwise and what to do.</summary>
    public static string RefusalMessage(string detail)
    {
        return "REFUSING to run the live tier: Outlook is not responding (" + detail + ")."
            + Environment.NewLine
            + "Windows reports every Outlook UI window as hung, meaning its thread has stopped servicing its "
            + "message queue. Every COM call this tier makes would block instead of returning, and none of them "
            + "can be cut short: the fixtures, the count tripwire and LiveOutlookTestMailer all attach to Outlook "
            + "IN-PROCESS, and an in-process COM call is not cancellable."
            + Environment.NewLine
            + "This is the 2026-08-18 incident. A test ran 22.5 minutes, then fixture setup sat for 10 and then 15 "
            + "minutes with no output, never spawning a COM host. The runs were aborted by hand - and an aborted "
            + "run skips the teardown sweep, which is how 7 tagged items were left in a real mailbox. Refusing in "
            + "milliseconds is the better outcome."
            + Environment.NewLine
            + "Fix: restart Outlook, ending it from Task Manager if it will not close (on 2026-08-18 the wedged "
            + "instance could be neither started nor killed), let it finish loading, then run the tier again. To "
            + "override this gate deliberately, set " + LivenessOverrideVariable + "=Responsive.";
    }

    /// <summary>
    /// Whether this process has waited for a starting Outlook already. Every collection asks whether Outlook hangs,
    /// because that costs nothing, but the wait is given once per run.
    /// </summary>
    private static int _settleSpent;

    /// <summary>
    /// Returns at once when Outlook can be used, and throws <see cref="RefusalMessage"/> when it does not respond.
    /// </summary>
    public static void Require()
    {
        int budget = Interlocked.Exchange(ref _settleSpent, 1) == 0 ? SettleBudgetMilliseconds : 0;
        Require(ProbeOutlook, Wait, budget);
    }

    /// <summary>
    /// The same with its look, its wait and its time given by the caller, so that a test can hold the refusal, the wait
    /// and the second look without an Outlook that hangs.
    /// </summary>
    internal static void Require(
        Func<(OutlookLivenessState State, string Detail)> probe,
        Action<int> wait,
        int settleBudgetMilliseconds = SettleBudgetMilliseconds)
    {
        ArgumentNullException.ThrowIfNull(probe);
        ArgumentNullException.ThrowIfNull(wait);

        (OutlookLivenessState state, string detail) = probe();

        int settled = 0;
        while (Decide(state) == LivePreflightVerdict.Settle && settled < settleBudgetMilliseconds)
        {
            wait(SettlePollMilliseconds);
            settled += SettlePollMilliseconds;
            (state, detail) = probe();
        }

        if (Decide(state) != LivePreflightVerdict.Refuse)
        {
            // Still starting after all that time is printed and not refused: a slow start is no hang, and the fixtures
            // wait for it when they connect.
            Console.WriteLine(
                "[preflight] Outlook " + OutlookLiveness.Describe(state) + " (" + detail + ")"
                + (settled > 0 ? ", after " + settled + " ms settling" : string.Empty)
                + " - live tier may run.");
            return;
        }

        wait(ConfirmationDelayMilliseconds);
        (OutlookLivenessState second, string secondDetail) = probe();
        if (Decide(second) != LivePreflightVerdict.Refuse)
        {
            Console.WriteLine(
                "[preflight] Outlook looked hung (" + detail + ") but recovered on the second look ("
                + secondDetail + ") - treating the first reading as a busy moment.");
            return;
        }

        Console.WriteLine("[preflight] Outlook is NOT RESPONDING (" + secondDetail + ") - refusing the live tier.");
        throw new InvalidOperationException(RefusalMessage(secondDetail));
    }

    /// <summary>
    /// Reads the override's value. Apart from the rest, so that a test can hold it whatever the machine's own Outlook
    /// does.
    /// </summary>
    internal static bool TryReadOverride(string? raw, out OutlookLivenessState state)
    {
        // TryParse alone accepts any number. A typing mistake must mean "no override" and not a state that does not
        // exist.
        return Enum.TryParse(raw, ignoreCase: true, out state) && Enum.IsDefined(state);
    }

    /// <summary>The look at Outlook itself, or the state that the override gives.</summary>
    private static (OutlookLivenessState State, string Detail) ProbeOutlook()
    {
        OutlookLivenessState state = OutlookLiveness.Probe(out string detail);
        if (TryReadOverride(Environment.GetEnvironmentVariable(LivenessOverrideVariable), out OutlookLivenessState forced))
        {
            return (forced, "forced by " + LivenessOverrideVariable);
        }

        return (state, detail);
    }

    private static void Wait(int milliseconds)
    {
        Thread.Sleep(milliseconds);
    }
}
