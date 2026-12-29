namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The one exception to "a run ends with none of its items left": a run whose whole purpose is to put tagged mails in the
/// Exchange VM's test account for the NEXT run to read - the shared-mailbox session (<see cref="LiveSharedMailboxTests"/>),
/// where that next run opens the test account from another Outlook profile, as somebody else's mailbox no test writes in.
/// <para>
/// The test that makes the mails asks for it, in its own process, and only on that machine and only when the host recorded
/// this run's marker. The end of the run then leaves the items where they are and says so
/// (<see cref="LiveArtifactSweep.AtCollectionEnd"/>); no sweep ran, so the host's ledger keeps the run as not clean, and the
/// next run in the test account is handed its marker and sweeps the items by it. After an unexpected end of Outlook nothing
/// is kept: the run sweeps as always.
/// </para>
/// </summary>
public static class LiveKeptItems
{
    /// <summary>What the line of a run that kept its items starts with.</summary>
    public const string Kept = "KEPT FOR THE NEXT RUN";

    private static volatile string? _why;

    /// <summary>Why this run's items stay, or null: they go at its end.</summary>
    public static string? Why => _why;

    /// <summary>Leaves this run's items for the next run. Refused anywhere but in a recorded run in the Exchange VM's test account.</summary>
    public static void KeepForTheNextRun(LiveTestSettings settings, string why)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentException.ThrowIfNullOrWhiteSpace(why);
        string? refusal = RefusalFor(settings.MachineProfile, LiveRunMarker.Recorded);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }

        _why = why;
    }

    /// <summary>The line the end of the run prints instead of a sweep. Pure.</summary>
    internal static string Line(string marker, string why)
    {
        return Kept + ": this run's items, marked " + marker + ", stay in the test account - " + why
            + ". No sweep ran, so the host's ledger keeps this run as not clean and the next run there sweeps them by that marker.";
    }

    /// <summary>Why items may not be kept here, or null. Pure.</summary>
    internal static string? RefusalFor(LiveMachineProfile profile, bool recorded)
    {
        if (profile != LiveMachineProfile.ExchangeTestAccount)
        {
            return "Items are kept for the next run only in the Exchange VM's test account (machineProfile 'ExchangeTestAccount'); this machine declares '"
                + profile + "', where every run ends with none left.";
        }

        return recorded
            ? null
            : "Items are kept for the next run only when the host recorded this run's marker (" + LiveRunMarker.EnvironmentVariable
                + "): without it no later run could sweep them.";
    }
}
