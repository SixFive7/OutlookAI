// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The run marker: one string that every item a live run creates carries in its subject beside the tag, so that the
/// run's items are told from every other item by an ordinal match on two strings, never by a pattern.
/// <para>
/// The host's runner (<c>Testbed/host/Invoke-LiveTierOnGuest.ps1</c>) makes it before the run, records it on the host,
/// and hands it to the run in <see cref="EnvironmentVariable"/>, with the markers of every earlier run in
/// <see cref="PriorEnvironmentVariable"/>. Restoring a checkpoint wipes the guest's disk but not the Exchange server,
/// so the record that an aborted run can be cleaned up by has to be on the host. Without the variable the process makes
/// a marker that nothing records, and the Exchange VM's test account refuses such a run
/// (<see cref="RequireRecordedOnExchange"/>).
/// </para>
/// <para>
/// Every fixture's own marker is a short prefix and then this one (<see cref="ForFixture"/>). So a test's own clean-up,
/// by the tag and its fixture's marker, selects only its own items, and the clean-up at the end of the run, by the tag
/// and this marker, selects every item of the run and nothing older.
/// </para>
/// </summary>
public static class LiveRunMarker
{
    /// <summary>The variable the runner sets for one run, in the script of the guest's task.</summary>
    public const string EnvironmentVariable = "OUTLOOKAI_LIVE_RUN_MARKER";

    /// <summary>The variable with the recorded markers of earlier runs, separated by commas.</summary>
    public const string PriorEnvironmentVariable = "OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS";

    /// <summary>
    /// What a marker looks like: 12 to 40 lower-case letters and digits. The mailer's delete filter refuses anything
    /// under 12, the characters are safe in a DASL LIKE text, and nobody types such a string into a subject by
    /// accident.
    /// </summary>
    private static readonly Regex WellFormed = new("^[a-z0-9]{12,40}$", RegexOptions.CultureInvariant);

    private static readonly Lazy<(string Marker, bool Recorded)> CurrentValue = new(
        () => Decide(Environment.GetEnvironmentVariable(EnvironmentVariable), DateTime.UtcNow, Guid.NewGuid()),
        LazyThreadSafetyMode.ExecutionAndPublication);

    private static readonly Lazy<IReadOnlyList<string>> PriorValue = new(
        () => ParsePrior(Environment.GetEnvironmentVariable(PriorEnvironmentVariable), Current),
        LazyThreadSafetyMode.ExecutionAndPublication);

    public static string Current => CurrentValue.Value.Marker;

    /// <summary>True when the marker came from the runner, which recorded it on the host.</summary>
    public static bool Recorded => CurrentValue.Value.Recorded;

    /// <summary>The recorded markers of earlier runs, well-formed and each once, without this run's.</summary>
    public static IReadOnlyList<string> Prior => PriorValue.Value;

    public static string ForFixture(string prefix)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(prefix);
        return prefix + Current;
    }

    /// <summary>
    /// Whether an item with this text was made by a recorded run: the text carries the tag and <paramref name="current"/>
    /// or one of <paramref name="prior"/>, each letter for letter. Whatever a clean-up deletes goes by this. The tag alone
    /// does not do: a mail about the tests carries it too.
    /// </summary>
    internal static bool IsOfARecordedRun([NotNullWhen(true)] string? text, string current, IReadOnlyList<string> prior)
    {
        return LiveOutlookTestMailer.CarriesSubjectTag(text) && prior.Append(current).Any(marker => text.Contains(marker, StringComparison.Ordinal));
    }

    public static bool IsWellFormed(string? marker)
    {
        return marker != null && WellFormed.IsMatch(marker);
    }

    /// <summary>
    /// The marker for this process: the runner's when it set a well-formed one; otherwise one made here, which nothing
    /// recorded: <c>oaix</c>, the UTC time to the second and eight hex digits.
    /// </summary>
    internal static (string Marker, bool Recorded) Decide(string? fromRunner, DateTime utcNow, Guid random)
    {
        string? given = fromRunner?.Trim();
        if (IsWellFormed(given))
        {
            return (given!, true);
        }

        string made = "oaix" + utcNow.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture)
            + random.ToString("N", CultureInfo.InvariantCulture).Substring(0, 8);
        return (made, false);
    }

    /// <summary>
    /// The earlier markers in <paramref name="value"/>, separated by ',' or ';': only well-formed ones, each once,
    /// without <paramref name="current"/>.
    /// </summary>
    internal static IReadOnlyList<string> ParsePrior(string? value, string current)
    {
        List<string> markers = new();
        if (string.IsNullOrWhiteSpace(value))
        {
            return markers;
        }

        foreach (string part in value.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
        {
            string marker = part.Trim();
            if (IsWellFormed(marker) && !string.Equals(marker, current, StringComparison.Ordinal) && !markers.Contains(marker))
            {
                markers.Add(marker);
            }
        }

        return markers;
    }

    /// <summary>
    /// Refuses a live run on the Exchange VM's test account whose marker nobody recorded: if it were aborted, no later
    /// run could find its items to remove them. On every other machine it does nothing.
    /// </summary>
    public static void RequireRecordedOnExchange(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        string? refusal = RefusalFor(settings.MachineProfile, Recorded);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }
    }

    internal static string? RefusalFor(LiveMachineProfile profile, bool recorded)
    {
        if (profile != LiveMachineProfile.ExchangeTestAccount || recorded)
        {
            return null;
        }

        return "LIVE TEST REFUSED: this is the Exchange VM's test account (machineProfile 'ExchangeTestAccount'), whose "
            + "runs write in a real Exchange mailbox that no checkpoint restores, and this run carries no recorded run "
            + "marker (" + EnvironmentVariable + " is not set). Every item a run makes there carries the marker the host "
            + "recorded, so that an aborted run's leftovers can be swept by it later. Run it through "
            + "Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange, which records one.";
    }
}
