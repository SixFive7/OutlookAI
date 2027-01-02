// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One live test's answer to the question whether there was anything on this machine to check.
/// <para>
/// A live test whose body is a <c>foreach</c> or an <c>Assert.All</c> over a list that differs per machine asserts
/// nothing when that list is empty, and passes. xunit 2.9.3 does not count assertions, so nothing in a report tells it
/// apart from a test that did its work.
/// </para>
/// <para>
/// So such a test gets its list from <see cref="Require{T}"/>. An empty list gives a <c>PROVED NOTHING:</c> line, which
/// nobody can take for a pass and which the live runner counts apart. On a Production profile it is refused
/// (<see cref="LiveTestSettings.RequireProductionPopulation"/>). It does not fail on a test machine, because what the
/// machine lacks is a fact about the machine; the test names what it needs under <c>Requires</c>, so that the filter
/// leaves it out there.
/// </para>
/// <para>
/// <see cref="IdentityDraftCoverage"/> does the same for the accounts an identity test may draft in, where the write
/// guard has to say which ones they are and why the others are not. Here the list is handed in, and only what the run
/// says about it is decided.
/// </para>
/// <para>
/// Text and a count in, text out, without COM, a settings file or a mailbox, so that T1 can hold every branch.
/// </para>
/// <para>
/// <see cref="StandAsideForAUser"/> is for a test that stops to protect a person: it skips with a line where a person
/// may be at the keyboard, and fails where nobody should be. What each profile means is decided in
/// <see cref="LiveTestSettings"/> alone.
/// </para>
/// </summary>
public static class LivePopulationCoverage
{
    /// <summary>
    /// What can be said about a list, without reporting or refusing anything.
    /// </summary>
    /// <param name="population">
    /// What was looked for, as a noun phrase: the Production refusal puts it in "...where &lt;this&gt; is expected to
    /// exist".
    /// </param>
    /// <param name="whatWouldNotRun">What the caller was about to do with it.</param>
    /// <param name="found">How many there were. Never negative.</param>
    /// <param name="remedy">
    /// One sentence that says how to give this machine what was missing. Required, because people learn to skip a line
    /// that does not say what to do about it.
    /// </param>
    public static LivePopulationReport Assess(
        string population, string whatWouldNotRun, int found, string remedy)
    {
        return new LivePopulationReport(population, whatWouldNotRun, found, remedy);
    }

    /// <summary>
    /// Reports how much there is, refuses or announces an empty list, and gives the list back.
    /// </summary>
    /// <returns>
    /// The list, unchanged and never null. Empty only after the log says so, and never on a Production profile.
    /// </returns>
    public static IReadOnlyList<T> Require<T>(
        LiveTestSettings settings,
        IReadOnlyList<T>? population,
        string populationName,
        string whatWouldNotRun,
        string remedy,
        Action<string> report)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(report);

        IReadOnlyList<T> found = population ?? Array.Empty<T>();
        LivePopulationReport coverage = Assess(populationName, whatWouldNotRun, found.Count, remedy);

        // In every run, so that the log says how much a passing test visited.
        report(coverage.Describe());
        if (!coverage.ProvesNothing)
        {
            return found;
        }

        // Throws on Production, before the line below can make the empty list look acceptable. Returns on every other profile.
        settings.RequireProductionPopulation(populationName);
        report(coverage.ProvedNothing());
        return found;
    }

    /// <summary>
    /// Some live tests stop when going on could disturb a person: somebody was active a moment ago, a compose window is
    /// open, a window appears halfway through, an installer runs. This decides what such a stop means.
    /// <para>
    /// Where a person may be at the keyboard (<see cref="LiveTestSettings.AUserMayBeAtTheKeyboard"/>) the test stands
    /// aside, and the run gets one <c>SKIP (user protection):</c> line with what was seen and what did not run; the
    /// caller then stops what it skipped. Everywhere else it fails: nobody is at a test machine's keyboard during a
    /// run, so the same sight there is something a step left behind, or something that interferes, and a green result
    /// would hide it.
    /// </para>
    /// </summary>
    /// <param name="observed">What made the test stop, as a clause: "the user was active 12 s ago".</param>
    /// <param name="onAnUnattendedMachine">
    /// What the same sight means on a machine nobody uses, and what to do about it: the text of the failure there.
    /// </param>
    public static void StandAsideForAUser(
        LiveTestSettings settings,
        string observed,
        string whatDidNotRun,
        string onAnUnattendedMachine,
        Action<string> report)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(report);
        RequireSpelledOut(observed, nameof(observed));
        RequireSpelledOut(whatDidNotRun, nameof(whatDidNotRun));
        RequireSpelledOut(onAnUnattendedMachine, nameof(onAnUnattendedMachine));

        settings.RequireAUserMayBePresent(observed + ", so " + whatDidNotRun + " did not run. " + onAnUnattendedMachine);
        report("SKIP (user protection): " + observed + ", so " + whatDidNotRun + " did not run. A person may be using "
            + "this machine (machineProfile=" + settings.MachineProfile + "), so the test stands aside rather than "
            + "fail; on a machine nobody uses during a run the same state fails it.");
    }

    private static void RequireSpelledOut(string value, string name)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            throw new ArgumentException("a user-protection stop needs " + name + " spelled out.", name);
        }
    }
}

/// <summary>
/// How much of one test this machine could run: see <see cref="LivePopulationCoverage"/>.
/// </summary>
public sealed class LivePopulationReport
{
    internal LivePopulationReport(string population, string whatWouldNotRun, int found, string remedy)
    {
        // Required by name: a line that does not say what was missing and which test did not run is worth nothing.
        Require(population, nameof(population));
        Require(whatWouldNotRun, nameof(whatWouldNotRun));
        Require(remedy, nameof(remedy));
        if (found < 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(found), found, "a population cannot have a negative size.");
        }

        Population = population;
        WhatWouldNotRun = whatWouldNotRun;
        Found = found;
        Remedy = remedy;
    }

    public string Population { get; }

    public string WhatWouldNotRun { get; }

    public int Found { get; }

    public string Remedy { get; }

    public bool ProvesNothing => Found == 0;

    /// <summary>The coverage line, printed in every run.</summary>
    public string Describe()
    {
        return "coverage: " + Found + " " + Population + " on this machine - that is what "
            + WhatWouldNotRun + " iterates.";
    }

    /// <summary>
    /// The line a run prints when there was nothing: what did not run, why not, what a green result then means, and
    /// what would change it.
    /// </summary>
    public string ProvedNothing()
    {
        return "PROVED NOTHING: " + WhatWouldNotRun + " iterated nothing - this machine has no "
            + Population + ". Nothing this test asserts about that path was verified here, so a "
            + "green result on this machine says only that there was nothing to verify it "
            + "against. " + Remedy;
    }

    private static void Require(string value, string name)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            throw new ArgumentException("a coverage line needs " + name + " spelled out.", name);
        }
    }
}
