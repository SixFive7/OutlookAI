// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The opt-in that every <c>Category=Live</c> run gives before it can touch anything. <see cref="Require"/> checks it:
/// the first statement of <see cref="LiveTestSettings.Load"/>, which is the first statement of every live collection
/// fixture, which xunit constructs before any test of the collection runs. <c>T1/LiveRunOptInTests</c> proves both from
/// the compiled code, for every live class.
/// <para>
/// A test filter by name without <c>Category!=Live</c> can select live tests by accident, and a settings file is
/// permanent, so it cannot say that this run was meant to reach a mailbox. Whoever starts the run says so, for that
/// run.
/// </para>
/// <para>
/// It is an environment variable because <c>dotnet test</c> hands that on to the test host, and the tripwire to its
/// second run, and because it ends with the shell session that set it. Its value is the computer name, so that a value
/// carried to another machine, in a copied script for example, opens nothing there. It is refused when it is saved in
/// the environment of the user or the machine (<c>setx</c>, System Properties), because a saved one would open every
/// later run, the accidental ones too. A PowerShell profile that sets it at every start does the same, and nothing here
/// can see that: never do it.
/// </para>
/// <para>
/// It says only that a live run was meant. It makes no test read-only and does not decide which machine may run which
/// test; the profile the machine declares does (<see cref="LiveWriteAccess"/>). No live test runs on the maintainer's
/// workstation: <see cref="LiveTestSettings.Load"/> refuses it, opt-in or not.
/// </para>
/// </summary>
public static class LiveRunOptIn
{
    /// <summary>The variable an intended live run sets, for that run only, to the computer name of its machine.</summary>
    public const string Variable = "OUTLOOKAI_LIVE_OPT_IN";

    public enum Verdict
    {
        /// <summary>This run opted in, for this machine.</summary>
        Open = 0,

        /// <summary>The variable is not set for this run.</summary>
        Missing = 1,

        /// <summary>The variable names a different machine.</summary>
        OtherMachine = 2,

        /// <summary>The variable is saved in the user or machine environment, so it is not a per-run opt-in.</summary>
        Persisted = 3,
    }

    /// <summary>
    /// Decides from the values alone. A saved value refuses first, whatever it says: it would open every later run on
    /// this machine, not only this one.
    /// </summary>
    /// <param name="processValue">The variable as this process sees it.</param>
    /// <param name="persistedUserValue">The variable as saved in the user environment, if at all.</param>
    /// <param name="persistedMachineValue">The variable as saved in the machine environment, if at all.</param>
    /// <param name="machineName">This machine's computer name.</param>
    public static Verdict Evaluate(
        string? processValue,
        string? persistedUserValue,
        string? persistedMachineValue,
        string machineName)
    {
        if (!string.IsNullOrWhiteSpace(persistedUserValue) || !string.IsNullOrWhiteSpace(persistedMachineValue))
        {
            return Verdict.Persisted;
        }

        if (string.IsNullOrWhiteSpace(processValue))
        {
            return Verdict.Missing;
        }

        return string.Equals(processValue.Trim(), machineName, StringComparison.OrdinalIgnoreCase)
            ? Verdict.Open
            : Verdict.OtherMachine;
    }

    /// <summary>
    /// What <see cref="Evaluate"/> decides for this process, without throwing. For a caller that must know whether a
    /// live run is happening before it reads a settings file: the write posture of the tests' MCP client
    /// (<see cref="LiveWriteAccess.StdioPostureFor"/>).
    /// </summary>
    public static Verdict CurrentVerdict()
    {
        return Evaluate(
            Environment.GetEnvironmentVariable(Variable, EnvironmentVariableTarget.Process),
            ReadSaved(EnvironmentVariableTarget.User),
            ReadSaved(EnvironmentVariableTarget.Machine),
            Environment.MachineName);
    }

    /// <summary>
    /// Returns only when this run opted in for this machine, and throws otherwise. A collection fixture that throws in
    /// its constructor stops every test of its collection before a test class is built.
    /// </summary>
    public static void Require()
    {
        string machine = Environment.MachineName;
        string? processValue = Environment.GetEnvironmentVariable(Variable, EnvironmentVariableTarget.Process);
        Verdict verdict = Evaluate(
            processValue,
            ReadSaved(EnvironmentVariableTarget.User),
            ReadSaved(EnvironmentVariableTarget.Machine),
            machine);
        if (verdict != Verdict.Open)
        {
            throw new InvalidOperationException(DescribeRefusal(verdict, machine, processValue));
        }
    }

    /// <summary>
    /// What a refused run is told: what the opt-in is for, how to give it for an intended run on a test guest, and that
    /// the maintainer's workstation runs no live test.
    /// </summary>
    public static string DescribeRefusal(Verdict verdict, string machineName, string? processValue)
    {
        string lead;
        switch (verdict)
        {
            case Verdict.OtherMachine:
                lead = "LIVE TEST REFUSED: " + Variable + " is set to '" + (processValue ?? string.Empty).Trim()
                    + "', but this machine is '" + machineName + "' - an opt-in names the one machine it was given for.";
                break;
            case Verdict.Persisted:
                lead = "LIVE TEST REFUSED: " + Variable + " is saved in the user or machine environment (or that could "
                    + "not be read), so it would open every later run on this machine, not only this one. Remove it - "
                    + "[Environment]::SetEnvironmentVariable('" + Variable + "', $null, 'User'), and 'Machine' from an "
                    + "elevated shell - and set it in the session instead.";
                break;
            default:
                lead = "LIVE TEST REFUSED: this run did not opt in - " + Variable + " is not set.";
                break;
        }

        return lead
            + " Category=Live tests act on a real Outlook profile - its mail, its folders, its signatures - so every run "
            + "must opt in explicitly. The opt-in exists so that a test filter which merely happens to select live tests "
            + "(a name filter without Category!=Live, say) cannot reach a mailbox by accident."
            + " For a deliberate run ON A TEST GUEST, set " + Variable + " to that guest's own computer name, in the same "
            + "PowerShell session and for that run only, and start the run from there:"
            + " $env:" + Variable + " = '<the guest's computer name; $env:COMPUTERNAME prints it>'"
            + " then dotnet test McpServer\\OutlookAI.McpServer.Tests\\OutlookAI.McpServer.Tests.csproj -c Release --filter "
            + "\"" + LiveRunFilters.Guest + "\" - on a guest both lines go into the -Script of "
            + "Testbed/guest/Register-InteractiveTask.ps1 (Testbed/README.md, section 4c)."
            + " The value must equal the computer name of the machine the run is on, so a value carried to another "
            + "machine opens nothing, and it must never be saved with setx or in the user or machine environment."
            + " THE MAINTAINER'S WORKSTATION RUNS NO LIVE TEST (AGENTS.md, Mailbox Safety; Q116 (a)): this variable only "
            + "says a run was intended - it makes no test read-only - and it must never be set there; a run that set it "
            + "would be refused anyway, by the workstation's own profile (Testbed/README.md, section 4d). The Exchange-only "
            + "tests run on the Exchange test VM, with the filter " + LiveRunFilters.ExchangeTestAccount
            + " through Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange, or read-only with "
            + LiveRunFilters.ExchangeGuest + " (Testbed/README.md, section 4e).";
    }

    /// <summary>
    /// The variable as saved at <paramref name="target"/>. An environment that cannot be read answers a placeholder
    /// that is not empty, because what may be saved must refuse, not open.
    /// </summary>
    private static string? ReadSaved(EnvironmentVariableTarget target)
    {
        try
        {
            return Environment.GetEnvironmentVariable(Variable, target);
        }
        catch (Exception ex) when (ex is SecurityException || ex is UnauthorizedAccessException || ex is IOException)
        {
            return "<unreadable>";
        }
    }
}
