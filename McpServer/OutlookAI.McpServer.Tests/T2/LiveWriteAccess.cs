// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether a live run may write anything at all. This is the one place that decides it. Only a test machine may write, one whose
/// settings declare <see cref="LiveMachineProfile.Portable"/> or <see cref="LiveMachineProfile.ExchangeTestAccount"/>. Every other
/// machine refuses every write, in the test mailbox too:
/// <list type="bullet">
/// <item><see cref="LiveMachineProfile.Production"/>, the PC the maintainer works on, with real mail. No live test ever writes
/// there.</item>
/// <item>Settings that declare no profile. They are read as Production, so a file that says nothing allows nothing.</item>
/// <item>A profile that is added later, and a number that stands for none (<c>"machineProfile": 7</c> can be read).</item>
/// </list>
/// <para>
/// Three guards ask here and not the profile itself, so that they cannot disagree about which machine is read only:
/// <list type="number">
/// <item><see cref="LiveStoreWriteGuard.Build"/>, which then makes a <see cref="StoreWriteAllowlist"/> that refuses every
/// mailbox;</item>
/// <item><c>T3.McpStdioClient</c>, which then refuses every tool that is not known to only read, before it sends it
/// (<see cref="StdioPostureFor"/>): the mail server is another process, and the first guard does not see what it writes;</item>
/// <item><see cref="TripwireRetryPolicy.For(LiveMachineProfile)"/>, which then counts again after a suspected loss but never starts
/// a second run, because that is another live run, of tests that write too.</item>
/// </list>
/// Which mail a test may expect to find on a machine is another question.
/// <see cref="LiveTestSettings.RequireProductionPopulation"/> answers that.
/// </para>
/// </summary>
public static class LiveWriteAccess
{
    /// <summary>Stands in every refusal that this class causes, so that a log can be searched for it.</summary>
    public const string ReadOnlyMachine = "READ-ONLY MACHINE";

    /// <summary>
    /// True when <paramref name="profile"/> refuses every write, in the test mailbox too. Two profiles may write:
    /// <see cref="LiveMachineProfile.Portable"/>, a test machine whose mailboxes are data files, and
    /// <see cref="LiveMachineProfile.ExchangeTestAccount"/>, the Exchange VM, which writes in its test account alone and may
    /// address nobody else (<see cref="RecipientAllowlist"/>).
    /// </summary>
    public static bool RefusesEveryWrite(LiveMachineProfile profile)
    {
        return profile != LiveMachineProfile.Portable && profile != LiveMachineProfile.ExchangeTestAccount;
    }

    /// <summary>
    /// True when mail from this machine can reach the internet, so that every address a test gives - To, Cc and Bcc of a draft,
    /// a reply, a forward or a send - must be the test mailbox's own (<see cref="RecipientAllowlist"/>). That is the Exchange
    /// VM alone. The test machines with data files have no network, and their mail ends in a mail sink on the machine itself.
    /// </summary>
    public static bool ArmsRecipientAllowlist(LiveMachineProfile profile)
    {
        return profile == LiveMachineProfile.ExchangeTestAccount;
    }

    /// <summary>
    /// Why a write was refused on a read-only machine: the rule, where it is written down, and what to do instead. It names a
    /// profile and never mail.
    /// </summary>
    public static string ReadOnlyReason(LiveMachineProfile profile)
    {
        string declared = Enum.IsDefined(profile) ? "'" + profile + "'" : "the undefined value " + (int)profile;
        if (profile == LiveMachineProfile.ExchangeGuest)
        {
            return ReadOnlyMachine + ": these live-test settings declare machineProfile " + declared
                + " - the Exchange test VM, whose one mailbox is real mail. It is read-only for live tests until "
                + "the maintainer approves the write-safety design of its Phase 2, which no change to a settings file can "
                + "stand in for (Testbed/README.md section 4e). On it only tests carrying Writes=Nothing are selected.";
        }

        return ReadOnlyMachine + ": these live-test settings declare machineProfile " + declared
            + ", and only a machine that declares 'Portable' - a test guest - or 'ExchangeTestAccount' - the Exchange test "
            + "VM with its test account - may write anything. 'Production' is the maintainer's workstation, which is "
            + "read-only for live tests ALWAYS, the designated test mailbox included (AGENTS.md, Mailbox Safety). It runs "
            + "no live test at all: LiveTestSettings.Load refuses it before any fixture starts (Testbed/README.md "
            + "section 4d). A test that writes runs on a test guest.";
    }

    /// <summary>
    /// What the tests' client of the mail server may send in this process (<see cref="StdioPostureFor"/>). Decided once, so
    /// that two clients in one run cannot disagree.
    /// </summary>
    public static StdioWritePosture CurrentStdioPosture => CurrentPosture.Value;

    private static readonly Lazy<StdioWritePosture> CurrentPosture = new(
        () => StdioPostureFor(LiveRunOptIn.CurrentVerdict(), LiveTestSettings.Load),
        LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>
    /// What the tests' client of the mail server may send in this process. It reads nothing but what it is given, so that T1
    /// can test every branch.
    /// <list type="bullet">
    /// <item><b>Not opted in</b>: this is no live run, and every live fixture refuses at its first line. Only tests without Outlook
    /// reach the client, and the server refuses their writing calls before it asks Outlook for anything. The settings are not
    /// read.</item>
    /// <item><b>Opted in</b>: a live run. The machine's settings decide, through <see cref="RefusesEveryWrite"/>.</item>
    /// <item><b>Opted in, and the settings cannot be read</b>: read only.</item>
    /// </list>
    /// </summary>
    /// <param name="optIn">What <see cref="LiveRunOptIn"/> decided for this process.</param>
    /// <param name="loadSettings">Reads this machine's live-test settings; only called when opted in.</param>
    public static StdioWritePosture StdioPostureFor(LiveRunOptIn.Verdict optIn, Func<LiveTestSettings> loadSettings)
    {
        ArgumentNullException.ThrowIfNull(loadSettings);
        if (optIn != LiveRunOptIn.Verdict.Open)
        {
            return StdioWritePosture.NotALiveRun;
        }

        try
        {
            LiveMachineProfile profile = loadSettings().MachineProfile;
            if (RefusesEveryWrite(profile))
            {
                return StdioWritePosture.ReadOnly;
            }

            return ArmsRecipientAllowlist(profile) ? StdioWritePosture.WritableHubOnly : StdioWritePosture.Writable;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return StdioWritePosture.ReadOnly;
        }
    }
}

/// <summary>
/// What the test-side MCP client (<c>T3.McpStdioClient</c>) may send in one process. Decided by
/// <see cref="LiveWriteAccess.StdioPostureFor"/>.
/// </summary>
public enum StdioWritePosture
{
    /// <summary>
    /// Every tool that is not known to only read is refused before it is sent. This is 0, so that a posture nobody set is the one
    /// that writes nothing.
    /// </summary>
    ReadOnly = 0,

    /// <summary>
    /// No live run: nobody opted in, so no live-test settings are in use, and the rules of the tests without Outlook apply.
    /// </summary>
    NotALiveRun = 1,

    /// <summary>A live run on a machine that declares <see cref="LiveMachineProfile.Portable"/>.</summary>
    Writable = 2,

    /// <summary>
    /// A live run on the Exchange VM's test account (<see cref="LiveMachineProfile.ExchangeTestAccount"/>). A tool that writes
    /// is sent only when it addresses nobody but the test mailbox and touches only this run's own tagged items there;
    /// <see cref="StdioHubOnlyGate"/> decides that for each call.
    /// </summary>
    WritableHubOnly = 3,
}
