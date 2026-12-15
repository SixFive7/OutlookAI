using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
using OutlookAI.RuntimeSetup;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup's half of the mail server's entries in Claude Code and the ChatGPT app (Q246, decided by the
/// maintainer 2026-12-15: "do it the same as browserai"; and his answer of the same day to Q250 and Q252):
/// <c>Installer.iss</c>, whose Pascal runs nowhere in this suite, runs setup's helper to bring both apps to
/// what OutlookAI Settings say on every install and every silent update, and to remove OutlookAI's entries
/// before the uninstaller removes the files; the helper's step reads its arguments and turns what each app
/// came to into the exit code setup logs; and the build carries RegisterAI where the helper looks for it, at
/// the version and hash <c>Testbed/MEDIA.md</c> declares.
/// </summary>
public sealed class InstallerClientRegistrationTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 15, 10, 0, 0, DateTimeKind.Utc);

    // ===== Installer.iss =====

    [Fact]
    public void SetupReconcilesAfterTheRuntime_OnEveryInstallAndEverySilentUpdate()
    {
        string steps = InstallerScript.Routine(InstallerScript.Text(), "procedure", "CurStepChanged");

        Assert.Matches(@"(?m)^    ReconcileClients;\r?$", steps);
        int interactive = steps.IndexOf("if not WizardSilent then", StringComparison.Ordinal);
        int interactiveEnd = steps.IndexOf("\n    end;", interactive, StringComparison.Ordinal);
        int runtime = steps.IndexOf("SetUpServerRuntime;", StringComparison.Ordinal);
        int reconcile = steps.IndexOf("ReconcileClients;", StringComparison.Ordinal);
        Assert.True(reconcile > interactiveEnd, "ReconcileClients runs inside the interactive-only block, so a silent update would never reconcile");
        Assert.True(reconcile > runtime, "ReconcileClients runs before SetUpServerRuntime, so a first install would find no runtime and register nothing");
    }

    [Fact]
    public void TheUninstallerRemovesTheEntriesBeforeItRemovesTheFiles()
    {
        string uninstall = InstallerScript.Routine(InstallerScript.Text(), "procedure", "CurUninstallStepChanged");

        // usUninstall comes before the files are removed, so the helper and RegisterAI are still there.
        Assert.Matches(@"if CurUninstallStep = usUninstall then\s+UnregisterFromClients;", uninstall);
    }

    [Fact]
    public void BothPassesRunTheHelperFromTheInstallFolder_AsTheUser_WithItsOwnVerbs()
    {
        string iss = InstallerScript.Text();
        string reconcile = InstallerScript.Routine(iss, "procedure", "ReconcileClients");
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromClients");

        foreach (string routine in new[] { reconcile, unregister })
        {
            Assert.Contains("ExpandConstant('{app}\\RuntimeSetup\\OutlookAI.RuntimeSetup.exe')", routine, StringComparison.Ordinal);
            Assert.Contains("if not FileExists(Helper) then", routine, StringComparison.Ordinal);
            Assert.Contains("SW_HIDE, ewWaitUntilTerminated, ResultCode", routine, StringComparison.Ordinal);
            Assert.DoesNotContain("runas", routine, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("ShellExec", routine, StringComparison.Ordinal);
            Assert.DoesNotContain("MsgBox", routine, StringComparison.Ordinal);
        }

        Assert.Contains("Exec(Helper, '" + McpClientsStep.ReconcileVerb + " ' + Pass,", reconcile, StringComparison.Ordinal);
        Assert.Contains("Exec(Helper, '" + McpClientsStep.UnregisterVerb + "',", unregister, StringComparison.Ordinal);
        Assert.Matches(@"if WasInstalled then\s+Pass := 'update'\s+else\s+Pass := 'install';", reconcile);
    }

    /// <summary>Read before setup writes anything: InstallDir is there exactly when an OutlookAI is, because the uninstaller deletes it.</summary>
    [Fact]
    public void WhetherItIsAnUpdateIsReadFromSetupsOwnValue_BeforeSetupWritesIt()
    {
        string iss = InstallerScript.Text();
        string initialize = InstallerScript.Routine(iss, "function", "InitializeSetup");

        Assert.Contains("WasInstalled := RegValueExists(HKCU, 'Software\\OutlookAI', '" + AddInServerContract.InstallDirValueName + "');", initialize, StringComparison.Ordinal);
        Assert.Contains("ValueName: \"" + AddInServerContract.InstallDirValueName + "\"; ValueData: \"{app}\"; Flags: uninsdeletevalue", iss, StringComparison.Ordinal);
    }

    [Fact]
    public void SetupLogsTheHelpersExitCodesAsTheHelperWritesThem()
    {
        string log = InstallerScript.Routine(InstallerScript.Text(), "procedure", "LogClientsPass");

        Assert.Equal(0, (int)McpClientsStep.ExitCode.Done);
        foreach (McpClientsStep.ExitCode code in new[] { McpClientsStep.ExitCode.Done, McpClientsStep.ExitCode.Refused, McpClientsStep.ExitCode.Failed, McpClientsStep.ExitCode.NotAttempted })
            Assert.Matches(@"(?m)^    " + (int)code + @": Log\('", log);
        Assert.Contains(AddInServerContract.McpClientsKeyPath + "\\" + McpClients.ClaudeCode, log, StringComparison.Ordinal);
    }

    // ===== The helper's step =====

    private static McpClientReconcileResult Result(McpClientPass pass, McpClientOutcome claude, McpClientOutcome codex)
    {
        return new McpClientReconcileResult(
            new Dictionary<string, McpClientPassReport>
            {
                [McpClients.ClaudeCode] = new McpClientPassReport(pass, claude, null, "Claude Code's sentence.", null, null, Now),
                [McpClients.Codex] = new McpClientPassReport(pass, codex, null, "Codex's sentence.", null, null, Now),
            },
            new McpClientStatusReading(Docs.Tool, true, null, Array.Empty<McpClientReading>()),
            0);
    }

    [Theory]
    [InlineData("--reconcile-clients|install", McpClientPass.Install)]
    [InlineData("--reconcile-clients|update", McpClientPass.Update)]
    [InlineData("--unregister-clients", McpClientPass.Uninstall)]
    public void TheStepReadsItsArguments_RunsTheReconcileForThatPass_AndSaysWhatEachAppCameTo(string args, McpClientPass pass)
    {
        var asked = new List<McpClientPass>();
        var output = new StringWriter();

        McpClientsStep.ExitCode code = McpClientsStep.Run(args.Split('|'), p => { asked.Add(p); return Result(p, McpClientOutcome.AlreadyRegistered, McpClientOutcome.ClientNotFound); }, output);

        Assert.Equal(McpClientsStep.ExitCode.Done, code);
        Assert.Equal(pass, Assert.Single(asked));
        Assert.Contains("Claude Code: already_registered: Claude Code's sentence.", output.ToString(), StringComparison.Ordinal);
        Assert.Contains("Codex: client_not_found: Codex's sentence.", output.ToString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(McpClientOutcome.Registered, McpClientOutcome.Failed, McpClientsStep.ExitCode.Failed)]
    [InlineData(McpClientOutcome.Refused, McpClientOutcome.Failed, McpClientsStep.ExitCode.Failed)]
    [InlineData(McpClientOutcome.NotAttempted, McpClientOutcome.Refused, McpClientsStep.ExitCode.Refused)]
    [InlineData(McpClientOutcome.NotAttempted, McpClientOutcome.Unregistered, McpClientsStep.ExitCode.NotAttempted)]
    [InlineData(McpClientOutcome.SettingsUpdated, McpClientOutcome.NothingToUnregister, McpClientsStep.ExitCode.Done)]
    public void TheExitCodeIsTheWorstEitherAppCameTo(McpClientOutcome claude, McpClientOutcome codex, McpClientsStep.ExitCode expected)
    {
        Assert.Equal(expected, McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, p => Result(p, claude, codex), new StringWriter()));
        Assert.Equal(expected, McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, p => Result(p, codex, claude), new StringWriter()));
    }

    [Theory]
    [InlineData("--reconcile-clients")]
    [InlineData("--reconcile-clients|launch")]
    [InlineData("--reconcile-clients|install|extra")]
    [InlineData("--unregister-clients|now")]
    [InlineData("--register-codex|install")]
    public void AnythingElseIsRefused_AndNothingIsRun(string args)
    {
        var asked = new List<McpClientPass>();

        McpClientsStep.ExitCode code = McpClientsStep.Run(args.Split('|'), p => { asked.Add(p); return Result(p, McpClientOutcome.Registered, McpClientOutcome.Registered); }, new StringWriter());

        Assert.Equal(McpClientsStep.ExitCode.BadArguments, code);
        Assert.Empty(asked);
    }

    [Fact]
    public void OnlyTheStepsVerbsReachIt_SoTheRuntimeHelpersOwnArgumentsStayItsOwn()
    {
        Assert.True(McpClientsStep.Wants(new[] { "--reconcile-clients", "install" }));
        Assert.True(McpClientsStep.Wants(new[] { "--unregister-clients" }));
        Assert.False(McpClientsStep.Wants(new[] { "--register-codex", "install" }));
        Assert.False(McpClientsStep.Wants(new[] { "--from", @"C:\x\." }));
        Assert.False(McpClientsStep.Wants(Array.Empty<string>()));
    }

    [Theory]
    [InlineData(McpClientOutcome.Registered, McpClientsStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.SettingsUpdated, McpClientsStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.AlreadyRegistered, McpClientsStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.Unregistered, McpClientsStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.NothingToUnregister, McpClientsStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.ClientNotFound, McpClientsStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.Refused, McpClientsStep.ExitCode.Refused)]
    [InlineData(McpClientOutcome.Failed, McpClientsStep.ExitCode.Failed)]
    [InlineData(McpClientOutcome.NotAttempted, McpClientsStep.ExitCode.NotAttempted)]
    public void EveryOutcomeHasItsExitCode(McpClientOutcome outcome, McpClientsStep.ExitCode expected)
    {
        Assert.Equal(expected, McpClientsStep.ToExitCode(outcome));
    }

    // ===== What the build carries =====

    private static string PayloadScript() => File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "host", "Publish-AddInPayload.ps1"));

    private static string Pinned(string script, string name)
    {
        Match m = Regex.Match(script, @"(?m)^\$" + Regex.Escape(name) + @"\s*=\s*'?([^'\r\n]+?)'?\s*$");
        Assert.True(m.Success, "Publish-AddInPayload.ps1 pins no $" + name);
        return m.Groups[1].Value;
    }

    [Fact]
    public void TheBuildPutsRegisterAIWhereTheHelperLooksForIt()
    {
        string script = PayloadScript();

        Assert.Equal(RegisterAiTool.FolderName, Pinned(script, "RegisterAiPublishFolder"));
        Assert.Equal(RegisterAiTool.FileName, Pinned(script, "RegisterAiFileName"));
        // publish\* is the installer's one rule for the payload, so publish\RegisterAI lands at {app}\RegisterAI.
        Assert.Contains("Source: \"publish\\*\"; DestDir: \"{app}\"; Flags: ignoreversion recursesubdirs createallsubdirs", InstallerScript.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void ThePinIsTheOneTestbedMediaDeclares()
    {
        string script = PayloadScript();
        string media = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "MEDIA.md"));
        string version = Pinned(script, "RegisterAiVersion");
        string sha256 = Pinned(script, "RegisterAiSha256");
        string bytes = Pinned(script, "RegisterAiBytes");

        Assert.Matches("^[0-9A-F]{64}$", sha256);
        Assert.Contains("| SHA-256 | `" + sha256 + "` |", media, StringComparison.Ordinal);
        Assert.Contains("version **" + version + "**", media, StringComparison.Ordinal);
        Assert.Contains("**" + long.Parse(bytes, System.Globalization.CultureInfo.InvariantCulture).ToString("N0", System.Globalization.CultureInfo.InvariantCulture) + " bytes**", media, StringComparison.Ordinal);
        Assert.Contains("/releases/download/v" + version + "/RegisterAI.exe", Pinned(script, "RegisterAiSource"), StringComparison.Ordinal);
    }
}
