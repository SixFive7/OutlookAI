using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
using OutlookAI.RuntimeSetup;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup's half of the mail server's entry in the ChatGPT app (Q246, decided by the maintainer
/// 2026-12-15: "do it the same as browserai"): <c>Installer.iss</c>, whose Pascal runs nowhere in this
/// suite, runs setup's helper to register on every install and every silent update and to unregister
/// before the uninstaller removes the files; the helper's step reads its arguments and turns the pass
/// into the exit codes setup logs; and the build carries RegisterAI where the helper looks for it, at
/// the version and hash <c>Testbed/MEDIA.md</c> declares.
/// </summary>
public sealed class InstallerCodexRegistrationTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 15, 10, 0, 0, DateTimeKind.Utc);

    // ===== Installer.iss =====

    [Fact]
    public void SetupRegistersAfterTheRuntime_OnEveryInstallAndEverySilentUpdate()
    {
        string steps = InstallerScript.Routine(InstallerScript.Text(), "procedure", "CurStepChanged");

        Assert.Matches(@"(?m)^    RegisterWithCodex;\r?$", steps);
        int interactive = steps.IndexOf("if not WizardSilent then", StringComparison.Ordinal);
        int interactiveEnd = steps.IndexOf("\n    end;", interactive, StringComparison.Ordinal);
        int runtime = steps.IndexOf("SetUpServerRuntime;", StringComparison.Ordinal);
        int register = steps.IndexOf("RegisterWithCodex;", StringComparison.Ordinal);
        Assert.True(register > interactiveEnd, "RegisterWithCodex runs inside the interactive-only block, so a silent update would never register");
        Assert.True(register > runtime, "RegisterWithCodex runs before SetUpServerRuntime, so a first install would find no runtime and register nothing");
    }

    [Fact]
    public void TheUninstallerRemovesTheEntryBeforeItRemovesTheFiles()
    {
        string uninstall = InstallerScript.Routine(InstallerScript.Text(), "procedure", "CurUninstallStepChanged");

        // usUninstall comes before the files are removed, so the helper and RegisterAI are still there.
        Assert.Matches(@"if CurUninstallStep = usUninstall then\s+UnregisterFromCodex;", uninstall);
    }

    [Fact]
    public void BothPassesRunTheHelperFromTheInstallFolder_AsTheUser_WithItsOwnVerbs()
    {
        string iss = InstallerScript.Text();
        string register = InstallerScript.Routine(iss, "procedure", "RegisterWithCodex");
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromCodex");

        foreach (string routine in new[] { register, unregister })
        {
            Assert.Contains("ExpandConstant('{app}\\RuntimeSetup\\OutlookAI.RuntimeSetup.exe')", routine, StringComparison.Ordinal);
            Assert.Contains("if not FileExists(Helper) then", routine, StringComparison.Ordinal);
            Assert.Contains("SW_HIDE, ewWaitUntilTerminated, ResultCode", routine, StringComparison.Ordinal);
            Assert.DoesNotContain("runas", routine, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("ShellExec", routine, StringComparison.Ordinal);
            Assert.DoesNotContain("MsgBox", routine, StringComparison.Ordinal);
        }

        Assert.Contains("Exec(Helper, '" + CodexRegistrationStep.RegisterVerb + " ' + Pass,", register, StringComparison.Ordinal);
        Assert.Contains("Exec(Helper, '" + CodexRegistrationStep.UnregisterVerb + "',", unregister, StringComparison.Ordinal);
        Assert.Matches(@"if WasInstalled then\s+Pass := 'update'\s+else\s+Pass := 'install';", register);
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
        string log = InstallerScript.Routine(InstallerScript.Text(), "procedure", "LogCodexPass");

        Assert.Equal(0, (int)CodexRegistrationStep.ExitCode.Done);
        foreach (CodexRegistrationStep.ExitCode code in new[] { CodexRegistrationStep.ExitCode.Done, CodexRegistrationStep.ExitCode.Refused, CodexRegistrationStep.ExitCode.Failed, CodexRegistrationStep.ExitCode.NotAttempted })
            Assert.Matches(@"(?m)^    " + (int)code + @": Log\('", log);
        Assert.Contains(AddInServerContract.McpClientsKeyPath + "\\" + McpClients.Codex, log, StringComparison.Ordinal);
    }

    // ===== The helper's step =====

    [Theory]
    [InlineData("--register-codex|install", McpClientPass.Install)]
    [InlineData("--register-codex|update", McpClientPass.Update)]
    [InlineData("--unregister-codex", McpClientPass.Uninstall)]
    public void TheStepReadsItsArguments_RecordsThePass_AndAnswersWithItsExitCode(string args, McpClientPass pass)
    {
        bool removing = pass == McpClientPass.Uninstall;
        var tool = new FakeRegisterAi(Docs.Ran(removing
            ? Docs.Change("unregister", "removed", Docs.Entry("ours", Docs.Server), Docs.Entry("absent"))
            : Docs.Change("register", "none", Docs.Entry("ours", Docs.Server), Docs.Entry("ours", Docs.Server))));
        var recorded = new List<(string Client, McpClientPassReport Report)>();
        var output = new StringWriter();
        string dir = Path.Combine(Path.GetTempPath(), "q246-step-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(dir, "McpServer"));
        File.WriteAllText(McpClientRegistrar.ServerPathUnder(dir), "stand-in");
        try
        {
            CodexRegistrationStep.ExitCode code = CodexRegistrationStep.Run(args.Split('|'), dir, tool, () => true, Now, (c, r) => recorded.Add((c, r)), output);

            Assert.Equal(CodexRegistrationStep.ExitCode.Done, code);
            (string client, McpClientPassReport report) = Assert.Single(recorded);
            Assert.Equal(McpClients.Codex, client);
            Assert.Equal(pass, report.Pass);
            Assert.Equal(Now, report.Utc);
            Assert.StartsWith(McpClientPassReport.Word(report.Outcome) + ": ", output.ToString(), StringComparison.Ordinal);
            Assert.Equal(removing ? McpClientRegistrar.UnregisterArguments(dir) : McpClientRegistrar.RegisterArguments(dir), Assert.Single(tool.Calls));
        }
        finally
        {
            Directory.Delete(dir, true);
        }
    }

    [Theory]
    [InlineData("--register-codex")]
    [InlineData("--register-codex|settings_register")]
    [InlineData("--register-codex|install|extra")]
    [InlineData("--unregister-codex|now")]
    public void AnythingElseIsRefused_AndNothingIsRunOrRecorded(string args)
    {
        var tool = new FakeRegisterAi(_ => throw new InvalidOperationException("must not run"));
        var recorded = new List<McpClientPassReport>();

        CodexRegistrationStep.ExitCode code = CodexRegistrationStep.Run(args.Split('|'), Docs.InstallDir, tool, () => true, Now, (c, r) => recorded.Add(r), new StringWriter());

        Assert.Equal(CodexRegistrationStep.ExitCode.BadArguments, code);
        Assert.Empty(recorded);
        Assert.Empty(tool.Calls);
    }

    [Fact]
    public void OnlyTheStepsVerbsReachIt_SoTheRuntimeHelpersOwnArgumentsStayItsOwn()
    {
        Assert.True(CodexRegistrationStep.Wants(new[] { "--register-codex", "install" }));
        Assert.True(CodexRegistrationStep.Wants(new[] { "--unregister-codex" }));
        Assert.False(CodexRegistrationStep.Wants(new[] { "--from", @"C:\x\." }));
        Assert.False(CodexRegistrationStep.Wants(Array.Empty<string>()));
    }

    [Theory]
    [InlineData(McpClientOutcome.Registered, CodexRegistrationStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.AlreadyRegistered, CodexRegistrationStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.Unregistered, CodexRegistrationStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.NothingToUnregister, CodexRegistrationStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.ClientNotFound, CodexRegistrationStep.ExitCode.Done)]
    [InlineData(McpClientOutcome.Refused, CodexRegistrationStep.ExitCode.Refused)]
    [InlineData(McpClientOutcome.Failed, CodexRegistrationStep.ExitCode.Failed)]
    [InlineData(McpClientOutcome.NotAttempted, CodexRegistrationStep.ExitCode.NotAttempted)]
    public void EveryOutcomeHasItsExitCode(McpClientOutcome outcome, CodexRegistrationStep.ExitCode expected)
    {
        Assert.Equal(expected, CodexRegistrationStep.ToExitCode(outcome));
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
