// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup's part in the entries of the mail server in the AI apps. <c>Installer.iss</c>, whose Pascal runs nowhere in this
/// suite, has setup's helper bring every app to what OutlookAI Settings say, at every install and every silent update, and
/// take OutlookAI's entries out before the uninstaller removes the files. The helper reads its arguments, writes the lines
/// for setup's log and turns what each app came to into an exit code. The build carries RegisterAI where the helper looks for
/// it, at the version and hash in <c>Testbed/media/media.json</c>.
/// </summary>
public sealed class InstallerClientRegistrationTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 15, 10, 0, 0, DateTimeKind.Utc);

    // ===== Installer.iss =====

    /// <summary>
    /// Inno Setup writes a log only when told to, and neither the add-in's updater nor Windows Settings passes /LOG: without
    /// these two every line the script logs, an app's own error among them, goes nowhere.
    /// </summary>
    [Fact]
    public void SetupAndTheUninstallerAlwaysWriteTheirLog()
    {
        string[] setup = InstallerScript.Section(InstallerScript.Text(), "Setup");

        Assert.Contains("SetupLogging=yes", setup);
        Assert.Contains("UninstallLogging=yes", setup);
    }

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
        Assert.Matches(@"(?s)if CurUninstallStep = usUninstall then\s+begin.*\bUnregisterFromClients;.*?\bend;", uninstall);
    }

    [Fact]
    public void EveryPassRunsTheHelperFromTheInstallFolder_AsTheUser_WithItsLinesInTheLog()
    {
        string iss = InstallerScript.Text();
        string run = InstallerScript.Routine(iss, "function", "RunClientsPass");
        string helper = InstallerScript.Routine(iss, "function", "RunHelper");
        string reconcile = InstallerScript.Routine(iss, "procedure", "ReconcileClients");
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromClients");

        Assert.Contains("ExpandConstant('{app}\\RuntimeSetup\\OutlookAI.RuntimeSetup.exe')", run, StringComparison.Ordinal);
        Assert.Contains("if not FileExists(Helper) then", run, StringComparison.Ordinal);
        // Each line the helper prints goes into setup's log, or the uninstaller's.
        Assert.Contains("RunHelper(Helper, Verb, @NoteClientLine)", run, StringComparison.Ordinal);
        Assert.Matches(@"begin\s+Log\(S\);", InstallerScript.Routine(iss, "procedure", "NoteClientLine"));
        // It raises an exception where the output cannot be redirected, and an install does not stop for that.
        Assert.Matches(@"try\s+if not ExecAndLogOutput[^;]+;\s+except\s+Log\(GetExceptionMessage\);", helper);
        foreach (string routine in new[] { run, reconcile, unregister })
        {
            Assert.DoesNotContain("runas", routine, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("ShellExec", routine, StringComparison.Ordinal);
            if (routine != unregister)
                Assert.DoesNotContain("MsgBox", routine, StringComparison.Ordinal);
            // Setup names no app: RegisterAI does.
            Assert.DoesNotMatch("(?i)claude|codex|chatgpt|deepseek", routine);
        }

        Assert.Matches(@"if WasInstalled then\s+RunClientsPass\('" + McpClientsStep.ReconcileVerb + @" update', '[^']+'\)\s+else\s+RunClientsPass\('" + McpClientsStep.ReconcileVerb + " install', '", reconcile);
        Assert.Contains("RunClientsPass('" + McpClientsStep.UnregisterVerb + "', '", unregister, StringComparison.Ordinal);
    }

    /// <summary>
    /// After an uninstall there is no OutlookAI Settings to say that an app kept its entry, which names a program that is gone.
    /// So the uninstaller says it. An app can also keep only the approval of OutlookAI's tools, which is another sentence. The words are
    /// the ones the helper writes.
    /// </summary>
    [Fact]
    public void AnUninstallThatLeavesAnEntryBehindSaysInWhichApp()
    {
        string iss = InstallerScript.Text();
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromClients");
        string note = InstallerScript.Routine(iss, "procedure", "NoteClientLine");
        string run = InstallerScript.Routine(iss, "function", "RunClientsPass");

        Assert.Matches(@"(?s)if \(not RunClientsPass\('" + McpClientsStep.UnregisterVerb + @"', '[^']+'\)\) and \(not UninstallSilent\) then\s+begin.*MsgBox\(.*AppsThatKeepTheEntry", unregister);
        Assert.Contains("Result := (ResultCode = " + (int)McpClientsStep.ExitCode.Done + ") or (ResultCode = " + (int)McpClientsStep.ExitCode.SettingsNotSet + ");", run, StringComparison.Ordinal);
        foreach (McpClientOutcome outcome in Enum.GetValues<McpClientOutcome>())
        {
            string? list = McpClientsStep.ToExitCode(outcome) switch
            {
                McpClientsStep.ExitCode.Done => null,
                McpClientsStep.ExitCode.SettingsNotSet => "AppsThatKeepTheApproval",
                _ => "AppsThatKeepTheEntry",
            };
            Match listed = Regex.Match(note, @"\(Pos\('" + McpClientPassReport.Word(outcome) + @": ', Word\) = 1\)[^;]*?then\s+AddApp\((?<list>\w+), Copy\(S, 1, P - 1\)\)");
            Assert.Equal(list, listed.Success ? listed.Groups["list"].Value : null);
        }

        Assert.Matches(@"(?s)if \(AppsThatKeepTheApproval <> ''\) and \(not UninstallSilent\) then\s+MsgBox\(.*AppsThatKeepTheApproval", unregister);
        Assert.Contains("UninstallProgressForm.StatusLabel.Caption := '", unregister, StringComparison.Ordinal);
    }

    /// <summary>
    /// Without the helper nothing takes the entries out, and each goes on naming a program that is gone. Only an OutlookAI without a mail
    /// server has none to take out, and no helper either.
    /// </summary>
    [Fact]
    public void AMissingHelperIsAFailure_WhereThereIsAMailServer()
    {
        Assert.Matches(
            @"(?s)if not FileExists\(Helper\) then\s+begin.*Result := not FileExists\(ExpandConstant\('\{app\}\\McpServer\\OutlookAI\.McpServer\.exe'\)\);.*\bexit;\s+end;",
            InstallerScript.Routine(InstallerScript.Text(), "function", "RunClientsPass"));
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
        string log = InstallerScript.Routine(InstallerScript.Text(), "function", "RunClientsPass");

        Assert.Equal(0, (int)McpClientsStep.ExitCode.Done);
        foreach (McpClientsStep.ExitCode code in Enum.GetValues<McpClientsStep.ExitCode>().Where(c => c != McpClientsStep.ExitCode.BadArguments))
            Assert.Matches(@"(?m)^    " + (int)code + @": Log\('", log);
    }

    // ===== The helper's step =====

    private static McpClientReconcileResult Result(McpClientPass pass, McpClientOutcome claude, McpClientOutcome codex)
    {
        return new McpClientReconcileResult(
            new[]
            {
                new McpClientPassReport(McpClients.ClaudeCode, "Claude Code", pass, claude, null, "Claude Code's sentence.", null, Now),
                new McpClientPassReport(McpClients.Codex, "Codex", pass, codex, null, "Codex's sentence.", null, Now),
            },
            null,
            null);
    }

    /// <summary>A pass that could do nothing in any app is a line and an exit code too.</summary>
    [Fact]
    public void WhatKeptThePassFromItsWorkIsALineOfItsOwn()
    {
        var output = new StringWriter();
        var problem = new McpClientPassReport("", "", McpClientPass.Update, McpClientOutcome.Failed, null, "RegisterAI gave no answer.", null, Now);

        McpClientsStep.ExitCode code = McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, _ => new McpClientReconcileResult(Array.Empty<McpClientPassReport>(), problem, null), output);

        Assert.Equal(McpClientsStep.ExitCode.Failed, code);
        Assert.Equal("failed: RegisterAI gave no answer.", output.ToString().Trim());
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
    [InlineData(McpClientOutcome.SettingsNotSet, McpClientOutcome.NotAttempted, McpClientsStep.ExitCode.NotAttempted)]
    [InlineData(McpClientOutcome.SettingsNotSet, McpClientOutcome.Registered, McpClientsStep.ExitCode.SettingsNotSet)]
    [InlineData(McpClientOutcome.SettingsUpdated, McpClientOutcome.NothingToUnregister, McpClientsStep.ExitCode.Done)]
    public void TheExitCodeIsTheWorstAnyAppCameTo(McpClientOutcome claude, McpClientOutcome codex, McpClientsStep.ExitCode expected)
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
    [InlineData(McpClientOutcome.SettingsNotSet, McpClientsStep.ExitCode.SettingsNotSet)]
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
        Assert.Contains("Source: \"publish\\*\"; DestDir: \"{app}\"; Excludes: \"\\McpServer\\OutlookAI.McpServer.exe\"; Flags: ignoreversion recursesubdirs createallsubdirs", InstallerScript.Text(), StringComparison.Ordinal);
    }

    /// <summary>The build holds RegisterAI to the one list of install files, and the document names the version it has.</summary>
    [Fact]
    public void ThePinIsTheOneTestbedMediaDeclares()
    {
        string testbed = Path.Combine(RepoPaths.RepoRoot(), "Testbed");
        using JsonDocument list = JsonDocument.Parse(File.ReadAllText(Path.Combine(testbed, "media", "media.json")));
        JsonElement item = list.RootElement.GetProperty("files").EnumerateArray().Single(f => f.GetProperty("id").GetString() == "registerai");
        string version = item.GetProperty("version").GetString()!;

        Assert.Equal("$registerAiItem.version", Pinned(PayloadScript(), "RegisterAiVersion"));
        Assert.Equal("$registerAiItem.sha256.ToUpperInvariant()", Pinned(PayloadScript(), "RegisterAiSha256"));
        Assert.Matches("^[0-9a-f]{64}$", item.GetProperty("sha256").GetString()!);
        Assert.EndsWith("/releases/download/v" + version + "/RegisterAI.exe", item.GetProperty("url").GetString()!, StringComparison.Ordinal);
        Assert.Contains("RegisterAI **" + version + "**", File.ReadAllText(Path.Combine(testbed, "MEDIA.md")), StringComparison.Ordinal);
    }
}
