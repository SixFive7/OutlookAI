using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.RuntimeSetup;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one pass setup's helper, the add-in at every Outlook start and OutlookAI Settings run, against a
/// RegisterAI played by its own contract, so no app and no configuration is touched. What it holds is the
/// maintainer's decision of 2026-12-26: "register the default registerai way (all harnesses no specific
/// timeouts) by default. Only if the user goes into the gui [...] and there specify a specific harness to be
/// enabled/disabled do I want these apps to use the advanced registerai options to set that."
/// </summary>
public sealed class McpClientReconcilerTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 26, 10, 0, 0, DateTimeKind.Utc);

    private static readonly McpClientSettings Defaults = new McpClientSettings();

    private static McpClientSettings Off(params string[] apps) => new McpClientSettings(apps);

    /// <summary>An install folder with the server in it, as setup leaves one.</summary>
    private sealed class Install : IDisposable
    {
        public Install()
        {
            Dir = Path.Combine(Path.GetTempPath(), "q246b-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path.Combine(Dir, "McpServer"));
            File.WriteAllText(Server, "stand-in");
        }

        public string Dir { get; }

        public string Server => McpClientRegistrar.ServerPathUnder(Dir);

        public string Older => Path.Combine(Dir, "OldServer", "OutlookAI.McpServer.exe");

        public void Dispose()
        {
            try { Directory.Delete(Dir, true); }
            catch (IOException) { }
        }
    }

    private sealed class MemoryStore : IMcpClientStatusStore
    {
        public McpClientStatusReading? Saved { get; private set; }

        public int Forgotten { get; private set; }

        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc)
        {
            reading = Saved!;
            readUtc = Now;
            return Saved != null;
        }

        public void Write(McpClientStatusReading reading, DateTime readUtc) => Saved = reading;

        public void Forget()
        {
            Saved = null;
            Forgotten++;
        }
    }

    private sealed class Claim : IDisposable
    {
        public int Released { get; private set; }

        public void Dispose() => Released++;
    }

    private static McpClientReconcileResult Reconcile(
        McpClientPass pass, string? installDir, IRegisterAi? tool, McpClientSettings settings,
        bool runtime = true, MemoryStore? store = null, List<McpClientReconcileResult>? recorded = null, Claim? claim = null, bool claimTaken = true)
    {
        return McpClientReconciler.Reconcile(pass, installDir, tool, () => runtime, settings, () => Now,
            result => recorded?.Add(result), store ?? new MemoryStore(),
            wait =>
            {
                Assert.Equal(McpClientReconciler.ClaimWait, wait);
                return claimTaken ? claim ?? new Claim() : null;
            });
    }

    private static McpClientPassReport For(McpClientReconcileResult result, string client) => result.Reports.Single(r => r.Client == client);

    // ===== Every app on: one call that names nothing =====

    [Theory]
    [InlineData(McpClientPass.Install)]
    [InlineData(McpClientPass.Update)]
    [InlineData(McpClientPass.Launch)]
    [InlineData(McpClientPass.Settings)]
    public void WithEveryAppOnAPassIsOneRegisterThatNamesNoApp(McpClientPass pass)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        var store = new MemoryStore();
        var recorded = new List<McpClientReconcileResult>();
        var claim = new Claim();

        McpClientReconcileResult result = Reconcile(pass, install.Dir, tool, Defaults, store: store, recorded: recorded, claim: claim);

        Assert.Equal(new[] { "register", "--name", "outlookai", "--owned-root", install.Dir, "--", install.Server }, Assert.Single(tool.Calls));
        Assert.Equal(new[] { "Claude Code", "Codex", "DeepSeek Harness" }, result.Reports.Select(r => r.Name));
        Assert.All(result.Reports, r => Assert.Equal((pass, McpClientOutcome.Registered, "added", install.Server), (r.Pass, r.Outcome, r.Action, r.Command)));
        Assert.All(tool.Apps, app => Assert.Equal((install.Server, app.CanAsk ? "approve" : null), (app.Command, app.Line)));
        Assert.Null(result.Problem);
        Assert.Same(result, Assert.Single(recorded));
        // The answer says what every app holds now, so it is the reading outlook_health and the window show.
        Assert.Same(result.Reading, store.Saved);
        Assert.Equal("ours", store.Saved!.Document!.For("codex")!.After.State);
        Assert.Equal(1, claim.Released);
    }

    [Theory]
    [InlineData(null, new string[0])]
    [InlineData(true, new[] { "--tool-approval", "approve" })]
    [InlineData(false, new[] { "--tool-approval", "unset" })]
    public void TheApprovalIsPassedOnlyWhereAPersonChose(bool? chosen, string[] expected)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();

        Reconcile(McpClientPass.Launch, install.Dir, tool, new McpClientSettings(null, chosen));

        IReadOnlyList<string> call = Assert.Single(tool.Calls);
        Assert.Equal(expected, call.Skip(5).TakeWhile(a => a != "--"));
        Assert.Equal(chosen == false ? null : "approve", tool.Codex.Line);
    }

    [Fact]
    public void AnEntryAnOlderInstallWroteIsPointedHere_AndWhatAPersonSetOnItStays()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = install.Older;
        tool.Codex.Line = "prompt";
        tool.Codex.ToolTimeout = 1200;

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install.Dir, tool, Defaults);

        McpClientPassReport codex = For(result, "codex");
        Assert.Equal(McpClientOutcome.Registered, codex.Outcome);
        Assert.Contains(install.Older, codex.Detail, StringComparison.Ordinal);
        Assert.Equal((install.Server, "prompt", 1200.0), (tool.Codex.Command, tool.Codex.Line, tool.Codex.ToolTimeout!.Value));
    }

    // ===== An app nobody here has heard of =====

    /// <summary>
    /// "If at a later date we add more providers and harnesses to registerai I do not want to have to change the
    /// code of browserai or outlookai other than including the latest registerai." A RegisterAI that knows one app
    /// more: OutlookAI registers there, and its name, its error and its advice reach everything that shows them.
    /// </summary>
    [Fact]
    public void AnAppALaterRegisterAiAddsIsRegisteredAndShown_WithItsNameItsErrorAndItsAdvice()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        var newcomer = new SimulatedRegisterAi.App("lumen-9", "Lumen Nine")
        {
            HasCommand = false,
            Standing = "Lumen Nine has the server switched off; its own window switches it on.",
            SettingsFail = "Lumen Nine wrote the approval and it does not read back.",
        };
        tool.Apps.Insert(1, newcomer);

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install.Dir, tool, Defaults);

        Assert.Equal(install.Server, newcomer.Command);
        Assert.Single(tool.Calls);
        McpClientPassReport report = For(result, "lumen-9");
        Assert.Equal(McpClientOutcome.SettingsNotSet, report.Outcome);
        string[] said = { "Lumen Nine", newcomer.SettingsFail, newcomer.Standing };

        // The window's line, from the reading every process shares.
        RegisterAiResult read = result.Reading!.Document!.For("lumen-9")!;
        string window = McpClientRegistrar.Describe(read, wanted: true);
        Assert.True(McpClientRegistrar.IsProblem(read, wanted: true));

        // outlook_health, from that reading and the record.
        RegisterAiHealthView health = HealthReporting.ReadRegisterAi(install.Dir, tool.Executable,
            new McpClientStatusSnapshot(result.Reading, Now, true, false), Defaults, result.Reports, result.Problem);
        RegisterAiClientHealthView row = health.Clients!.Single(c => c.Client == "lumen-9");
        Assert.Equal((newcomer.Name, newcomer.SettingsFail, "ours"), (row.Name, row.Error, row.State));
        Assert.Contains(newcomer.Standing, row.Advice!);

        // Setup's log, from what the helper writes.
        var log = new StringWriter();
        Assert.Equal(McpClientsStep.ExitCode.SettingsNotSet, McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, _ => result, log));

        foreach (string shown in new[] { report.Detail, window, health.LastPasses!.Single(p => p.Client == "lumen-9").Detail, log.ToString() })
            Assert.All(said, words => Assert.Contains(words, shown, StringComparison.Ordinal));
        // The advice settings-not-set says what the error says; it is not said twice.
        Assert.Equal(report.Detail.IndexOf(newcomer.SettingsFail, StringComparison.Ordinal), report.Detail.LastIndexOf(newcomer.SettingsFail, StringComparison.Ordinal));
    }

    // ===== The one seam: the switches become arguments =====

    [Fact]
    public void TheSwitchesBecomeArgumentsInOneMethod()
    {
        var tool = new SimulatedRegisterAi();
        tool.Apps.Add(new SimulatedRegisterAi.App("lumen-9", "Lumen Nine"));
        RegisterAiDocument status = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool).Document!;

        Assert.Empty(McpClientReconciler.HarnessArguments(Defaults, null)!);
        Assert.Equal(new[] { "--harness", "claude-code", "--harness", "deepseek-harness", "--harness", "lumen-9" }, McpClientReconciler.HarnessArguments(Off("codex"), status));
        Assert.Equal(new[] { "--harness", "lumen-9" }, McpClientReconciler.HarnessArguments(Off("codex", "claude-code", "deepseek-harness"), status));
        // Naming none would mean every app, so with nothing left there is no call to make.
        Assert.Null(McpClientReconciler.HarnessArguments(Off("codex", "claude-code", "deepseek-harness", "lumen-9"), status));
        Assert.Null(McpClientReconciler.HarnessArguments(Off("codex"), null));
    }

    /// <summary>And only there: the option is one constant, one method builds it, and the pass asks the seam once.</summary>
    [Fact]
    public void NoOtherCodeTurnsASwitchIntoAnArgument()
    {
        string root = RepoPaths.RepoRoot();
        List<string> product = new[] { "McpServer/OutlookAI.Core", "McpServer/OutlookAI.McpServer", "McpServer/OutlookAI.RuntimeSetup", "Services", "TaskPane" }
            .SelectMany(folder => Directory.EnumerateFiles(Path.Combine(root, folder), "*.cs", SearchOption.AllDirectories))
            .Where(file => !file.Contains(Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar, StringComparison.Ordinal))
            .ToList();
        Assert.True(product.Count > 50, "only " + product.Count + " product files were found under " + root);
        List<string> code = product.SelectMany(File.ReadLines).Where(line => !line.TrimStart().StartsWith("//", StringComparison.Ordinal)).ToList();

        Assert.Single(code, line => line.Contains("\"--harness\"", StringComparison.Ordinal));
        Assert.Single(code, line => line.Contains("RegisterAiOptions.HarnessOption", StringComparison.Ordinal));
        Assert.Equal(2, code.Count(line => line.Contains("HarnessArguments(", StringComparison.Ordinal)));
        foreach (string gone in new[] { "\"--client\"", "\"--scope\"", "\"--project\"", "\"--client-exe\"", "\"--codex-", "\"--take-over\"", "\"--replace\"" })
            Assert.DoesNotContain(code, line => line.Contains(gone, StringComparison.Ordinal));
    }

    [Fact]
    public void AnAppSwitchedOffIsTakenOutOnce_AndNotRegisteredFirstAtAnyLaterStart()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        Reconcile(McpClientPass.Install, install.Dir, tool, Defaults);
        tool.Calls.Clear();
        var store = new MemoryStore();

        McpClientReconcileResult switched = Reconcile(McpClientPass.Settings, install.Dir, tool, Off("codex"), store: store);

        Assert.Equal(new[] { "status", "unregister", "register" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(new[] { "unregister", "--name", "outlookai", "--owned-root", install.Dir, "--harness", "codex" }, tool.Calls[1]);
        Assert.Equal(new[] { "--harness", "claude-code", "--harness", "deepseek-harness" }, tool.Calls[2].Skip(5).TakeWhile(a => a != "--"));
        Assert.Null(tool.Codex.Command);
        Assert.Equal(McpClientOutcome.Unregistered, For(switched, "codex").Outcome);
        Assert.Equal(McpClientOutcome.AlreadyRegistered, For(switched, "claude-code").Outcome);
        Assert.Null(switched.Reading);
        Assert.Null(store.Saved);

        tool.Calls.Clear();
        int written = tool.Written;
        McpClientReconcileResult start = Reconcile(McpClientPass.Launch, install.Dir, tool, Off("codex"), store: store);

        Assert.Equal(new[] { "status", "register" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(written, tool.Written);
        Assert.Null(tool.Codex.Command);
        Assert.Equal(McpClientOutcome.NothingToUnregister, For(start, "codex").Outcome);
        // Nothing was written, so the status still says what every app holds, the one that is off included.
        Assert.Equal("absent", store.Saved!.Document!.For("codex")!.After.State);

        Reconcile(McpClientPass.Settings, install.Dir, tool, Defaults);
        Assert.Equal(install.Server, tool.Codex.Command);
    }

    [Fact]
    public void WithEveryAppSwitchedOffNothingIsRegistered()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = install.Server;

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, Off(tool.Apps.Select(a => a.Id).ToArray()));

        Assert.Equal(new[] { "status", "unregister" }, tool.Calls.Select(c => c[0]));
        Assert.All(tool.Apps, app => Assert.Null(app.Command));
        Assert.Equal(3, result.Reports.Count);
    }

    /// <summary>RegisterAI gives exit code 5 when any app a call names is missing, also where the others are done: that is no problem here.</summary>
    [Fact]
    public void ANamedAppThatIsNotOnThisPcIsNoProblem_ThoughTheExitCodeIsFive()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.DeepSeek.Found = false;

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, Off("codex"));

        Assert.Equal(5, tool.ExitCodes[^1]);
        Assert.Null(result.Problem);
        Assert.All(result.Reports, r => Assert.True(r.IsWhatWasAskedFor, r.Detail));
        Assert.Equal(McpClientOutcome.ClientNotFound, For(result, "deepseek-harness").Outcome);
    }

    // ===== The time limits =====

    /// <summary>What a build of 2026-12-21 to 2026-12-26 wrote on Codex's entry is found on the entry and taken off, exactly it and nothing else.</summary>
    [Theory]
    [InlineData(60.0, 700.0, null, null, new[] { "--startup-timeout", "unset", "--tool-timeout", "unset" })]
    [InlineData(60.0, 1200.0, null, 1200.0, new[] { "--startup-timeout", "unset" })]
    [InlineData(null, 700.0, null, null, new[] { "--tool-timeout", "unset" })]
    [InlineData(120.0, 700.5, 120.0, 700.5, null)]
    [InlineData(700.0, 60.0, 700.0, 60.0, null)]
    [InlineData(null, null, null, null, null)]
    public void OurOldLimitsComeOffAnEntryThatHasThem_AndAnyOtherStays(double? startup, double? toolLimit, double? startupAfter, double? toolAfter, string[]? asked)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = install.Server;
        tool.Codex.Line = "approve";
        tool.Codex.StartupTimeout = startup;
        tool.Codex.ToolTimeout = toolLimit;
        // OutlookAI never wrote a limit in another app, so one there is a person's, whatever its value.
        tool.DeepSeek.Command = install.Server;
        tool.DeepSeek.StartupTimeout = 60;
        tool.DeepSeek.ToolTimeout = 700;

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install.Dir, tool, Defaults);

        Assert.Equal((startupAfter, toolAfter), (tool.Codex.StartupTimeout, tool.Codex.ToolTimeout));
        Assert.Equal((60, 700), (tool.DeepSeek.StartupTimeout, tool.DeepSeek.ToolTimeout));
        Assert.Equal(asked == null ? 1 : 2, tool.Calls.Count);
        if (asked != null)
        {
            Assert.Equal(new[] { "--harness", "codex" }.Concat(asked), tool.Calls[1].Skip(5).TakeWhile(a => a != "--"));
            Assert.Equal(McpClientOutcome.SettingsUpdated, For(result, "codex").Outcome);
            Assert.Contains("The time limits an earlier OutlookAI wrote there are off", For(result, "codex").Detail, StringComparison.Ordinal);
        }

        tool.Calls.Clear();
        Reconcile(McpClientPass.Launch, install.Dir, tool, Defaults);
        Assert.Single(tool.Calls);
    }

    /// <summary>The call that takes a limit off says the approval again: left out, RegisterAI would approve an entry a person has it off.</summary>
    [Fact]
    public void TakingTheLimitsOffDoesNotApproveWhereAPersonSwitchedThatOff()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = install.Older;
        tool.Codex.Line = "approve";
        tool.Codex.StartupTimeout = 60;
        tool.Codex.ToolTimeout = 700;

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install.Dir, tool, new McpClientSettings(null, false));

        Assert.Null(tool.Codex.Line);
        Assert.Equal((null, null), (tool.Codex.StartupTimeout, tool.Codex.ToolTimeout));
        Assert.All(tool.Calls, call => Assert.Contains("unset", call));
        // It was pointed here too, and that is what the pass came to.
        Assert.Equal((McpClientOutcome.Registered, "replaced"), (For(result, "codex").Outcome, For(result, "codex").Action));
    }

    // ===== Exit code 6 =====

    [Fact]
    public void ExitCodeSixIsADoneEntryWithItsErrorShown()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.SettingsFail = "Codex kept the approval as it was.";

        McpClientReconcileResult result = Reconcile(McpClientPass.Install, install.Dir, tool, Defaults);

        Assert.Equal(6, Assert.Single(tool.ExitCodes));
        Assert.Equal(install.Server, tool.Codex.Command);
        McpClientPassReport codex = For(result, "codex");
        Assert.Equal((McpClientOutcome.SettingsNotSet, "added"), (codex.Outcome, codex.Action));
        Assert.Contains("Registered OutlookAI's mail server in Codex", codex.Detail, StringComparison.Ordinal);
        Assert.Contains("Codex kept the approval as it was.", codex.Detail, StringComparison.Ordinal);
        Assert.False(codex.IsWhatWasAskedFor);
        Assert.Null(result.Problem);
        Assert.Equal(McpClientOutcome.Registered, For(result, "claude-code").Outcome);
    }

    // ===== No app found, and one that is not there =====

    [Fact]
    public void AnAppThatIsNotThereIsNoProblem_UnlessNoneIs()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Claude.Found = false;
        tool.DeepSeek.Found = false;

        McpClientReconcileResult one = Reconcile(McpClientPass.Install, install.Dir, tool, Defaults);

        Assert.Equal(0, tool.ExitCodes[^1]);
        Assert.Null(one.Problem);
        Assert.Equal(McpClientOutcome.ClientNotFound, For(one, "claude-code").Outcome);
        // RegisterAI's own error about it names every place it looked; an app a person does not have is not worth that.
        Assert.DoesNotContain("--harness-exe", For(one, "claude-code").Detail, StringComparison.Ordinal);

        tool.Codex.Found = false;
        McpClientReconcileResult none = Reconcile(McpClientPass.Launch, install.Dir, tool, Defaults);

        Assert.Equal(5, tool.ExitCodes[^1]);
        Assert.Equal(McpClientOutcome.ClientNotFound, none.Problem!.Outcome);
        Assert.Contains("found none of these apps on this PC: Claude Code, Codex, DeepSeek Harness", none.Problem.Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientsStep.ExitCode.Done, McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, _ => none, TextWriter.Null));
    }

    // ===== What is not OutlookAI's =====

    [Fact]
    public void AnEntryOutlookAIDidNotWriteAndAConfigurationThatCannotBeReadAreLeft_AndTheOtherAppIsStillDone()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = @"C:\Tools\outlookai-wrapper.exe";
        tool.Codex.Unreadable = "'config.toml' is not TOML at line 3.";

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, Defaults);

        Assert.Equal(@"C:\Tools\outlookai-wrapper.exe", tool.Claude.Command);
        Assert.Equal(McpClientOutcome.Refused, For(result, "claude-code").Outcome);
        Assert.Contains(@"C:\Tools\outlookai-wrapper.exe", For(result, "claude-code").Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Refused, For(result, "codex").Outcome);
        Assert.Contains("not TOML at line 3", For(result, "codex").Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Registered, For(result, "deepseek-harness").Outcome);
    }

    [Fact]
    public void AChangeThatFailsSaysWhyAndHowToMakeItByHand_WhereThereIsAWay()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.WriteFails = "codex.exe exited 1.";
        tool.DeepSeek.WriteFails = "'cordis.patch.yml' was not written.";

        McpClientReconcileResult result = Reconcile(McpClientPass.Install, install.Dir, tool, Defaults);

        Assert.Equal(1, Assert.Single(tool.ExitCodes));
        Assert.Equal(McpClientOutcome.Failed, For(result, "codex").Outcome);
        Assert.Contains("codex.exe exited 1.", For(result, "codex").Detail, StringComparison.Ordinal);
        Assert.Contains("By hand, in PowerShell: codex mcp add outlookai", For(result, "codex").Detail, StringComparison.Ordinal);
        Assert.DoesNotContain("By hand", For(result, "deepseek-harness").Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Registered, For(result, "claude-code").Outcome);
    }

    // ===== The uninstaller =====

    [Fact]
    public void TheUninstallerTakesOutEveryEntryOfOursInOneCallThatNamesNothing_WithoutServerOrRuntime()
    {
        string gone = @"C:\Users\<user>\gone";
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = McpClientRegistrar.ServerPathUnder(gone);
        tool.DeepSeek.Command = McpClientRegistrar.ServerPathUnder(gone);
        tool.Claude.Command = @"C:\Tools\outlookai-wrapper.exe";

        // What a person switched off has no say in it.
        McpClientReconcileResult result = Reconcile(McpClientPass.Uninstall, gone, tool, Off("codex"), runtime: false);

        Assert.Equal(new[] { "unregister", "--name", "outlookai", "--owned-root", gone }, Assert.Single(tool.Calls));
        Assert.Null(tool.Codex.Command);
        Assert.Null(tool.DeepSeek.Command);
        Assert.Equal(@"C:\Tools\outlookai-wrapper.exe", tool.Claude.Command);
        Assert.Equal(new[] { McpClientOutcome.Refused, McpClientOutcome.Unregistered, McpClientOutcome.Unregistered }, result.Reports.Select(r => r.Outcome));
    }

    [Fact]
    public void AnEntryWhoseAppIsGoneIsSaidToBeStillThere()
    {
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = Docs.Server;
        tool.Claude.Found = false;

        McpClientReconcileResult result = Reconcile(McpClientPass.Uninstall, Docs.InstallDir, tool, Defaults);

        Assert.Equal(McpClientOutcome.Failed, For(result, "claude-code").Outcome);
        Assert.Contains("still there", For(result, "claude-code").Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.NothingToUnregister, For(result, "deepseek-harness").Outcome);
    }

    // ===== Where nothing can be run =====

    [Fact]
    public void NoServerOrNoRuntimeRegistersNothing_AndAnAppThatIsOffIsStillTakenOut()
    {
        using var install = new Install();
        string nowhere = @"C:\Users\<user>\nowhere";
        var tool = new SimulatedRegisterAi();

        McpClientReconcileResult noServer = Reconcile(McpClientPass.Install, nowhere, tool, Defaults);
        McpClientReconcileResult noRuntime = Reconcile(McpClientPass.Update, install.Dir, tool, Defaults, runtime: false);

        Assert.Empty(tool.Calls);
        Assert.Contains("is not installed at", noServer.Problem!.Detail, StringComparison.Ordinal);
        Assert.Contains(".NET 11 runtime", noRuntime.Problem!.Detail, StringComparison.Ordinal);
        Assert.All(new[] { noServer, noRuntime }, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Problem!.Outcome));

        tool.Codex.Command = install.Server;
        Reconcile(McpClientPass.Settings, install.Dir, tool, Off("codex"), runtime: false);
        Assert.Null(tool.Codex.Command);
        Assert.Null(tool.Claude.Command);
    }

    [Fact]
    public void NoRegisterAiNoInstallAndAClaimSomebodyHoldsAskNothing_AndSayWhy()
    {
        var unused = new FakeRegisterAi(_ => throw new InvalidOperationException("nothing may run"));
        var missing = new FakeRegisterAi(_ => throw new InvalidOperationException("nothing may run")) { Exists = false };
        var recorded = new List<McpClientReconcileResult>();
        var store = new MemoryStore();

        McpClientReconcileResult noTool = Reconcile(McpClientPass.Launch, Docs.InstallDir, missing, Defaults);
        McpClientReconcileResult noInstall = Reconcile(McpClientPass.Launch, null, unused, Defaults);
        McpClientReconcileResult busy = Reconcile(McpClientPass.Launch, Docs.InstallDir, unused, Defaults, store: store, recorded: recorded, claimTaken: false);

        Assert.Contains("RegisterAI is not installed at", noTool.Problem!.Detail, StringComparison.Ordinal);
        Assert.Contains("No installed OutlookAI was found", noInstall.Problem!.Detail, StringComparison.Ordinal);
        Assert.Contains("Another OutlookAI process", busy.Problem!.Detail, StringComparison.Ordinal);
        Assert.All(new[] { noTool, noInstall, busy }, r => Assert.Equal((McpClientOutcome.NotAttempted, 0), (r.Problem!.Outcome, r.Reports.Count)));
        Assert.Same(busy, Assert.Single(recorded));
        // The process that holds the claim keeps the reading.
        Assert.Equal(0, store.Forgotten);
    }

    [Fact]
    public void ARegisterAiThatGivesNoAnswerIsAProblem_AndNeverNothingRegistered()
    {
        using var install = new Install();
        var late = new FakeRegisterAi(new RegisterAiRun(null, "", "", true, null));
        var store = new MemoryStore();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, late, Defaults, store: store);

        Assert.Equal(McpClientOutcome.Failed, result.Problem!.Outcome);
        Assert.Contains("did not answer in time", result.Problem.Detail, StringComparison.Ordinal);
        Assert.Empty(result.Reports);
        Assert.Null(store.Saved!.Document);
        Assert.Contains("did not answer in time", store.Saved.Problem, StringComparison.Ordinal);
        Assert.Equal(McpClientRegistrar.RunWait, Assert.Single(late.Waits));
    }

    /// <summary>The release before 1.0.0 answers with "client" for "harness": read as nothing, it would say no app is registered.</summary>
    [Fact]
    public void AnAnswerThatDoesNotSayWhichAppItIsAboutIsNoAnswer()
    {
        using var install = new Install();
        string old = Docs.Document("register", 0, new object[] { new { client = "codex", clientPath = "x", action = "added" } }, version: "0.4.0");

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, new FakeRegisterAi(Docs.Ran(old)), Defaults);

        Assert.Contains("it is version 0.4.0, and this OutlookAI needs 1.0.0 or later", result.Problem!.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void WhateverGoesWrongIsAReport_NeverAnException()
    {
        using var install = new Install();
        var store = new MemoryStore();
        var claim = new Claim();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, new FakeRegisterAi(_ => throw new IOException("the disk is full")), Defaults, store: store, claim: claim);
        McpClientReconcileResult unrecorded = McpClientReconciler.Reconcile(McpClientPass.Launch, null, null, () => true, Defaults, () => Now,
            _ => throw new IOException("the key is locked"), store, _ => throw new IOException("no mutex"));

        Assert.Equal(McpClientOutcome.Failed, result.Problem!.Outcome);
        Assert.Contains("the disk is full", result.Problem.Detail, StringComparison.Ordinal);
        Assert.Equal(1, claim.Released);
        Assert.Contains("no mutex", unrecorded.Problem!.Detail, StringComparison.Ordinal);
    }

    // ===== Every start, every switch =====

    /// <summary>
    /// From every entry an app can start with and every way the switches can stand: the pass ends with each app as
    /// the settings say, the next one writes nothing, and no call of either names an app that is switched on
    /// while all are, or carries a limit.
    /// </summary>
    [Fact]
    public void FromEveryStartAPassEndsAsTheSettingsSay_TheNextWritesNothing_AndNoCallCarriesALimit()
    {
        using var install = new Install();
        var starts = new (string? Command, string? Line, double? Startup, double? Tool)[]
        {
            (null, null, null, null),
            (install.Server, null, 60, 700),
            (install.Server, "approve", 30, 300),
            (install.Server, "prompt", 120, 1200),
            (install.Older, "prompt", 60, 700),
            (install.Older, null, null, null),
            (@"C:\Tools\outlookai-wrapper.exe", null, null, null),
        };
        string[][] switches = { Array.Empty<string>(), new[] { "codex" }, new[] { "claude-code" }, new[] { "claude-code", "codex" } };
        int cases = 0;
        foreach (var start in starts)
        foreach (bool? chosen in new bool?[] { null, true, false })
        foreach (string[] off in switches)
        {
            var tool = new SimulatedRegisterAi();
            foreach (SimulatedRegisterAi.App app in tool.Apps)
            {
                app.Command = start.Command;
                app.Line = app.CanAsk ? start.Line : null;
                app.StartupTimeout = app.HasLimits ? start.Startup : null;
                app.ToolTimeout = app.HasLimits ? start.Tool : null;
            }

            var settings = new McpClientSettings(off, chosen);
            string label = start + ", switch " + (chosen?.ToString() ?? "never used") + ", off: " + string.Join(" ", off);

            McpClientReconcileResult first = Reconcile(McpClientPass.Install, install.Dir, tool, settings);
            int written = tool.Written, calls = tool.Calls.Count;
            Reconcile(McpClientPass.Launch, install.Dir, tool, settings);

            Assert.True(tool.Written == written, label + ": the second pass wrote");
            Assert.True(tool.Calls.Count - calls == (off.Length == 0 ? 1 : 2), label + ": the second pass made " + (tool.Calls.Count - calls) + " calls");
            Assert.All(first.Reports, r => Assert.NotEqual(McpClientOutcome.Failed, r.Outcome));
            Assert.Null(first.Problem);
            foreach (IReadOnlyList<string> call in tool.Calls)
            {
                Assert.DoesNotContain("--timeout", call);
                foreach (string limit in new[] { "--startup-timeout", "--tool-timeout" })
                {
                    int at = call.ToList().IndexOf(limit);
                    Assert.True(at < 0 || call[at + 1] == "unset", label + ": a call carries a limit: " + string.Join(" ", call));
                }
            }

            foreach (SimulatedRegisterAi.App app in tool.Apps)
            {
                bool foreign = start.Command != null && !start.Command.StartsWith(install.Dir, StringComparison.Ordinal);
                string? expected = foreign ? start.Command : off.Contains(app.Id) ? null : install.Server;
                Assert.True(app.Command == expected, label + ": " + app.Id + " names " + app.Command);
                if (foreign || expected == null)
                    continue;
                bool ours = app.Id == "codex" && start.Startup == 60;
                Assert.True(!app.HasLimits || (app.StartupTimeout, app.ToolTimeout) == (ours ? (null, null) : (start.Startup, start.Tool)),
                    label + ": " + app.Id + "'s limits are " + app.StartupTimeout + " and " + app.ToolTimeout);
                if (app.CanAsk)
                    Assert.True(chosen == true ? app.Line == "approve" : chosen == false ? app.Line != "approve" : app.Line == (start.Line ?? "approve"), label + ": " + app.Id + "'s line is " + app.Line);
            }

            cases++;
        }

        Assert.Equal(7 * 3 * 4, cases);
    }
}
