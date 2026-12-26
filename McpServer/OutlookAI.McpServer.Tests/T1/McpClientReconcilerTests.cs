using OutlookAI.Core.AddIn;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one reconcile setup's helper, the add-in at every Outlook start and OutlookAI Settings run (the
/// maintainer's answer of 2026-12-15 to Q250 and Q252: "I want registration (if enabled in the browserai
/// settings and by default it is) to make sure the registration is re-done if need be on every install,
/// update and launch so that it follows the settings as set in browserai"). One RegisterAI read of both
/// apps, then a write per app only where its entry differs from the settings - against a fake RegisterAI,
/// so no app and no configuration is touched.
/// </summary>
public sealed class McpClientReconcilerTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 15, 10, 0, 0, DateTimeKind.Utc);

    private static readonly McpClientSettings BothOn = new McpClientSettings(true, true, null, null, null);

    /// <summary>An install folder with the server in it, as setup leaves one.</summary>
    private sealed class InstalledServer : IDisposable
    {
        public InstalledServer()
        {
            Dir = Path.Combine(Path.GetTempPath(), "q246b-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path.Combine(Dir, "McpServer"));
            File.WriteAllText(McpClientRegistrar.ServerPathUnder(Dir), "stand-in");
        }

        public string Dir { get; }

        public string Server => McpClientRegistrar.ServerPathUnder(Dir);

        public void Dispose()
        {
            try { Directory.Delete(Dir, true); }
            catch (IOException) { }
        }
    }

    private sealed class MemoryStore : IMcpClientStatusStore
    {
        private readonly Dictionary<string, string> _notTaken = new(StringComparer.Ordinal);

        public McpClientStatusReading? Saved { get; private set; }

        public int Forgotten { get; private set; }

        public string? ReadNotTaken(string client) => _notTaken.TryGetValue(client, out string? entry) ? entry : null;

        public void WriteNotTaken(string client, string? entry)
        {
            if (entry == null)
                _notTaken.Remove(client);
            else
                _notTaken[client] = entry;
        }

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
        public int Taken { get; set; }

        public int Released { get; private set; }

        public void Dispose() => Released++;
    }

    /// <summary>A fake RegisterAI: the status document given, and for every write the answer <paramref name="write"/> gives the verb and app.</summary>
    private static FakeRegisterAi Tool(string status, Func<string, string, string>? write = null)
    {
        return new FakeRegisterAi(arguments =>
        {
            string verb = arguments[0];
            if (verb == "status")
                return Docs.Ran(status);
            string client = arguments[arguments.ToList().IndexOf("--client") + 1];
            Assert.NotNull(write);
            return Docs.Ran(write!(verb, client));
        });
    }

    private static McpClientReconcileResult Reconcile(
        McpClientPass pass, string? installDir, IRegisterAi? tool, McpClientSettings settings,
        bool runtime = true, MemoryStore? store = null, List<(string Client, McpClientPassReport Report)>? recorded = null, Claim? claim = null, bool claimTaken = true)
    {
        claim ??= new Claim();
        return McpClientReconciler.Reconcile(pass, installDir, tool, () => runtime, settings, () => Now,
            (c, r) => recorded?.Add((c, r)), store,
            wait =>
            {
                Assert.Equal(McpClientReconciler.ClaimWait, wait);
                if (!claimTaken)
                    return null;
                claim.Taken++;
                return claim;
            });
    }

    // ===== The plan, one app at a time =====

    [Theory]
    // Wanted, and RegisterAI found the app: an absent entry is added, ours naming another file pointed here.
    [InlineData("codex", true, "absent", true, McpClientStep.Register)]
    [InlineData("claude-code", true, "absent", true, McpClientStep.Register)]
    [InlineData("codex", true, "ours-stale", true, McpClientStep.Register)]
    [InlineData("codex", true, "ours", true, McpClientStep.Nothing)]
    // Kept out: only an entry of ours goes, stale or not.
    [InlineData("codex", false, "ours", true, McpClientStep.Unregister)]
    [InlineData("claude-code", false, "ours-stale", true, McpClientStep.Unregister)]
    [InlineData("codex", false, "absent", true, McpClientStep.Nothing)]
    // Never OutlookAI's to write, whatever the settings say.
    [InlineData("codex", true, "foreign", true, McpClientStep.Nothing)]
    [InlineData("codex", false, "foreign", true, McpClientStep.Nothing)]
    [InlineData("codex", true, "unreadable", true, McpClientStep.Nothing)]
    [InlineData("codex", false, "unreadable", true, McpClientStep.Nothing)]
    [InlineData("codex", true, "unknown", true, McpClientStep.Nothing)]
    // Every write runs the app's own command line: without it, nothing is planned.
    [InlineData("claude-code", true, "absent", false, McpClientStep.Nothing)]
    [InlineData("claude-code", true, "ours-stale", false, McpClientStep.Nothing)]
    [InlineData("claude-code", false, "ours", false, McpClientStep.Nothing)]
    public void EveryStateAndSettingHasOneStep(string client, bool wanted, string state, bool found, McpClientStep step)
    {
        Assert.Equal(step, McpClientReconciler.Plan(client, wanted, state, found, BothOn, null, optionsTaken: false));
    }

    /// <summary>
    /// The approval, planned the same for every app on an entry that is ours (the coordinator's plan of a pass,
    /// 2026-12-21): no line and nobody used the switch, a write with no option; anything but approve and the
    /// switch on, approve; approve and the switch off, unset; a word RegisterAI does not give, nothing. A
    /// RegisterAI without the options - 0.3.0 - is never asked.
    /// </summary>
    [Theory]
    [InlineData("codex", null, "none", true, McpClientStep.UpdateSettings)]
    [InlineData("claude-code", null, "none", true, McpClientStep.UpdateSettings)]
    [InlineData("codex", null, "none", false, McpClientStep.Nothing)]
    [InlineData("codex", null, "prompt", true, McpClientStep.Nothing)]
    [InlineData("codex", null, "approve", true, McpClientStep.Nothing)]
    [InlineData("codex", true, "prompt", true, McpClientStep.UpdateSettings)]
    [InlineData("claude-code", true, "none", true, McpClientStep.UpdateSettings)]
    [InlineData("codex", true, "approve", true, McpClientStep.Nothing)]
    [InlineData("codex", false, "approve", true, McpClientStep.UpdateSettings)]
    [InlineData("claude-code", false, "approve", true, McpClientStep.UpdateSettings)]
    [InlineData("codex", false, "prompt", true, McpClientStep.Nothing)]
    [InlineData("codex", false, "none", true, McpClientStep.Nothing)]
    // RegisterAI 0.4.0 gives Claude Code's member as null: nothing to do there.
    [InlineData("claude-code", true, null, true, McpClientStep.Nothing)]
    [InlineData("claude-code", false, null, true, McpClientStep.Nothing)]
    public void TheApprovalIsPlannedTheSameForEveryApp(string client, bool? toolsWithoutAsking, string? word, bool taken, McpClientStep step)
    {
        var settings = new McpClientSettings(true, true, toolsWithoutAsking, null, null);
        var entry = new RegisterAiEntry("ours", Docs.Server, Docs.Server, word);

        Assert.Equal(step, McpClientReconciler.Plan(client, true, "ours", true, settings, entry, taken));
        Assert.Equal(McpClientStep.Unregister, McpClientReconciler.Plan(client, false, "ours", true, settings, entry, taken));
    }

    // ===== The reconcile =====

    [Fact]
    public void AFreshInstallReadsBothApps_ThenRegistersEach_AndForgetsTheReading()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent")),
            (verb, client) => Docs.Change(verb, "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server), client: client));
        var store = new MemoryStore();
        var recorded = new List<(string Client, McpClientPassReport Report)>();
        var claim = new Claim();

        McpClientReconcileResult result = Reconcile(McpClientPass.Install, install.Dir, tool, BothOn, store: store, recorded: recorded, claim: claim);

        Assert.Equal(3, tool.Calls.Count);
        Assert.Equal(McpClientRegistrar.StatusArguments(install.Dir), tool.Calls[0]);
        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.ClaudeCode, install.Dir), tool.Calls[1]);
        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.Codex, install.Dir), tool.Calls[2]);
        Assert.Equal(2, result.Writes);
        Assert.All(result.Reports.Values, r => Assert.Equal(McpClientOutcome.Registered, r.Outcome));
        Assert.All(result.Reports.Values, r => Assert.Equal(McpClientPass.Install, r.Pass));
        Assert.Equal(new[] { "claude-code", "codex" }, recorded.Select(r => r.Client));
        Assert.Equal(1, store.Forgotten);
        Assert.Equal((1, 1), (claim.Taken, claim.Released));
    }

    [Fact]
    public void AMachineAsTheSettingsSayCostsOneReadAndNoWrite_AndKeepsThatReading()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("ours", "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe"), Docs.Entry("ours", install.Server)));
        var store = new MemoryStore();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, BothOn, store: store);

        Assert.Single(tool.Calls);
        Assert.Equal(0, result.Writes);
        Assert.All(result.Reports.Values, r => Assert.Equal(McpClientOutcome.AlreadyRegistered, r.Outcome));
        Assert.Contains("nothing was written", result.Reports[McpClients.ClaudeCode].Detail, StringComparison.Ordinal);
        Assert.Same(result.Reading, store.Saved);
        Assert.Equal(0, store.Forgotten);
    }

    [Fact]
    public void AnAppTurnedOffLosesItsEntry_AndTheOtherIsLeftAlone()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("ours", install.Server), Docs.Entry("ours", install.Server)),
            (verb, client) => Docs.Change(verb, "removed", Docs.Entry("ours", install.Server), Docs.Entry("absent"), client: client));

        McpClientReconcileResult result = Reconcile(McpClientPass.Settings, install.Dir, tool, new McpClientSettings(true, false, null, null, null));

        Assert.Equal(2, tool.Calls.Count);
        Assert.Equal(McpClientRegistrar.UnregisterArguments(McpClients.Codex, install.Dir), tool.Calls[1]);
        Assert.Equal(McpClientOutcome.Unregistered, result.Reports[McpClients.Codex].Outcome);
        Assert.Contains("It stays out while OutlookAI Settings say so.", result.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.AlreadyRegistered, result.Reports[McpClients.ClaudeCode].Outcome);
    }

    /// <summary>The uninstaller keeps every app out, and removing needs neither the server nor its runtime.</summary>
    [Fact]
    public void TheUninstallerRemovesBothEntriesOfOurs_WithoutTheServerOrItsRuntime()
    {
        const string gone = @"C:\Users\<user>\nowhere";
        var tool = Tool(Docs.Status(Docs.Entry("ours", Docs.Server), Docs.Entry("absent")),
            (verb, client) => Docs.Change(verb, "removed", Docs.Entry("ours", Docs.Server), Docs.Entry("absent"), client: client));

        McpClientReconcileResult result = Reconcile(McpClientPass.Uninstall, gone, tool, McpClientSettings.NoneWanted, runtime: false);

        Assert.Equal(2, tool.Calls.Count);
        Assert.Equal(McpClientRegistrar.UnregisterArguments(McpClients.ClaudeCode, gone), tool.Calls[1]);
        Assert.Equal(McpClientOutcome.Unregistered, result.Reports[McpClients.ClaudeCode].Outcome);
        Assert.Equal(McpClientOutcome.NothingToUnregister, result.Reports[McpClients.Codex].Outcome);
        Assert.Contains("no OutlookAI entry to remove", result.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void WithoutTheServerOrItsRuntime_NothingIsRegistered()
    {
        var tool = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent")));
        McpClientReconcileResult noServer = Reconcile(McpClientPass.Install, @"C:\Users\<user>\nowhere", tool, BothOn);
        Assert.Single(tool.Calls);
        Assert.All(noServer.Reports.Values, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Outcome));
        Assert.Contains("The mail server is not installed", noServer.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);

        using var install = new InstalledServer();
        var tool2 = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent")));
        McpClientReconcileResult noRuntime = Reconcile(McpClientPass.Update, install.Dir, tool2, BothOn, runtime: false);
        Assert.Single(tool2.Calls);
        Assert.All(noRuntime.Reports.Values, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Outcome));
        Assert.Contains(".NET 11 runtime", noRuntime.Reports[McpClients.ClaudeCode].Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void WithoutRegisterAi_OrWithoutAnInstall_NothingIsRun()
    {
        var missing = new FakeRegisterAi(_ => throw new InvalidOperationException("must not run")) { Exists = false };
        McpClientReconcileResult noTool = Reconcile(McpClientPass.Launch, Docs.InstallDir, missing, BothOn);
        Assert.Empty(missing.Calls);
        Assert.All(noTool.Reports.Values, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Outcome));
        Assert.Contains("RegisterAI is not installed at", noTool.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);

        var unused = new FakeRegisterAi(_ => throw new InvalidOperationException("must not run"));
        McpClientReconcileResult noInstall = Reconcile(McpClientPass.Launch, null, unused, BothOn);
        Assert.Empty(unused.Calls);
        Assert.All(noInstall.Reports.Values, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Outcome));
        Assert.Contains("No installed OutlookAI was found", noInstall.Reports[McpClients.ClaudeCode].Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void ARegisterAiThatGaveNoAnswerChangesNothing_AndIsNeverNothingRegistered()
    {
        var tool = new FakeRegisterAi(new RegisterAiRun(null, "", "", true, null));
        var store = new MemoryStore();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, Docs.InstallDir, tool, BothOn, store: store);

        Assert.Single(tool.Calls);
        Assert.False(result.Reading.Answered);
        Assert.All(result.Reports.Values, r => Assert.Equal(McpClientOutcome.Failed, r.Outcome));
        Assert.All(result.Reports.Values, r => Assert.Contains("Nothing was changed", r.Detail, StringComparison.Ordinal));
        Assert.Same(result.Reading, store.Saved);
    }

    /// <summary>Another process holds the claim past the wait: this one runs nothing, and says the next start tries again.</summary>
    [Fact]
    public void WhileAnotherReconcileRunsPastTheWait_NothingIsRun()
    {
        var unused = new FakeRegisterAi(_ => throw new InvalidOperationException("must not run"));
        var recorded = new List<(string Client, McpClientPassReport Report)>();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, Docs.InstallDir, unused, BothOn, recorded: recorded, claimTaken: false);

        Assert.Empty(unused.Calls);
        Assert.All(result.Reports.Values, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Outcome));
        Assert.Contains("The next Outlook start tries again", result.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);
        Assert.Equal(2, recorded.Count);
    }

    [Fact]
    public void AnAppThatIsNotThereIsNotWrittenTo_AndThatIsWhatWasAskedFor()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("unknown"), claudeFound: false, codexFound: false));

        McpClientReconcileResult result = Reconcile(McpClientPass.Install, install.Dir, tool, BothOn);

        Assert.Single(tool.Calls);
        Assert.All(result.Reports.Values, r => Assert.Equal(McpClientOutcome.ClientNotFound, r.Outcome));
        Assert.All(result.Reports.Values, r => Assert.True(r.IsWhatWasAskedFor));
    }

    [Fact]
    public void AnEntryOfOursTheSettingsKeepOut_WithNoCommandLineToRemoveIt_IsAFailureWithTheLineToRunByHand()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("ours", install.Server), Docs.Entry("ours", install.Server), claudeFound: false));

        McpClientReconcileResult result = Reconcile(McpClientPass.Settings, install.Dir, tool, new McpClientSettings(false, true, null, null, null));

        Assert.Single(tool.Calls);

        McpClientPassReport claude = result.Reports[McpClients.ClaudeCode];
        Assert.Equal(McpClientOutcome.Failed, claude.Outcome);
        Assert.Contains("claude mcp remove outlookai --scope user", claude.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEntryOutlookAIDidNotWriteOrCouldNotRead_IsNeverWritten()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("foreign", @"C:\Tools\outlookai-wrapper.exe"), Docs.Entry("unreadable")));

        McpClientReconcileResult wanted = Reconcile(McpClientPass.Launch, install.Dir, tool, BothOn);
        McpClientReconcileResult kept = Reconcile(McpClientPass.Settings, install.Dir, tool, McpClientSettings.NoneWanted);

        Assert.Equal(2, tool.Calls.Count);
        Assert.Equal(McpClientOutcome.Refused, wanted.Reports[McpClients.ClaudeCode].Outcome);
        Assert.Contains("never adopts, overwrites or removes", wanted.Reports[McpClients.ClaudeCode].Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Refused, wanted.Reports[McpClients.Codex].Outcome);
        Assert.Equal(McpClientOutcome.NothingToUnregister, kept.Reports[McpClients.ClaudeCode].Outcome);
        Assert.Contains("is not OutlookAI's and was left as it is", kept.Reports[McpClients.ClaudeCode].Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Refused, kept.Reports[McpClients.Codex].Outcome);
    }

    [Fact]
    public void AWriteThatThrowsIsReportedForThatApp_AndTheOtherAppStillGetsItsTurn()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent")),
            (verb, client) => client == McpClients.ClaudeCode
                ? throw new IOException("the pipe broke")
                : Docs.Change(verb, "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server), client: client));

        McpClientReconcileResult result = Reconcile(McpClientPass.Install, install.Dir, tool, BothOn);

        Assert.Equal(McpClientOutcome.Failed, result.Reports[McpClients.ClaudeCode].Outcome);
        Assert.Contains("the pipe broke", result.Reports[McpClients.ClaudeCode].Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Registered, result.Reports[McpClients.Codex].Outcome);
    }

    // ===== What OutlookAI asks for beside the command: RegisterAI 0.4.0 =====

    private static readonly McpClientSettings Nobody = McpClientSettingsStore.From(null, null, null, null);

    private static readonly McpClientSettings TurnedOn = McpClientSettingsStore.From(null, null, null, 1);

    private static readonly McpClientSettings TurnedOff = McpClientSettingsStore.From(null, null, null, 0);

    private static bool CarriesAnOption(IReadOnlyList<string> call) =>
        call.Contains(RegisterAiOptions.ToolApprovalOption) || call.Any(a => a.StartsWith("--codex-", StringComparison.Ordinal));

    private static List<string> OptionsOf(IReadOnlyList<string> call)
    {
        int timeout = call.ToList().IndexOf("--timeout");
        int separator = call.ToList().IndexOf("--");
        return call.Skip(timeout + 2).Take(separator - timeout - 2).ToList();
    }

    [Fact]
    public void RegisterAi030IsNeverGivenAnOption_WhateverTheSwitchSays_AndLeavesTheEntryAsItWas()
    {
        using var install = new InstalledServer();
        foreach (McpClientSettings settings in new[] { Nobody, TurnedOn, TurnedOff })
        {
            var sim = new SimulatedRegisterAi("0.3.0");
            sim.Ours(McpClients.Codex, "prompt", 30, 300);

            McpClientReconcileResult result = Reconcile(McpClientPass.Install, install.Dir, sim, settings);

            Assert.DoesNotContain(sim.Calls, CarriesAnOption);
            Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.ClaudeCode, install.Dir), Assert.Single(sim.Writes));
            Assert.Equal(McpClientOutcome.Registered, result.Reports[McpClients.ClaudeCode].Outcome);
            Assert.Equal(McpClientOutcome.AlreadyRegistered, result.Reports[McpClients.Codex].Outcome);
            Assert.Equal(("prompt", 30.0, 300.0), (sim.Codex.Line, sim.Codex.StartupTimeout!.Value, sim.Codex.ToolTimeout!.Value));
        }
    }

    /// <summary>
    /// A fresh install while nobody used the switch: Codex's register carries the two timeouts and nothing of
    /// the approval, which RegisterAI writes itself where there is no line; Claude Code's carries nothing. The
    /// next Outlook start reads, and writes nothing.
    /// </summary>
    [Fact]
    public void AFreshEntryIsGivenTheTimeoutsAlone_AndRegisterAiApprovesItByItself()
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi();
        var store = new MemoryStore();

        McpClientReconcileResult first = Reconcile(McpClientPass.Install, install.Dir, sim, Nobody, store: store);

        Assert.Equal(new[] { McpClientRegistrar.RegisterArguments(McpClients.ClaudeCode, install.Dir, Array.Empty<string>()), McpClientRegistrar.RegisterArguments(McpClients.Codex, install.Dir, new[] { "--codex-startup-timeout", "60", "--codex-tool-timeout", "700" }) },
            sim.Writes);
        Assert.All(first.Reports.Values, r => Assert.Equal(McpClientOutcome.Registered, r.Outcome));
        Assert.Equal(("approve", 60.0, 700.0), (sim.Codex.Line, sim.Codex.StartupTimeout!.Value, sim.Codex.ToolTimeout!.Value));
        Assert.Null(sim.Claude.Line);

        McpClientReconcileResult second = Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody, store: store);

        Assert.Equal(0, second.Writes);
        Assert.Equal(2, sim.Writes.Count);
    }

    /// <summary>
    /// While a person chose, the word goes on every register of every app - Claude Code's too, which RegisterAI
    /// 0.4.0 takes and sets nothing for - so a switch that is off is never undone by RegisterAI's default.
    /// </summary>
    [Theory]
    [InlineData(true, "approve", "approve")]
    [InlineData(false, "unset", null)]
    public void WhileAPersonChoseTheWordGoesOnEveryRegisterOfEveryApp(bool on, string word, string? line)
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi();
        McpClientSettings settings = on ? TurnedOn : TurnedOff;

        Reconcile(McpClientPass.Install, install.Dir, sim, settings);

        Assert.Equal(2, sim.Writes.Count);
        Assert.All(sim.Writes, call => Assert.Equal(new[] { RegisterAiOptions.ToolApprovalOption, word }, OptionsOf(call).Take(2)));
        Assert.Equal(line, sim.Codex.Line);
        Assert.Null(sim.Claude.Line);

        McpClientReconcileResult next = Reconcile(McpClientPass.Launch, install.Dir, sim, settings);
        Assert.Equal(0, next.Writes);
    }

    /// <summary>The plan of a pass, for each start an entry of ours can be in and each state of the switch.</summary>
    [Theory]
    // No line: nobody chose - a register with no option, and RegisterAI approves; on - approve; off - nothing to do.
    [InlineData(null, null, "", "approve")]
    [InlineData(null, true, "approve", "approve")]
    [InlineData(null, false, null, null)]
    // approve: nothing to do, unless the switch is off.
    [InlineData("approve", null, null, "approve")]
    [InlineData("approve", true, null, "approve")]
    [InlineData("approve", false, "unset", null)]
    // A line a person wrote that asks: it stays while nobody chose and while the switch is off; on approves over it.
    [InlineData("prompt", null, null, "prompt")]
    [InlineData("prompt", true, "approve", "approve")]
    [InlineData("prompt", false, null, "prompt")]
    [InlineData("writes", null, null, "writes")]
    [InlineData("writes", true, "approve", "approve")]
    [InlineData("auto", false, null, "auto")]
    public void AnEntryOfOursIsBroughtToTheSwitch_AndALinePersonsWroteStaysWhereTheSwitchAllows(string? start, bool? toolsWithoutAsking, string? word, string? end)
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi();
        sim.Ours(McpClients.Codex, start, 60, 700);
        var settings = McpClientSettingsStore.From(null, null, null, toolsWithoutAsking.HasValue ? (toolsWithoutAsking.Value ? 1 : 0) : null);

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, sim, settings);

        if (word == null)
        {
            Assert.DoesNotContain(sim.Writes, c => c.Contains(McpClients.Codex));
            Assert.Equal(McpClientOutcome.AlreadyRegistered, result.Reports[McpClients.Codex].Outcome);
        }
        else
        {
            IReadOnlyList<string> call = Assert.Single(sim.Writes, c => c.Contains(McpClients.Codex));
            Assert.Equal(word.Length == 0 ? new List<string>() : new List<string> { RegisterAiOptions.ToolApprovalOption, word }, OptionsOf(call));
            Assert.Equal(McpClientOutcome.SettingsUpdated, result.Reports[McpClients.Codex].Outcome);
        }

        Assert.Equal(end, sim.Codex.Line);
        Assert.Equal(0, Reconcile(McpClientPass.Launch, install.Dir, sim, settings).Writes);
    }

    /// <summary>With the switch off, unset rides along on a register made for a timeout, and on one that writes the entry again.</summary>
    [Fact]
    public void WhileTheSwitchIsOff_UnsetRidesAlongOnEveryRegister_SoTheLineStaysOut()
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi();
        sim.Ours(McpClients.ClaudeCode);
        sim.Ours(McpClients.Codex, null, 60, 300);

        Reconcile(McpClientPass.Launch, install.Dir, sim, TurnedOff);
        Assert.Equal(new[] { "--tool-approval", "unset", "--codex-tool-timeout", "700" }, OptionsOf(Assert.Single(sim.Writes)));
        Assert.Null(sim.Codex.Line);

        sim.Codex.State = "ours-stale";
        sim.Codex.Command = @"C:\Users\<user>\AppData\Local\OutlookAI\Old\McpServer\OutlookAI.McpServer.exe";
        McpClientReconcileResult rewrite = Reconcile(McpClientPass.Update, install.Dir, sim, TurnedOff);
        Assert.Equal("replaced", rewrite.Reports[McpClients.Codex].Action);
        Assert.Equal(new[] { "--tool-approval", "unset" }, OptionsOf(sim.Writes[^1]));
        Assert.Null(sim.Codex.Line);
        Assert.Equal((60.0, 700.0), (sim.Codex.StartupTimeout!.Value, sim.Codex.ToolTimeout!.Value));
    }

    /// <summary>
    /// A setting that does not take - here a configuration the app cannot write - is remembered with what the
    /// outcome hangs on, and an Outlook start does not ask again until RegisterAI, the app or the request
    /// changed; an install, an update and a check in OutlookAI Settings ask each time.
    /// </summary>
    [Fact]
    public void ASettingThatDidNotTakeIsNotAskedForAgainAtAnOutlookStart_UntilSomethingChanged()
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi();
        sim.Ours(McpClients.ClaudeCode);
        sim.Ours(McpClients.Codex, null, 60, 700).SettingsTake = false;
        var store = new MemoryStore();

        McpClientReconcileResult first = Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody, store: store);
        Assert.Equal(1, first.Writes);
        Assert.Contains(RegisterAiOptions.SettingsNotSetAdvice, first.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);
        Assert.NotNull(store.ReadNotTaken(McpClients.Codex));
        Assert.Null(store.ReadNotTaken(McpClients.ClaudeCode));

        McpClientReconcileResult launch = Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody, store: store);
        Assert.Equal(0, launch.Writes);
        Assert.Contains("did not take last time", launch.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);
        Assert.Contains("Check again in OutlookAI Settings asks once more", launch.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);

        foreach (McpClientPass pass in new[] { McpClientPass.Settings, McpClientPass.Update, McpClientPass.Install })
            Assert.Equal(1, Reconcile(pass, install.Dir, sim, Nobody, store: store).Writes);

        // A RegisterAI of another version may take it: an Outlook start asks once more.
        sim.Version = "0.4.1";
        Assert.Equal(1, Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody, store: store).Writes);
        Assert.Equal(0, Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody, store: store).Writes);

        // What is asked changed: once more too.
        Assert.Equal(1, Reconcile(McpClientPass.Launch, install.Dir, sim, TurnedOn, store: store).Writes);

        // Once it takes, nothing is remembered and nothing is asked.
        sim.Codex.SettingsTake = true;
        Assert.Equal(1, Reconcile(McpClientPass.Settings, install.Dir, sim, Nobody, store: store).Writes);
        Assert.Null(store.ReadNotTaken(McpClients.Codex));
        Assert.Equal("approve", sim.Codex.Line);
        Assert.Equal(0, Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody, store: store).Writes);
    }

    [Fact]
    public void AnEntryWhoseSettingsCouldNotBeReadIsLeftAlone_AndTheReportSaysSo()
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi();
        sim.Ours(McpClients.Codex).SettingsError = "'codex mcp get outlookai' exited 1";

        foreach (McpClientSettings settings in new[] { Nobody, TurnedOn, TurnedOff })
        {
            McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, sim, settings);

            Assert.DoesNotContain(sim.Writes, c => c.Contains(McpClients.Codex));
            Assert.Equal(McpClientOutcome.AlreadyRegistered, result.Reports[McpClients.Codex].Outcome);
            Assert.Contains("could not be read, so OutlookAI left them as they are", result.Reports[McpClients.Codex].Detail, StringComparison.Ordinal);
        }
    }

    /// <summary>
    /// The question is the same for every app, so a RegisterAI that sets the approval in Claude Code too - the
    /// release after 0.4.0 is meant to - is followed there with no change in OutlookAI.
    /// </summary>
    [Fact]
    public void ALaterRegisterAiThatSetsClaudeCodeToo_IsFollowedThereWithoutAChangeHere()
    {
        using var install = new InstalledServer();
        var sim = new SimulatedRegisterAi("0.5.0") { SetsClaudeCode = true };
        sim.Ours(McpClients.ClaudeCode);
        sim.Ours(McpClients.Codex, "approve", 60, 700);

        Reconcile(McpClientPass.Launch, install.Dir, sim, Nobody);
        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.ClaudeCode, install.Dir, Array.Empty<string>()), Assert.Single(sim.Writes));
        Assert.Equal("approve", sim.Claude.Line);

        Reconcile(McpClientPass.Settings, install.Dir, sim, TurnedOff);
        Assert.Equal(3, sim.Writes.Count);
        Assert.All(sim.Writes.Skip(1), call => Assert.Equal(new[] { "--tool-approval", "unset" }, OptionsOf(call).Take(2)));
        Assert.Null(sim.Claude.Line);
        Assert.Null(sim.Codex.Line);
    }

    /// <summary>
    /// The member tells a RegisterAI that takes the options, whatever its release is numbered - the 0.4.0
    /// candidate of 2026-12-21 names itself 0.3.1-alpha.0.4 - and the build before it, which has Codex's own
    /// options but not the member or <c>--tool-approval</c>, is given none.
    /// </summary>
    [Fact]
    public void TheMemberTellsARegisterAiThatTakesTheOptions_WhateverItsReleaseIsNumbered()
    {
        using var install = new InstalledServer();
        var candidate = new SimulatedRegisterAi("0.3.1-alpha.0.4");

        Reconcile(McpClientPass.Install, install.Dir, candidate, TurnedOff);
        Assert.All(candidate.Writes, call => Assert.Contains(RegisterAiOptions.ToolApprovalOption, call));

        var before = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent"), version: "0.3.1-alpha.0.2", members: RegisterAiMembers.CodexOnly),
            (verb, client) => Docs.Change(verb, "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server), client: client, version: "0.3.1-alpha.0.2", members: RegisterAiMembers.CodexOnly));
        Reconcile(McpClientPass.Install, install.Dir, before, TurnedOff);
        Assert.Equal(3, before.Calls.Count);
        Assert.DoesNotContain(before.Calls, CarriesAnOption);
    }

    /// <summary>
    /// The simulation answers as RegisterAI 0.4.0's candidate 42367f5 did on the build VM on 2026-12-21 (run
    /// 20261221-082024-ra-candidate3-7837ff8c588a, codex 0.179.0-alpha.5.1 and 0.178.0-alpha.5, claude 2.1.353):
    /// each row is one register there, from the entry it found and the options it was given to the action and
    /// the approval word it reported after. The tests above lean on the simulation, so it is held to the real one.
    /// </summary>
    [Theory]
    [InlineData("codex", "absent", null, "", "added", "approve")]
    [InlineData("codex", "ours", "approve", "", "none", "approve")]
    [InlineData("codex", "ours", "prompt", "", "none", "prompt")]
    [InlineData("codex", "ours", null, "", "updated", "approve")]
    [InlineData("codex", "absent", null, "--tool-approval unset", "added", "none")]
    [InlineData("codex", "ours", "approve", "--tool-approval unset", "updated", "none")]
    [InlineData("codex", "ours", null, "--tool-approval unset", "none", "none")]
    [InlineData("codex", "ours", "prompt", "--tool-approval unset", "none", "prompt")]
    [InlineData("codex", "ours", "writes", "--tool-approval unset", "none", "writes")]
    [InlineData("codex", "ours", "writes", "", "none", "writes")]
    [InlineData("codex", "ours", "auto", "--tool-approval unset", "none", "auto")]
    [InlineData("codex", "ours", "auto", "", "none", "auto")]
    [InlineData("codex", "ours", "prompt", "--tool-approval approve", "updated", "approve")]
    [InlineData("codex", "absent", null, "--tool-approval approve --codex-tool-approval prompt", "added", "prompt")]
    [InlineData("codex", "ours", "approve", "--tool-approval approve --codex-tool-approval unset", "updated", "none")]
    [InlineData("codex", "ours", "writes", "--tool-approval unset --codex-tool-approval approve", "updated", "approve")]
    [InlineData("codex", "ours", "writes", "--tool-approval unset --codex-tool-approval unset", "updated", "none")]
    [InlineData("codex", "ours-stale", "prompt", "", "replaced", "prompt")]
    [InlineData("codex", "ours-stale", null, "", "replaced", "approve")]
    [InlineData("claude-code", "absent", null, "--tool-approval approve", "added", null)]
    [InlineData("claude-code", "absent", null, "--tool-approval unset", "added", null)]
    [InlineData("claude-code", "ours", null, "--tool-approval approve", "none", null)]
    public void TheSimulationAnswersAsRegisterAi040sCandidateDidOnTheBuildVm(string client, string state, string? line, string options, string action, string? after)
    {
        var sim = new SimulatedRegisterAi();
        SimulatedRegisterAi.App app = sim.Apps[client];
        app.State = state;
        app.Command = state == "absent" ? null : Docs.Server;
        app.Line = line;
        List<string> arguments = McpClientRegistrar.RegisterArguments(client, Docs.InstallDir, options.Split(' ', StringSplitOptions.RemoveEmptyEntries));

        RegisterAiRun run = sim.Run(arguments, TimeSpan.FromSeconds(30));

        Assert.Equal(0, run.ExitCode);
        Assert.True(RegisterAiDocument.TryRead(run, out RegisterAiDocument? document, out string problem), problem);
        RegisterAiResult result = document!.For(client)!;
        Assert.Equal(action, result.Action);
        Assert.Equal(after, result.After.ToolApproval);
        string[] advice = action == "none" ? Array.Empty<string>() : new[] { client == McpClients.Codex ? "codex-new-thread" : "claude-restart-session" };
        Assert.Equal(advice, result.Advice.Select(a => a.Code));
    }

    /// <summary>
    /// What each reconcile leaves is what the next reads, and then plans nothing - for every start each app can
    /// be in, every state of the switch, RegisterAI 0.3.0 and 0.4.0 and a later one that sets Claude Code's
    /// approval too, and a Codex whose settings do not take: a machine as the settings say costs one status
    /// read at every Outlook start, and never a write. Where RegisterAI sets the approval, the entry ends as the
    /// switch says; an entry that is not OutlookAI's is never written.
    /// </summary>
    [Fact]
    public void ASecondReconcileRightAfterTheFirstWritesNothing_AndEveryEntryEndsAsTheSettingsSay()
    {
        using var install = new InstalledServer();
        var starts = new (string State, string? Line, double? Startup, double? Tool)[]
        {
            ("absent", null, null, null),
            ("ours", null, 60, 700),
            ("ours", "approve", 30, 300),
            ("ours", "prompt", 120, 1200),
            ("ours-stale", "prompt", 60, 700),
            ("ours-stale", null, null, null),
            ("foreign", null, null, null),
        };
        int cases = 0;
        foreach (string version in new[] { "0.3.0", "0.4.0", "0.5.0" })
        foreach (var start in starts)
        foreach (bool? chosen in new bool?[] { null, true, false })
        foreach (bool take in new[] { true, false })
        foreach (bool codexWanted in new[] { true, false })
        {
            var sim = new SimulatedRegisterAi(version) { SetsClaudeCode = version == "0.5.0" };
            foreach (SimulatedRegisterAi.App app in sim.Apps.Values)
            {
                app.State = start.State;
                app.Command = start.State == "absent" ? null : Docs.Server;
                app.Line = start.Line;
                app.StartupTimeout = start.Startup;
                app.ToolTimeout = start.Tool;
                app.SettingsTake = take;
            }

            var settings = new McpClientSettings(true, codexWanted, chosen, 60, 700);
            var store = new MemoryStore();
            string label = version + ", " + start + ", switch " + (chosen?.ToString() ?? "never used") + ", take " + take + ", codex wanted " + codexWanted;

            McpClientReconcileResult first = Reconcile(McpClientPass.Install, install.Dir, sim, settings, store: store);
            int written = sim.Writes.Count;
            McpClientReconcileResult second = Reconcile(McpClientPass.Launch, install.Dir, sim, settings, store: store);

            Assert.True(second.Writes == 0 && sim.Writes.Count == written, label + ": the second reconcile wrote " + string.Join(" / ", sim.Writes.Skip(written).Select(c => string.Join(" ", c))));
            Assert.All(first.Reports.Values, r => Assert.NotEqual(McpClientOutcome.Failed, r.Outcome));
            if (version == "0.3.0")
                Assert.DoesNotContain(sim.Calls, CarriesAnOption);
            // The general option decides for every app; Codex's own exact one is never passed.
            Assert.DoesNotContain(sim.Calls, c => c.Contains(SimulatedRegisterAi.CodexToolApprovalOption));

            foreach (string client in McpClients.All)
            {
                SimulatedRegisterAi.App app = sim.Apps[client];
                if (start.State == "foreign")
                {
                    Assert.True(app.State == "foreign", label + ": " + client + " is " + app.State);
                    continue;
                }

                if (!settings.Wants(client))
                {
                    Assert.True(app.State == "absent", label + ": " + client + " is " + app.State);
                    continue;
                }

                Assert.True(app.State == "ours", label + ": " + client + " is " + app.State);
                bool sets = version != "0.3.0" && (client == McpClients.Codex || sim.SetsClaudeCode);
                if (!sets || !take)
                    continue;
                string because = label + ": " + client + "'s line is " + (app.Line ?? "none");
                if (chosen == true)
                    Assert.True(app.Line == "approve", because);
                else if (chosen == false)
                    Assert.True(app.Line != "approve", because);
                else
                    Assert.True(app.Line != null, because);
                if (client == McpClients.Codex)
                    Assert.True(app.StartupTimeout >= 60 && app.ToolTimeout >= 700, label + ": codex's timeouts are " + app.StartupTimeout + " and " + app.ToolTimeout);
            }

            cases++;
        }

        Assert.Equal(3 * 7 * 3 * 2 * 2, cases);
    }
}
