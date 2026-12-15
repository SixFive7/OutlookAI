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

    private static readonly McpClientSettings ApproveCodex = new McpClientSettings(true, true, "approve", null, null);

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
        Assert.Equal(step, McpClientReconciler.Plan(client, wanted, state, found, BothOn, null, codexOptionsTaken: false));
    }

    [Theory]
    // An approval line is set, RegisterAI reads and takes it, and the entry's line differs: the settings alone are written.
    [InlineData("codex", null, true, McpClientStep.UpdateSettings)]
    [InlineData("codex", "prompt", true, McpClientStep.UpdateSettings)]
    // As set already: nothing.
    [InlineData("codex", "approve", true, McpClientStep.Nothing)]
    // A RegisterAI without the options - 0.3.0 - is never asked to set them.
    [InlineData("codex", null, false, McpClientStep.Nothing)]
    // Claude Code has no such line.
    [InlineData("claude-code", null, true, McpClientStep.Nothing)]
    public void CodexsApprovalLineIsWrittenOnlyByARegisterAiThatTakesIt_AndOnlyWhereItDiffers(string client, string? observed, bool taken, McpClientStep step)
    {
        Assert.Equal(step, McpClientReconciler.Plan(client, true, "ours", true, ApproveCodex, new RegisterAiCodexSettings(observed, null, null, null), taken));
    }

    /// <summary>
    /// What each write leaves is what the next reconcile reads, and then plans nothing: a machine as the
    /// settings say costs one status read at every Outlook start, and never a write.
    /// </summary>
    [Fact]
    public void ASecondReconcileRightAfterTheFirstWritesNothing()
    {
        foreach (string client in McpClients.All)
        foreach (bool wanted in new[] { true, false })
        foreach (string state in new[] { "absent", "ours", "ours-stale", "foreign", "unreadable", "unknown" })
        foreach (bool found in new[] { true, false })
        foreach (McpClientSettings settings in new[] { BothOn, ApproveCodex })
        foreach (bool taken in new[] { true, false })
        {
            var observed = new RegisterAiCodexSettings(null, null, null, null);
            McpClientStep first = McpClientReconciler.Plan(client, wanted, state, found, settings, observed, taken);
            string after = first == McpClientStep.Register || first == McpClientStep.UpdateSettings ? "ours"
                : first == McpClientStep.Unregister ? "absent"
                : state;
            RegisterAiCodexSettings afterCodex = first == McpClientStep.Nothing ? observed : new RegisterAiCodexSettings(settings.CodexToolApproval, null, null, null);

            McpClientStep second = McpClientReconciler.Plan(client, wanted, after, found, settings, afterCodex, taken);

            Assert.True(second == McpClientStep.Nothing,
                client + ", wanted " + wanted + ", " + state + ", found " + found + ", approval " + (settings.CodexToolApproval ?? "-") + ", taken " + taken
                + ": first " + first + ", then " + second);
        }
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

    // ===== Codex's approval line: the 0.4.0 seam =====

    [Fact]
    public void RegisterAi030IsNeverGivenCodexsOptions_EvenWithTheLineSet()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("ours", install.Server), Docs.Entry("absent")),
            (verb, client) => Docs.Change(verb, "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server), client: client));

        Reconcile(McpClientPass.Launch, install.Dir, tool, ApproveCodex);

        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.Codex, install.Dir), tool.Calls[1]);
        Assert.DoesNotContain(RegisterAiCodexOptions.ToolApprovalOption, tool.Calls[1]);
    }

    [Fact]
    public void ARegisterAiThatTakesThemGetsTheLine_AndAnEntryOfOursHasItsSettingsAloneWritten()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("ours", install.Server), Docs.Entry("ours", install.Server, Docs.CodexKeys(null)), version: "0.4.0"),
            (verb, client) => Docs.Change(verb, "updated", Docs.Entry("ours", install.Server, Docs.CodexKeys(null)), Docs.Entry("ours", install.Server, Docs.CodexKeys("approve")), client: client, version: "0.4.0"));

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, ApproveCodex);

        Assert.Equal(2, tool.Calls.Count);
        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.Codex, install.Dir, new[] { RegisterAiCodexOptions.ToolApprovalOption, "approve" }), tool.Calls[1]);
        Assert.Equal(McpClientOutcome.SettingsUpdated, result.Reports[McpClients.Codex].Outcome);
        Assert.Equal(McpClientOutcome.AlreadyRegistered, result.Reports[McpClients.ClaudeCode].Outcome);
    }

    [Fact]
    public void ARegisterAiThatWritesTheCodexMemberIsGivenTheLine_WhateverItsReleaseIsNumbered()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("ours", install.Server), Docs.Entry("absent"), version: "0.3.1", codexMembers: true),
            (verb, client) => Docs.Change(verb, "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server, Docs.CodexKeys("approve")), client: client, version: "0.3.1"));

        Reconcile(McpClientPass.Launch, install.Dir, tool, ApproveCodex);

        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.Codex, install.Dir, new[] { RegisterAiCodexOptions.ToolApprovalOption, "approve" }), tool.Calls[1]);
    }

    [Fact]
    public void ALeftAloneLinePassesNoOption_SoAHandWrittenApproveStays()
    {
        using var install = new InstalledServer();
        var tool = Tool(Docs.Status(Docs.Entry("absent"), Docs.Entry("ours", install.Server, Docs.CodexKeys("approve", 60, 300)), version: "0.4.0"),
            (verb, client) => Docs.Change(verb, "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server), client: client, version: "0.4.0"));

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, BothOn);

        Assert.Equal(2, tool.Calls.Count);
        Assert.Equal(McpClientRegistrar.RegisterArguments(McpClients.ClaudeCode, install.Dir), tool.Calls[1]);
        Assert.Equal(McpClientOutcome.AlreadyRegistered, result.Reports[McpClients.Codex].Outcome);
    }
}
