// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.RuntimeSetup;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one pass that keeps OutlookAI registered in the AI apps: setup's helper, the add-in at every Outlook start and
/// OutlookAI Settings run it. By default it registers in every app that RegisterAI knows, and names none. Only an app
/// that a person switched off is named. RegisterAI is played by <see cref="SimulatedRegisterAi"/>, which keeps to its
/// contract, so no app and no configuration is touched.
/// </summary>
public sealed class McpClientReconcilerTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 26, 10, 0, 0, DateTimeKind.Utc);

    private static readonly McpClientSettings Defaults = new McpClientSettings();

    private static McpClientSettings Off(params string[] apps) => new McpClientSettings(apps);

    /// <summary>The switches as the window and the passes keep them: what is off, and which removal is still owed.</summary>
    private sealed class Switches
    {
        public HashSet<string> Off { get; } = new();

        public HashSet<string> Owed { get; } = new();

        public bool? ToolsWithoutAsking { get; set; }

        public McpClientSettings Read() => new McpClientSettings(Off.OrderBy(id => id, StringComparer.Ordinal), ToolsWithoutAsking, Owed);

        /// <summary>What <see cref="McpClientSettingsStore.WriteWanted"/> stores for a person's click.</summary>
        public Switches Switch(string client, bool on)
        {
            if (on)
            {
                Off.Remove(client);
            }
            else
            {
                Off.Add(client);
                Owed.Add(client);
            }

            return this;
        }

        public void Remember(string client, bool owed) => _ = owed ? Owed.Add(client) : Owed.Remove(client);
    }

    /// <summary>An install folder with the server in it, as setup leaves one.</summary>
    private sealed class Install : IDisposable
    {
        public Install()
        {
            Dir = Path.Combine(Path.GetTempPath(), "outlookai-reconciler-" + Guid.NewGuid().ToString("N"));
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

    /// <summary>What OutlookAI keeps between passes, in memory, with the order in which a pass writes it.</summary>
    private sealed class MemoryStore : IMcpClientStore
    {
        public Func<McpClientSettings> Settings { get; set; } = () => Defaults;

        public Action<string, bool> Owed { get; set; } = (_, _) => { };

        public McpClientStatusReading? Saved { get; private set; }

        public int Forgotten { get; private set; }

        /// <summary>
        /// How often a pass said that the copy of Claude Code's configuration that 3.1.0.325 left may go.
        /// </summary>
        public int OldCopyDropped { get; private set; }

        public List<McpClientReconcileResult> Recorded { get; } = new();

        /// <summary>What was written, and "released" where the claim went back.</summary>
        public List<string> Order { get; } = new();

        public McpClientSettings ReadToActOn() => Settings();

        public void WriteRemovalOwed(string client, bool owed) => Owed(client, owed);

        public void Record(McpClientReconcileResult result)
        {
            Recorded.Add(result);
            Order.Add("record");
        }

        public void DropOldClaudeCopy() => OldCopyDropped++;

        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc)
        {
            reading = Saved!;
            readUtc = Now;
            return Saved != null;
        }

        public void Write(McpClientStatusReading reading, DateTime readUtc)
        {
            Saved = reading;
            Order.Add("reading");
        }

        public void Forget()
        {
            Saved = null;
            Forgotten++;
            Order.Add("forgotten");
        }

        public IDisposable Claim() => new Held(this);

        private sealed class Held : IDisposable
        {
            private readonly MemoryStore _store;

            public Held(MemoryStore store)
            {
                _store = store;
            }

            public void Dispose() => _store.Order.Add("released");
        }
    }

    private static McpClientReconcileResult Reconcile(
        McpClientPass pass, string? installDir, IRegisterAi tool, McpClientSettings settings,
        bool runtime = true, MemoryStore? store = null, bool claimTaken = true, Switches? switches = null)
    {
        store ??= new MemoryStore();
        store.Settings = switches == null ? () => settings : switches.Read;
        store.Owed = switches == null ? (_, _) => { } : switches.Remember;
        return McpClientReconciler.Reconcile(pass, () => installDir, _ => tool, () => runtime ? null : ServerDotnetRuntime.MissingText(), store,
            wait =>
            {
                Assert.Equal(McpClientReconciler.ClaimWait, wait);
                return claimTaken ? store.Claim() : null;
            }, () => Now);
    }

    private static McpClientReconcileResult Reconcile(McpClientPass pass, Install install, IRegisterAi tool, Switches switches, MemoryStore? store = null)
    {
        return Reconcile(pass, install.Dir, tool, Defaults, store: store, switches: switches);
    }

    private static McpClientPassReport For(McpClientReconcileResult result, string client) => result.Reports.Single(r => r.Client == client);

    /// <summary>The options of a call that names the server, between the install folder and the command.</summary>
    private static IEnumerable<string> Options(IReadOnlyList<string> call) => call.Skip(5).TakeWhile(a => a != "--");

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

        McpClientReconcileResult result = Reconcile(pass, install.Dir, tool, Defaults, store: store);

        Assert.Equal(new[] { "register", "--name", "outlookai", "--owned-root", install.Dir, "--", install.Server }, Assert.Single(tool.Calls));
        Assert.Equal(new[] { "Claude Code", "Codex", "DeepSeek Harness" }, result.Reports.Select(r => r.Name));
        Assert.All(result.Reports, r => Assert.Equal((pass, McpClientOutcome.Registered, "added", install.Server), (r.Pass, r.Outcome, r.Action, r.Command)));
        Assert.All(tool.Apps, app => Assert.Equal((install.Server, app.CanAsk ? "approve" : null), (app.Command, app.Line)));
        Assert.Null(result.Problem);
        Assert.Same(result, Assert.Single(store.Recorded));
        // The answer says what every app holds now, so it is the reading outlook_health and the window show.
        Assert.Same(result.Reading, store.Saved);
        Assert.Equal("ours", store.Saved!.Document!.For("codex")!.After.State);
        // A slower pass that let go first and wrote after would put its older answer over a later pass's.
        Assert.Equal(new[] { "record", "reading", "released" }, store.Order);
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

    // ===== The copy of Claude Code's configuration that OutlookAI 3.1.0.325 left =====

    /// <summary>Written, already there, or there without its approval: Claude Code has the entry, and the old copy may go.</summary>
    [Theory]
    [InlineData(McpClientPass.Install)]
    [InlineData(McpClientPass.Update)]
    [InlineData(McpClientPass.Launch)]
    [InlineData(McpClientPass.Settings)]
    public void OnceClaudeCodeHasTheEntryTheOldCopyGoes(McpClientPass pass)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        MemoryStore written = new(), there = new(), noApproval = new();

        McpClientReconcileResult first = Reconcile(pass, install.Dir, tool, Defaults, store: written);
        McpClientReconcileResult second = Reconcile(pass, install.Dir, tool, Defaults, store: there);
        tool.Claude.Line = null;
        tool.Claude.SettingsFail = "Claude Code wrote the approval and it does not read back.";
        McpClientReconcileResult third = Reconcile(pass, install.Dir, tool, Defaults, store: noApproval);

        Assert.Equal(new[] { McpClientOutcome.Registered, McpClientOutcome.AlreadyRegistered, McpClientOutcome.SettingsNotSet },
            new[] { first, second, third }.Select(r => For(r, "claude-code").Outcome));
        Assert.Equal((1, 1, 1), (written.OldCopyDropped, there.OldCopyDropped, noApproval.OldCopyDropped));
    }

    /// <summary>
    /// While Claude Code has no entry of this install's, the copy stays, also where the other apps got theirs. The next
    /// pass that registers there takes it away.
    /// </summary>
    [Theory]
    [InlineData("switched off")]
    [InlineData("switched off, and its approval stays behind")]
    [InlineData("not on this PC")]
    [InlineData("an entry of somebody else's")]
    [InlineData("a configuration that cannot be read")]
    [InlineData("the write fails")]
    [InlineData("no runtime")]
    [InlineData("no turn")]
    [InlineData("an uninstall")]
    public void WhileClaudeCodeHasNoEntryOfOursTheOldCopyStays(string why)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        var store = new MemoryStore();
        McpClientSettings settings = why.StartsWith("switched off", StringComparison.Ordinal) ? Off("claude-code") : Defaults;
        switch (why)
        {
            case "switched off, and its approval stays behind":
                (tool.Claude.Command, tool.Claude.Line, tool.Claude.SettingsFail) = (install.Server, "approve", "The approval stays.");
                break;
            case "not on this PC":
                tool.Claude.Found = false;
                break;
            case "an entry of somebody else's":
                tool.Claude.Command = @"C:\Tools\outlookai-wrapper.exe";
                break;
            case "a configuration that cannot be read":
                tool.Claude.Unreadable = "It is not JSON.";
                break;
            case "the write fails":
                tool.Claude.WriteFails = "The disk is full.";
                break;
        }

        Reconcile(why == "an uninstall" ? McpClientPass.Uninstall : McpClientPass.Update, install.Dir, tool, settings,
            runtime: why != "no runtime", store: store, claimTaken: why != "no turn");

        Assert.Equal(why is "no runtime" or "no turn" or "an uninstall" ? null : install.Server, tool.Codex.Command);
        Assert.Equal(0, store.OldCopyDropped);
    }

    // ===== An app nobody here has heard of =====

    /// <summary>
    /// A RegisterAI that knows one app more needs no change of OutlookAI's code: OutlookAI registers there, and the
    /// app's name, its error and its advice reach everything that shows them.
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

    // ===== The one place where the switches become arguments =====

    [Fact]
    public void TheSwitchesBecomeArgumentsInOneMethod()
    {
        Assert.Empty(McpClientReconciler.HarnessArguments(Array.Empty<string>()));
        Assert.Equal(new[] { "--except-harness", "codex" }, McpClientReconciler.HarnessArguments(new[] { "codex" }));
        Assert.Equal(new[] { "--except-harness", "codex", "--except-harness", "lumen-9" }, McpClientReconciler.HarnessArguments(new[] { "codex", "lumen-9" }));
    }

    /// <summary>
    /// And nowhere else, so that no other code decides where OutlookAI registers: each option stands in one constant
    /// that is used once, and the pass asks for the switches' arguments once.
    /// </summary>
    [Fact]
    public void NoOtherCodeTurnsASwitchIntoAnArgument()
    {
        string root = RepoPaths.RepoRoot();
        List<string> product = new[] { "McpServer/OutlookAI.Core", "McpServer/OutlookAI.Core.AddIn", "McpServer/OutlookAI.McpServer", "McpServer/OutlookAI.RuntimeSetup", "Services", "TaskPane" }
            .SelectMany(folder => Directory.EnumerateFiles(Path.Combine(root, folder), "*.cs", SearchOption.AllDirectories))
            .Where(file => !file.Contains(Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar, StringComparison.Ordinal))
            .ToList();
        Assert.True(product.Count > 50, "only " + product.Count + " product files were found under " + root);
        List<string> code = product.SelectMany(File.ReadLines).Where(line => !line.TrimStart().StartsWith("//", StringComparison.Ordinal)).ToList();

        Assert.Single(code, line => line.Contains("\"--harness\"", StringComparison.Ordinal));
        Assert.Single(code, line => line.Contains("RegisterAiOptions.HarnessOption", StringComparison.Ordinal));
        Assert.Single(code, line => line.Contains("\"--except-harness\"", StringComparison.Ordinal));
        Assert.Single(code, line => line.Contains("RegisterAiOptions.ExceptHarnessOption", StringComparison.Ordinal));
        Assert.Equal(2, code.Count(line => line.Contains("HarnessArguments(", StringComparison.Ordinal)));
        foreach (string gone in new[] { "\"--client\"", "\"--scope\"", "\"--project\"", "\"--client-exe\"", "\"--codex-", "\"--take-over\"", "\"--replace\"" })
            Assert.DoesNotContain(code, line => line.Contains(gone, StringComparison.Ordinal));
    }

    // ===== A switch per app =====

    /// <summary>
    /// The whole life of a switch, in Codex and in an app that no code here knows. Off: the register leaves the app
    /// out, one unregister for it follows, and a status says what every app holds after that. A later start finds
    /// nothing to take out and writes nothing. On: the call names nothing again.
    /// </summary>
    [Theory]
    [InlineData("codex")]
    [InlineData("claude-code")]
    [InlineData("lumen-9")]
    public void AnAppSwitchedOffIsLeftOutAndTakenOut_AndLeftOutAtEveryLaterStart(string client)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Apps.Add(new SimulatedRegisterAi.App("lumen-9", "Lumen Nine"));
        SimulatedRegisterAi.App app = tool.Apps.Single(a => a.Id == client);
        var switches = new Switches();
        Reconcile(McpClientPass.Install, install, tool, switches);
        Assert.Equal(install.Server, app.Command);
        tool.Calls.Clear();
        var store = new MemoryStore();

        McpClientReconcileResult switched = Reconcile(McpClientPass.Settings, install, tool, switches.Switch(client, false), store);

        Assert.Equal(new[] { "describe", "register", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(new[] { "--except-harness", client }, Options(tool.Calls[1]));
        Assert.Equal(new[] { "unregister", "--name", "outlookai", "--owned-root", install.Dir, "--harness", client }, tool.Calls[2]);
        Assert.Null(app.Command);
        Assert.All(tool.Apps.Where(a => a != app), other => Assert.Equal(install.Server, other.Command));
        Assert.Equal(McpClientOutcome.Unregistered, For(switched, client).Outcome);
        Assert.All(switched.Reports.Where(r => r.Client != client), r => Assert.Equal(McpClientOutcome.AlreadyRegistered, r.Outcome));
        Assert.Empty(switches.Owed);
        // The register said what every app held before the entry went, so RegisterAI is asked again.
        Assert.Same(switched.Reading, store.Saved);
        Assert.Equal("absent", store.Saved!.Document!.For(client)!.After.State);

        tool.Calls.Clear();
        int written = tool.Written;
        McpClientReconcileResult start = Reconcile(McpClientPass.Launch, install, tool, switches, store);

        Assert.Equal(new[] { "describe", "register" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(written, tool.Written);
        Assert.Equal((McpClientOutcome.NothingToUnregister, "excepted"), (For(start, client).Outcome, For(start, client).Action));
        Assert.All(start.Reports, r => Assert.True(r.IsWhatWasAskedFor, r.Detail));
        // And that answer is about every app, the one that is off included.
        Assert.Equal("absent", store.Saved!.Document!.For(client)!.After.State);

        tool.Calls.Clear();
        Reconcile(McpClientPass.Settings, install, tool, switches.Switch(client, true));
        Assert.Empty(Options(Assert.Single(tool.Calls)));
        Assert.Equal(install.Server, app.Command);
    }

    /// <summary>
    /// The key of a switch can stand in the registry in another case than RegisterAI's id, and RegisterAI takes only its own: the app
    /// is left out and taken out by that one.
    /// </summary>
    [Fact]
    public void AnAppThatIsOffInAnotherCaseIsNamedAsRegisterAiNamesIt()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = install.Server;
        var switches = new Switches();
        switches.Off.Add("Codex");
        var store = new MemoryStore();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install, tool, switches, store);

        Assert.Equal(new[] { "--except-harness", "codex" }, Options(tool.Calls[1]));
        Assert.Equal(new[] { "--harness", "codex" }, Options(tool.Calls[2]));
        Assert.Null(tool.Codex.Command);
        Assert.Null(result.Problem);
        McpClientLine line = McpClientRegistrar.Lines(store.Saved!.Document, result.Reports, switches.Read()).Single(l => l.Client == "codex");
        Assert.False(line.Wanted);
        Assert.False(line.Problem);
    }

    /// <summary>
    /// A person's click takes the entry out once, whatever a register read there, and none of what it can meet is a
    /// problem.
    /// </summary>
    [Theory]
    [InlineData("nothing", null, McpClientOutcome.NothingToUnregister)]
    [InlineData("somebody else's", @"C:\Tools\outlookai-wrapper.exe", McpClientOutcome.NothingToUnregister)]
    [InlineData("no app", null, McpClientOutcome.ClientNotFound)]
    public void AClickTakesTheEntryOutOnceWhateverIsThere(string what, string? command, McpClientOutcome outcome)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = command;
        tool.Codex.Found = what != "no app";
        Switches switches = new Switches().Switch("codex", false);

        McpClientReconcileResult result = Reconcile(McpClientPass.Settings, install, tool, switches);

        Assert.Equal(new[] { "describe", "register", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(outcome, For(result, "codex").Outcome);
        Assert.True(For(result, "codex").IsWhatWasAskedFor);
        Assert.Null(result.Problem);
        Assert.Equal(command, tool.Codex.Command);
        Assert.Empty(switches.Owed);

        tool.Calls.Clear();
        Reconcile(McpClientPass.Launch, install, tool, switches);
        Assert.Equal(new[] { "describe", "register" }, tool.Calls.Select(c => c[0]));
    }

    /// <summary>
    /// A removal that failed (exit code 1), or that left the approval behind though the entry is gone (6), is tried
    /// again at every start until it is done.
    /// </summary>
    [Theory]
    [InlineData(1)]
    [InlineData(6)]
    public void ARemovalThatDidNotGetDoneIsTriedAtEveryStart(int exitCode)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        var switches = new Switches();
        Reconcile(McpClientPass.Install, install, tool, switches);
        if (exitCode == 1)
            tool.Codex.WriteFails = "codex.exe exited 1.";
        else
            tool.Codex.SettingsFail = "Codex kept the approval.";

        McpClientReconcileResult switched = Reconcile(McpClientPass.Settings, install, tool, switches.Switch("codex", false));

        Assert.Equal(exitCode, tool.ExitCodes[^2]);
        Assert.Equal(exitCode == 1 ? install.Server : null, tool.Codex.Command);
        Assert.Equal(exitCode == 1 ? McpClientOutcome.Failed : McpClientOutcome.SettingsNotSet, For(switched, "codex").Outcome);
        Assert.Equal("codex", Assert.Single(switches.Owed));

        tool.Calls.Clear();
        Reconcile(McpClientPass.Launch, install, tool, switches);
        Assert.Equal(new[] { "describe", "register", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Equal("codex", Assert.Single(switches.Owed));

        tool.Codex.WriteFails = tool.Codex.SettingsFail = null;
        Reconcile(McpClientPass.Launch, install, tool, switches);
        Assert.Equal((null, null), (tool.Codex.Command, tool.Codex.Line));
        Assert.Empty(switches.Owed);

        tool.Calls.Clear();
        Reconcile(McpClientPass.Launch, install, tool, switches);
        Assert.Equal(new[] { "describe", "register" }, tool.Calls.Select(c => c[0]));
    }

    /// <summary>
    /// An entry that names an earlier install, and one that cannot be read, are tried too: RegisterAI says of neither
    /// that it is gone. All of them go in one call, so a pass takes no longer with more apps that are off.
    /// </summary>
    [Fact]
    public void AStaleEntryAndAnUnreadableOneOfAnAppThatIsOffAreTriedWithoutAClick()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = install.Older;
        tool.Codex.Unreadable = "What Codex has registered is not known: 'config.toml' is not TOML at line 3.";
        var switches = new Switches();
        switches.Off.UnionWith(new[] { "claude-code", "codex" });

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install, tool, switches);

        Assert.Equal(new[] { "describe", "register", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(new[] { "--except-harness", "claude-code", "--except-harness", "codex" }, Options(tool.Calls[1]));
        Assert.Equal(new[] { "--harness", "claude-code", "--harness", "codex" }, Options(tool.Calls[2]));
        Assert.Null(tool.Claude.Command);
        Assert.Equal(new[] { McpClientOutcome.Unregistered, McpClientOutcome.Refused, McpClientOutcome.Registered }, result.Reports.Select(r => r.Outcome));
        // Each is judged by its own result: one that is not done yet stays owed, also when it reads otherwise later.
        Assert.Equal("codex", Assert.Single(switches.Owed));

        tool.Codex.Unreadable = null;
        Reconcile(McpClientPass.Launch, install, tool, switches);
        Assert.Empty(switches.Owed);
    }

    /// <summary>
    /// A later RegisterAI can have a word for a state that this OutlookAI does not know. Such an entry may be
    /// OutlookAI's, so it is taken out of an app that is off.
    /// </summary>
    [Fact]
    public void AnEntryInAStateALaterRegisterAiAddsIsTakenOutOfAnAppThatIsOff()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Codex.Command = install.Server;
        tool.Codex.StateWord = "ours-disabled";
        var switches = new Switches();
        switches.Off.Add("codex");

        Reconcile(McpClientPass.Launch, install, tool, switches);

        Assert.Null(tool.Codex.Command);
        foreach (string nothingOfOurs in new[] { "absent", "foreign", "unknown" })
            Assert.False(new RegisterAiEntry(nothingOfOurs, null, null).MayBeOurs);
    }

    [Fact]
    public void WithEveryAppSwitchedOffTheRegisterLeavesEveryOneOut()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = install.Server;

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, Off(tool.Apps.Select(a => a.Id).ToArray()));

        Assert.Equal(new[] { "describe", "register", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.All(tool.Apps, app => Assert.Null(app.Command));
        Assert.Equal(3, result.Reports.Count);
        Assert.Null(result.Problem);
    }

    /// <summary>
    /// RegisterAI refuses a call with an id that it does not know, and then registers in no app. When an older
    /// OutlookAI is put back, a switch can be for an app that only the later RegisterAI knew: it goes into no call, and
    /// stays as it is.
    /// </summary>
    [Fact]
    public void ASwitchOfAnAppThisRegisterAiDoesNotKnowGoesIntoNoCall()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        Switches switches = new Switches().Switch("lumen-9", false);

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install, tool, switches);

        Assert.Equal(new[] { "describe", "register" }, tool.Calls.Select(c => c[0]));
        Assert.Empty(Options(tool.Calls[1]));
        Assert.All(tool.ExitCodes, code => Assert.Equal(0, code));
        Assert.All(tool.Apps, app => Assert.Equal(install.Server, app.Command));
        Assert.Null(result.Problem);
        Assert.Equal("lumen-9", Assert.Single(switches.Owed));

        Reconcile(McpClientPass.Launch, install, tool, switches.Switch("codex", false));
        Assert.Equal(new[] { "--except-harness", "codex" }, Options(tool.Calls[3]));
        Assert.Null(tool.Codex.Command);
    }

    /// <summary>
    /// Without the list of apps no switch can be passed safely, and a register without it would put back an entry that
    /// a person switched off.
    /// </summary>
    [Fact]
    public void ADescribeWithoutAnAnswerRegistersNothing()
    {
        using var install = new Install();
        var tool = new FakeRegisterAi(new RegisterAiRun(1, "", "boom", false, null));

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, Off("codex"));

        Assert.Equal(new[] { "describe" }, Assert.Single(tool.Calls));
        Assert.Equal(McpClientOutcome.Failed, result.Problem!.Outcome);
        Assert.Contains("gave no answer", result.Problem.Detail, StringComparison.Ordinal);
        Assert.Empty(result.Reports);
    }

    /// <summary>
    /// A pass that waited for another reads the switches and the install folder when its turn comes: it does not undo
    /// a click made meanwhile, and does not register what was uninstalled meanwhile.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TheSwitchesAndTheInstallFolderAreReadOnceTheClaimIsHeld(bool uninstalled)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        var switches = new Switches();
        string? dir = install.Dir;
        var store = new MemoryStore { Settings = switches.Read, Owed = switches.Remember };

        McpClientReconcileResult result = McpClientReconciler.Reconcile(McpClientPass.Launch, () => dir, _ => tool, () => null, store,
            _ =>
            {
                switches.Switch("codex", false);
                dir = uninstalled ? null : dir;
                return store.Claim();
            }, () => Now);

        Assert.Null(tool.Codex.Command);
        Assert.Equal(uninstalled ? null : install.Server, tool.Claude.Command);
        Assert.Equal(uninstalled, result.Problem != null);
    }

    /// <summary>The claim is the user's, in whatever Windows session they are: the apps' files are the same in each.</summary>
    [Fact]
    public void ThereIsOneClaimForTheWholeUser_AndAPassWaitsForTheLongestOther()
    {
        Assert.Equal(@"Global\OutlookAI.RegisterAi." + System.Security.Principal.WindowsIdentity.GetCurrent().User!.Value, McpClientReconciler.ClaimName);
        using (IDisposable? held = ProcessClaim.Take(McpClientReconciler.ClaimName, TimeSpan.FromSeconds(30)))
            Assert.NotNull(held);

        // The longest pass: a switch each way, the old limits, and every run as long as one is waited for.
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        foreach (SimulatedRegisterAi.App app in tool.Apps)
            app.Command = install.Server;
        tool.Codex.StartupTimeout = 60;
        for (int i = 0; i < 6; i++)
            tool.Apps.Add(new SimulatedRegisterAi.App("app-" + i, "App " + i) { Command = install.Server });
        Reconcile(McpClientPass.Settings, install.Dir, tool, Off(tool.Apps.Select(a => a.Id).Where(id => id != "codex").ToArray()));

        Assert.Equal(new[] { "describe", "register", "unregister", "register", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(McpClientReconciler.MostRuns, tool.Calls.Count);
        Assert.True(McpClientReconciler.ClaimWait >= TimeSpan.FromTicks((McpClientRegistrar.RunWait + RegisterAiTool.OutputDrain).Ticks * tool.Calls.Count));
    }

    /// <summary>An app that is not on this PC is no problem, also where another one is switched off.</summary>
    [Fact]
    public void AnAppThatIsNotOnThisPcIsNoProblem_AlsoBesideOneThatIsOff()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.DeepSeek.Found = false;

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, tool, Off("codex"));

        Assert.All(tool.ExitCodes, code => Assert.Equal(0, code));
        Assert.Null(result.Problem);
        Assert.All(result.Reports, r => Assert.True(r.IsWhatWasAskedFor, r.Detail));
        Assert.Equal(McpClientOutcome.ClientNotFound, For(result, "deepseek-harness").Outcome);
    }

    // ===== The time limits =====

    /// <summary>
    /// Builds between two releases wrote two time limits on Codex's entry. A limit of exactly that value comes off, and
    /// every other one stays.
    /// </summary>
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
        Assert.Equal(asked == null ? new[] { "register" } : new[] { "register", "register", "status" }, tool.Calls.Select(c => c[0]));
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

    /// <summary>
    /// The limits come off in a call of its own that names Codex, because RegisterAI takes no app to leave out beside
    /// one that is named. Where Codex itself is off, they go with its entry.
    /// </summary>
    [Fact]
    public void OurOldLimitsComeOffBesideAnAppThatIsOff_AndGoWithTheEntryWhereCodexIsThatApp()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        foreach (SimulatedRegisterAi.App app in tool.Apps)
            app.Command = install.Server;
        tool.Codex.StartupTimeout = tool.DeepSeek.StartupTimeout = 60;
        tool.Codex.ToolTimeout = tool.DeepSeek.ToolTimeout = 700;

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install.Dir, tool, Off("claude-code"));

        Assert.All(tool.ExitCodes, code => Assert.Equal(0, code));
        Assert.Equal(new[] { "describe", "register", "unregister", "register", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Equal(new[] { "--harness", "codex", "--startup-timeout", "unset", "--tool-timeout", "unset" }, Options(tool.Calls[3]));
        Assert.Equal((null, null), (tool.Codex.StartupTimeout, tool.Codex.ToolTimeout));
        Assert.Equal((60, 700), (tool.DeepSeek.StartupTimeout, tool.DeepSeek.ToolTimeout));
        Assert.Equal(McpClientOutcome.SettingsUpdated, For(result, "codex").Outcome);

        tool.Codex.StartupTimeout = 60;
        tool.Codex.ToolTimeout = 700;
        tool.Calls.Clear();
        Reconcile(McpClientPass.Settings, install.Dir, tool, Off("codex"));
        Assert.Equal(new[] { "describe", "register", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Null(tool.Codex.Command);
    }

    /// <summary>
    /// The call that takes a limit off says the choice about the approval again: without it RegisterAI would approve
    /// the tools where a person switched that off.
    /// </summary>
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
        Assert.All(tool.Calls.Where(call => call[0] == "register"), call => Assert.Contains("unset", call));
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
        Assert.DoesNotContain("on PATH", For(one, "claude-code").Detail, StringComparison.Ordinal);

        tool.Codex.Found = false;
        McpClientReconcileResult none = Reconcile(McpClientPass.Launch, install.Dir, tool, Defaults);

        Assert.Equal(5, tool.ExitCodes[^1]);
        Assert.Equal(McpClientOutcome.ClientNotFound, none.Problem!.Outcome);
        Assert.Contains("found none of these apps on this PC: Claude Code, Codex, DeepSeek Harness", none.Problem.Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientsStep.ExitCode.Done, McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, _ => none, TextWriter.Null));

        // The only app on this PC being switched off is a person's choice and no missing app.
        tool.Claude.Found = true;
        Assert.Null(Reconcile(McpClientPass.Launch, install.Dir, tool, Off("claude-code")).Problem);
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
        // Somebody else's entry stays, and is nothing the uninstaller failed to do.
        Assert.Equal(new[] { McpClientOutcome.NothingToUnregister, McpClientOutcome.Unregistered, McpClientOutcome.Unregistered }, result.Reports.Select(r => r.Outcome));
    }

    [Fact]
    public void AnEntryWhoseAppIsGoneIsSaidToBeStillThere()
    {
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = Docs.Server;
        tool.Claude.Found = false;

        McpClientReconcileResult result = Reconcile(McpClientPass.Uninstall, Docs.InstallDir, tool, Defaults);

        Assert.Equal(McpClientOutcome.Failed, For(result, "claude-code").Outcome);
        // No Outlook start comes after an uninstall.
        Assert.EndsWith("stays as it is.", For(result, "claude-code").Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.NothingToUnregister, For(result, "deepseek-harness").Outcome);
    }

    /// <summary>
    /// An entry that names an earlier install, of an app that is gone, cannot be pointed here without the app's own
    /// program. So the window and the last check say the same of it, and it is a problem only where the entry had to
    /// go.
    /// </summary>
    [Fact]
    public void AnOldEntryWhoseAppIsGoneIsSaidTheSameEverywhere_AndIsAProblemOnlyWhereItHadToGo()
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = install.Older;
        tool.Claude.Found = false;

        McpClientReconcileResult on = Reconcile(McpClientPass.Launch, install.Dir, tool, Defaults);
        McpClientLine line = McpClientRegistrar.Lines(on.Reading!.Document, on.Reports, Defaults)[0];

        Assert.Equal(McpClientOutcome.ClientNotFound, For(on, "claude-code").Outcome);
        Assert.Equal("Claude Code itself was not found for this user, so OutlookAI's entry there, which names '" + install.Older
            + "', stays as it is. The first Outlook start after Claude Code is installed brings it up to date.", line.Text);
        Assert.Equal((For(on, "claude-code").Detail, false, false), (line.Text, line.Problem, line.Found));

        McpClientSettings off = Off("claude-code");
        McpClientReconcileResult result = Reconcile(McpClientPass.Settings, install.Dir, tool, off);
        line = McpClientRegistrar.Lines(result.Reading!.Document, result.Reports, off)[0];

        Assert.Equal(McpClientOutcome.Failed, For(result, "claude-code").Outcome);
        Assert.EndsWith("The first Outlook start after Claude Code is installed takes it out.", line.Text, StringComparison.Ordinal);
        Assert.Equal((For(result, "claude-code").Detail, true), (line.Text, line.Problem));
        // Without the record too, as after ten minutes and another check.
        Assert.Equal(line.Text, McpClientRegistrar.Describe(result.Reading.Document!.For("claude-code")!, false));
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

        // Only a look at what every app holds.
        Assert.Equal(new[] { "status", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Contains("is not installed at", noServer.Problem!.Detail, StringComparison.Ordinal);
        Assert.Contains("Running the OutlookAI installer again puts it there.", noServer.Problem.Detail, StringComparison.Ordinal);
        Assert.Contains(".NET 11 runtime", noRuntime.Problem!.Detail, StringComparison.Ordinal);
        Assert.All(new[] { noServer, noRuntime }, r => Assert.Equal(McpClientOutcome.NotAttempted, r.Problem!.Outcome));

        tool.Calls.Clear();
        tool.Codex.Command = install.Server;
        McpClientReconcileResult off = Reconcile(McpClientPass.Settings, install.Dir, tool, Off("codex"), runtime: false);
        Assert.Equal(new[] { "describe", "status", "unregister", "status" }, tool.Calls.Select(c => c[0]));
        Assert.Null(tool.Codex.Command);
        Assert.Null(tool.Claude.Command);
        Assert.Equal("codex", Assert.Single(off.Reports).Client);
        Assert.Equal(McpClientOutcome.NotAttempted, off.Problem!.Outcome);
    }

    /// <summary>
    /// Only an Outlook start sets a missing runtime up: setup has just tried it itself, and a person waits for
    /// Settings' pass.
    /// </summary>
    [Theory]
    [InlineData(McpClientPass.Launch, false, true)]
    [InlineData(McpClientPass.Launch, true, false)]
    [InlineData(McpClientPass.Install, false, false)]
    [InlineData(McpClientPass.Update, false, false)]
    [InlineData(McpClientPass.Settings, false, false)]
    [InlineData(McpClientPass.Uninstall, false, false)]
    public void AnOutlookStartSetsAMissingRuntimeUp(McpClientPass pass, bool available, bool setsUp)
    {
        using var install = new Install();
        var ran = new List<string>();
        string? SetUp(string helper)
        {
            ran.Add(helper);
            return "The runtime could not be downloaded.";
        }

        string? lastTry = McpClientReconciler.SetUpMissingRuntime(pass, install.Dir, () => available, SetUp);

        Assert.Equal(setsUp ? new[] { Path.Combine(install.Dir, "RuntimeSetup", "OutlookAI.RuntimeSetup.exe") } : Array.Empty<string>(), ran);
        Assert.Equal(setsUp ? "The runtime could not be downloaded." : null, lastTry);
        Assert.Null(McpClientReconciler.SetUpMissingRuntime(pass, null, () => false, SetUp));
    }

    [Fact]
    public void WhileTheRuntimeIsMissing_ThePassAndTheHealthToolSayWhatIsMissingAndWhatOutlookAIDoes()
    {
        using var install = new Install();
        var store = new MemoryStore();

        McpClientReconcileResult failed = McpClientReconciler.Reconcile(McpClientPass.Launch, () => install.Dir, _ => new SimulatedRegisterAi(),
            () => ServerDotnetRuntime.MissingText("The runtime could not be downloaded."), store, _ => store.Claim(), () => Now);

        Assert.Equal(".NET 11 runtime", failed.Problem!.Detail.Substring(4, 15));
        Assert.Contains("no AI app can start the server. The runtime could not be downloaded. OutlookAI fetches it, about 40 MB, at every Outlook start", failed.Problem.Detail, StringComparison.Ordinal);
        Assert.Contains(@"%LOCALAPPDATA%\OutlookAI\dotnet-setup.log", failed.Problem.Detail, StringComparison.Ordinal);
        Assert.Same(failed, Assert.Single(store.Recorded));

        Assert.Equal(ServerDotnetRuntime.MissingText(), HealthReporting.MissingRuntime(install.Dir, () => false));
        Assert.Null(HealthReporting.MissingRuntime(install.Dir, () => true));
        Assert.Null(HealthReporting.MissingRuntime(null, () => false));
        Assert.Null(HealthReporting.MissingRuntime(@"C:\Users\<user>\nowhere", () => false));
    }

    /// <summary>
    /// Taken for the defaults, settings that cannot be read would register OutlookAI in an app a person switched off,
    /// with leave to run every tool. An uninstall needs no setting.
    /// </summary>
    [Theory]
    [InlineData(McpClientPass.Install)]
    [InlineData(McpClientPass.Update)]
    [InlineData(McpClientPass.Launch)]
    [InlineData(McpClientPass.Settings)]
    public void SettingsThatCannotBeReadStopThePass(McpClientPass pass)
    {
        using var install = new Install();
        var tool = new SimulatedRegisterAi();
        var store = new MemoryStore { Settings = () => throw new UnauthorizedAccessException("Access to the registry key is denied.") };
        McpClientReconcileResult Pass(McpClientPass which) => McpClientReconciler.Reconcile(which, () => install.Dir, _ => tool, () => null, store, _ => store.Claim(), () => Now);

        McpClientReconcileResult result = Pass(pass);

        Assert.Equal("status", Assert.Single(tool.Calls)[0]);
        Assert.Empty(result.Reports);
        Assert.Equal(McpClientOutcome.Failed, result.Problem!.Outcome);
        Assert.Equal("OutlookAI could not read which AI apps you switched off, so it changed nothing in any: Access to the registry key is denied. The next Outlook start tries again.", result.Problem.Detail);

        tool.Calls.Clear();
        Pass(McpClientPass.Uninstall);
        Assert.Equal("unregister", Assert.Single(tool.Calls)[0]);
    }

    [Fact]
    public void NoRegisterAiNoInstallAndAClaimSomebodyHoldsAskNothing_AndSayWhy()
    {
        var unused = new FakeRegisterAi(_ => throw new InvalidOperationException("nothing may run"));
        var missing = new FakeRegisterAi(_ => throw new InvalidOperationException("nothing may run")) { Exists = false };
        var store = new MemoryStore();

        McpClientReconcileResult noTool = Reconcile(McpClientPass.Launch, Docs.InstallDir, missing, Defaults);
        McpClientReconcileResult noInstall = Reconcile(McpClientPass.Launch, null, unused, Defaults);
        McpClientReconcileResult busy = Reconcile(McpClientPass.Launch, Docs.InstallDir, unused, Defaults, store: store, claimTaken: false);

        Assert.Contains("RegisterAI is not installed at", noTool.Problem!.Detail, StringComparison.Ordinal);
        Assert.Contains("No installed OutlookAI was found", noInstall.Problem!.Detail, StringComparison.Ordinal);
        Assert.Contains("Another OutlookAI process", busy.Problem!.Detail, StringComparison.Ordinal);
        Assert.All(new[] { noTool, noInstall, busy }, r => Assert.Equal((McpClientOutcome.NotAttempted, 0), (r.Problem!.Outcome, r.Reports.Count)));
        // It says so, and leaves the reading to the process that holds the claim.
        Assert.Same(busy, Assert.Single(store.Recorded));
        Assert.Equal(new[] { "record" }, store.Order);
        Assert.EndsWith(" s, so this pass changed nothing. The next Outlook start tries again.", busy.Problem!.Detail, StringComparison.Ordinal);

        // After an uninstall there is no next start.
        McpClientReconcileResult uninstall = Reconcile(McpClientPass.Uninstall, Docs.InstallDir, unused, Defaults, claimTaken: false);
        Assert.EndsWith(" s, so this pass changed nothing. An AI app may still point at OutlookAI's mail server.", uninstall.Problem!.Detail, StringComparison.Ordinal);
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

    /// <summary>
    /// What RegisterAI says of a usage error names options, which mean nothing to a person. So the window gets a plain
    /// sentence, and setup's log and outlook_health get RegisterAI's own words too.
    /// </summary>
    [Fact]
    public void ACallRegisterAiDoesNotUnderstandIsAPlainSentenceForAPerson_AndItsOwnWordsInTheLogAndTheHealthTool()
    {
        using var install = new Install();
        const string usage = "--except-harness is not an option of register. Run 'registerai help register'.";
        var tool = new FakeRegisterAi(new RegisterAiRun(2, Docs.Document("register", 2, Array.Empty<object>(), usage), "more on --except-harness", false, null));

        McpClientReconcileResult result = Reconcile(McpClientPass.Update, install.Dir, tool, Defaults);

        foreach (string shown in new[] { result.Problem!.Detail, result.Reading!.Problem! })
        {
            Assert.Contains("did not understand what this OutlookAI asked", shown, StringComparison.Ordinal);
            Assert.Contains("Running the OutlookAI installer again", shown, StringComparison.Ordinal);
            Assert.DoesNotContain("--", shown, StringComparison.Ordinal);
            Assert.DoesNotContain("exited", shown, StringComparison.Ordinal);
        }

        var log = new StringWriter();
        Assert.Equal(McpClientsStep.ExitCode.Failed, McpClientsStep.Run(new[] { "--reconcile-clients", "update" }, _ => result, log));
        RegisterAiHealthView health = HealthReporting.ReadRegisterAi(install.Dir, tool.Executable,
            new McpClientStatusSnapshot(result.Reading, Now, true, false), Defaults, result.Reports, result.Problem);
        foreach (string logged in new[] { log.ToString(), health.Problem!, health.LastProblem!.Detail })
        {
            Assert.Contains("it exited 2, and it did not understand the command line OutlookAI gave it: " + usage, logged, StringComparison.Ordinal);
            Assert.Contains("more on --except-harness", logged, StringComparison.Ordinal);
        }
    }

    /// <summary>
    /// RegisterAI before 1.0.0 writes "client" where later ones write "harness". Read as an answer, that would say that
    /// no app is registered.
    /// </summary>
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
        var locked = new MemoryStore();

        McpClientReconcileResult result = Reconcile(McpClientPass.Launch, install.Dir, new FakeRegisterAi(_ => throw new IOException("the disk is full")), Defaults, store: store);
        McpClientReconcileResult unrecorded = McpClientReconciler.Reconcile(McpClientPass.Launch, () => null, _ => throw new InvalidOperationException("nothing may run"), () => null,
            new LockedStore(), _ => locked.Claim(), () => Now);
        McpClientReconcileResult unclaimed = McpClientReconciler.Reconcile(McpClientPass.Launch, () => null, _ => throw new InvalidOperationException("nothing may run"), () => null,
            store, _ => throw new IOException("no mutex"), () => Now);

        Assert.Equal(McpClientOutcome.Failed, result.Problem!.Outcome);
        Assert.Contains("the disk is full", result.Problem.Detail, StringComparison.Ordinal);
        Assert.Equal(new[] { "record", "forgotten", "released", "record" }, store.Order);
        Assert.Contains("No installed OutlookAI was found", unrecorded.Problem!.Detail, StringComparison.Ordinal);
        Assert.Equal(new[] { "released" }, locked.Order);
        Assert.Contains("no mutex", unclaimed.Problem!.Detail, StringComparison.Ordinal);
    }

    private sealed class LockedStore : IMcpClientStore
    {
        public McpClientSettings ReadToActOn() => throw new IOException("the key is locked");

        public void WriteRemovalOwed(string client, bool owed) => throw new IOException("the key is locked");

        public void Record(McpClientReconcileResult result) => throw new IOException("the key is locked");

        public void DropOldClaudeCopy() => throw new IOException("the key is locked");

        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc) => throw new IOException("the key is locked");

        public void Write(McpClientStatusReading reading, DateTime readUtc) => throw new IOException("the key is locked");

        public void Forget() => throw new IOException("the key is locked");
    }

    // ===== Every start, every switch =====

    /// <summary>
    /// From every entry an app can start with and every way the switches can stand: the pass ends with each app as the
    /// settings say, somebody else's entry stays, the next pass writes nothing, and no call sets a time limit.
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
