using OutlookAI.Core.AddIn;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The registrar over RegisterAI (Q246, decided by the maintainer 2026-12-15: "do it the same as
/// browserai"): the command lines each pass hands RegisterAI, what each of RegisterAI's answers comes
/// to, when a pass runs nothing at all, and the reading of every app's entry - against a fake RegisterAI
/// that answers with RegisterAI's own documents, so no app and no configuration is touched. The real
/// RegisterAI 0.3.0 against a real Codex, in scratch homes, is the measurement of 2026-12-15 the
/// CHANGELOG records; the installer's half is <see cref="InstallerCodexRegistrationTests"/>.
/// </summary>
public sealed class McpClientRegistrarTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 15, 10, 0, 0, DateTimeKind.Utc);

    /// <summary>An install folder with the server in it, as setup leaves one.</summary>
    private sealed class InstalledServer : IDisposable
    {
        public InstalledServer()
        {
            Dir = Path.Combine(Path.GetTempPath(), "q246-" + Guid.NewGuid().ToString("N"));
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

    private static McpClientPassReport Apply(McpClientPass pass, string installDir, FakeRegisterAi tool, bool runtime = true)
    {
        return McpClientRegistrar.ApplyToCodex(pass, installDir, tool, () => runtime, Now);
    }

    // ===== The command lines =====

    [Fact]
    public void RegisteringNamesCodex_AtUserScope_TheInstallFolderAsOwned_AndTheInstalledServer()
    {
        Assert.Equal(
            new[] { "register", "--name", "outlookai", "--client", "codex", "--scope", "user", "--owned-root", Docs.InstallDir, "--timeout", "30", "--", Docs.Server },
            McpClientRegistrar.RegisterArguments(Docs.InstallDir));
        Assert.Equal(
            new[] { "unregister", "--name", "outlookai", "--client", "codex", "--scope", "user", "--owned-root", Docs.InstallDir, "--timeout", "30", "--", Docs.Server },
            McpClientRegistrar.UnregisterArguments(Docs.InstallDir));
    }

    /// <summary>
    /// No command after "--", and never --replace: with the absolute command, RegisterAI reads the add-in's
    /// ${LOCALAPPDATA} entry for Claude Code as ours-stale (measured 2026-12-15); and a rewrite drops the
    /// timeouts and tool approvals a person set on a Codex entry.
    /// </summary>
    [Fact]
    public void StatusIsJudgedByTheInstallFolderAlone_AndNoPassRewritesAnEntryThatIsAlreadyRight()
    {
        List<string> status = McpClientRegistrar.StatusArguments(Docs.InstallDir);

        Assert.Equal(new[] { "status", "--name", "outlookai", "--owned-root", Docs.InstallDir, "--timeout", "10" }, status);
        Assert.DoesNotContain("--", status);
        foreach (List<string> line in new[] { status, McpClientRegistrar.RegisterArguments(Docs.InstallDir), McpClientRegistrar.UnregisterArguments(Docs.InstallDir) })
        {
            Assert.DoesNotContain("--replace", line);
            Assert.DoesNotContain("--take-over", line);
            Assert.DoesNotContain("--client-exe", line);
        }
    }

    /// <summary>RegisterAI is given its own budget a little under the wait, so it answers before the wait runs out and is never ended.</summary>
    [Fact]
    public void RegisterAisOwnTimeoutIsUnderEveryWait()
    {
        Assert.True(McpClientRegistrar.PassWait > TimeSpan.FromSeconds(McpClientRegistrar.PassTimeoutSeconds));
        Assert.True(McpClientRegistrar.StatusWait > TimeSpan.FromSeconds(McpClientRegistrar.StatusTimeoutSeconds));
        Assert.Equal(AddInServerContract.ServerName, McpClientRegistrar.ServerName);
    }

    // ===== What each answer comes to =====

    [Fact]
    public void AnAbsentEntryIsAdded()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "added", Docs.Entry("absent"), Docs.Entry("ours", install.Server), advice: new[] { "codex-new-thread" })));

        McpClientPassReport report = Apply(McpClientPass.Install, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Equal("added", report.Action);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Equal(install.Server, report.Command);
        Assert.Equal(Docs.CodexPath, report.ClientPath);
        Assert.Contains("a new one does", report.Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientRegistrar.RegisterArguments(install.Dir), Assert.Single(tool.Calls));
        Assert.Equal(McpClientRegistrar.PassWait, Assert.Single(tool.Waits));
    }

    [Fact]
    public void AnEntryOfOursNamingAnOlderInstallIsPointedAtThisOne()
    {
        using var install = new InstalledServer();
        string old = install.Dir + @"\OldVersion\OutlookAI.McpServer.exe";
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "replaced", Docs.Entry("ours-stale", old), Docs.Entry("ours", install.Server))));

        McpClientPassReport report = Apply(McpClientPass.Update, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Contains(old, report.Detail, StringComparison.Ordinal);
        Assert.Contains("it now points at '" + install.Server + "'", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEntryOfOursNamingThisInstallIsLeftExactlyAsItIs()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "none", Docs.Entry("ours", install.Server), Docs.Entry("ours", install.Server))));

        McpClientPassReport report = Apply(McpClientPass.SettingsRegister, install.Dir, tool);

        Assert.Equal(McpClientOutcome.AlreadyRegistered, report.Outcome);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Contains("left exactly as it is", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEntryOutlookAIDidNotWriteIsRefused_AndThePersonIsToldHowToReplaceIt()
    {
        using var install = new InstalledServer();
        const string wrapper = @"C:\Tools\outlookai-wrapper.exe";
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "refused-foreign", Docs.Entry("foreign", wrapper), Docs.Entry("foreign", wrapper), exitCode: 3,
            error: "The entry names '" + wrapper + "', which is not under an owned root and is not the command given. Nothing was changed.")));

        McpClientPassReport report = Apply(McpClientPass.Install, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Refused, report.Outcome);
        Assert.False(report.IsWhatWasAskedFor);
        Assert.Contains(wrapper, report.Detail, StringComparison.Ordinal);
        Assert.Contains("never adopts, overwrites or removes", report.Detail, StringComparison.Ordinal);
        Assert.Contains(McpClientRegistrar.ManualRemoveCommand, report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AConfigurationThatCannotBeReadIsRefused()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "refused-unreadable", Docs.Entry("unreadable"), Docs.Entry("unreadable"), exitCode: 4,
            error: "codex mcp list --json exited 1: failed to load configuration.")));

        McpClientPassReport report = Apply(McpClientPass.Update, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Refused, report.Outcome);
        Assert.Contains("failed to load configuration", report.Detail, StringComparison.Ordinal);
        Assert.Contains("changes nothing it could not read", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void NoCodexForThisUserIsWhatWasAskedFor_WithTheLineToRunOnceItIsThere()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "client-not-found", Docs.Entry("unknown"), Docs.Entry("unknown"), exitCode: 5, clientFound: false,
            error: "codex.exe was not found on PATH, so nothing was run for Codex.")));

        McpClientPassReport report = Apply(McpClientPass.Install, install.Dir, tool);

        Assert.Equal(McpClientOutcome.ClientNotFound, report.Outcome);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Contains("codex mcp add outlookai", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailedWriteSaysWhatCodexSaid_AndTheLineThatAddsItByHand()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Change("register", "failed", Docs.Entry("absent"), Docs.Entry("absent"), exitCode: 1,
            error: "The entry did not read back as written.", said: "Error: permission denied")));

        McpClientPassReport report = Apply(McpClientPass.Install, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Failed, report.Outcome);
        Assert.Contains("did not read back as written", report.Detail, StringComparison.Ordinal);
        Assert.Contains("What Codex printed: Error: permission denied", report.Detail, StringComparison.Ordinal);
        Assert.Contains("codex mcp add outlookai -- '" + Docs.Server + "'", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void ARegisterAiThatGaveNoAnswerIsAFailure_NotNothingRegistered()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(new RegisterAiRun(null, "", "", true, null));

        McpClientPassReport report = Apply(McpClientPass.Install, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Failed, report.Outcome);
        Assert.Null(report.Action);
        Assert.Contains("gave no answer", report.Detail, StringComparison.Ordinal);
        Assert.Contains("left to finish on its own", report.Detail, StringComparison.Ordinal);
    }

    // ===== Removal =====

    [Fact]
    public void UninstallRemovesOnlyAnEntryOfOurs()
    {
        var removed = new FakeRegisterAi(Docs.Ran(Docs.Change("unregister", "removed", Docs.Entry("ours", Docs.Server), Docs.Entry("absent"))));
        var nothing = new FakeRegisterAi(Docs.Ran(Docs.Change("unregister", "none", Docs.Entry("absent"), Docs.Entry("absent"))));
        var foreign = new FakeRegisterAi(Docs.Ran(Docs.Change("unregister", "refused-foreign", Docs.Entry("foreign", @"C:\Tools\x.exe"), Docs.Entry("foreign", @"C:\Tools\x.exe"), exitCode: 3)));

        // No server, no runtime: removing needs neither, so an uninstall that follows a broken install still removes.
        McpClientPassReport gone = Apply(McpClientPass.Uninstall, @"C:\Users\<user>\nowhere", removed, runtime: false);
        Assert.Equal(McpClientOutcome.Unregistered, gone.Outcome);
        Assert.Equal(McpClientRegistrar.UnregisterArguments(@"C:\Users\<user>\nowhere"), Assert.Single(removed.Calls));
        Assert.DoesNotContain("registers it again", gone.Detail, StringComparison.Ordinal);

        Assert.Equal(McpClientOutcome.NothingToUnregister, Apply(McpClientPass.Uninstall, Docs.InstallDir, nothing).Outcome);

        McpClientPassReport left = Apply(McpClientPass.Uninstall, Docs.InstallDir, foreign);
        Assert.Equal(McpClientOutcome.Refused, left.Outcome);
        Assert.Contains("left as it is", left.Detail, StringComparison.Ordinal);
    }

    /// <summary>BrowserAI's rule, and so OutlookAI's: the next install or update registers an absent entry again, and Remove says so.</summary>
    [Fact]
    public void RemoveInSettingsSaysTheNextUpdateRegistersItAgain()
    {
        var removed = new FakeRegisterAi(Docs.Ran(Docs.Change("unregister", "removed", Docs.Entry("ours", Docs.Server), Docs.Entry("absent"))));

        McpClientPassReport report = Apply(McpClientPass.SettingsRemove, Docs.InstallDir, removed);

        Assert.Equal(McpClientOutcome.Unregistered, report.Outcome);
        Assert.Contains("Setup registers it again the next time OutlookAI is installed or updated.", report.Detail, StringComparison.Ordinal);
    }

    // ===== When a pass runs nothing =====

    [Fact]
    public void WithoutRegisterAi_WithoutTheServer_OrWithoutItsRuntime_NothingIsRun()
    {
        using var install = new InstalledServer();
        var missingTool = new FakeRegisterAi(_ => throw new InvalidOperationException("must not run")) { Exists = false };
        var tool = new FakeRegisterAi(_ => throw new InvalidOperationException("must not run"));

        McpClientPassReport noTool = Apply(McpClientPass.Install, install.Dir, missingTool);
        McpClientPassReport noServer = Apply(McpClientPass.Install, @"C:\Users\<user>\nowhere", tool);
        McpClientPassReport noRuntime = Apply(McpClientPass.Update, install.Dir, tool, runtime: false);

        Assert.Equal(McpClientOutcome.NotAttempted, noTool.Outcome);
        Assert.Contains("RegisterAI is not installed at", noTool.Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.NotAttempted, noServer.Outcome);
        Assert.Contains("The mail server is not installed", noServer.Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.NotAttempted, noRuntime.Outcome);
        Assert.Contains(".NET 11 runtime", noRuntime.Detail, StringComparison.Ordinal);
        Assert.Empty(tool.Calls);
        Assert.Empty(missingTool.Calls);
        Assert.False(noRuntime.IsWhatWasAskedFor);
    }

    [Fact]
    public void ARegisterAiThatThrowsIsReported_NeverThrownIntoSetupOrOutlook()
    {
        using var install = new InstalledServer();
        var tool = new FakeRegisterAi(_ => throw new IOException("the pipe broke"));

        McpClientPassReport report = Apply(McpClientPass.Install, install.Dir, tool);

        Assert.Equal(McpClientOutcome.Failed, report.Outcome);
        Assert.Contains("the pipe broke", report.Detail, StringComparison.Ordinal);
    }

    // ===== Reading every app's entry =====

    [Fact]
    public void StatusReadsEveryAppsEntry()
    {
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Status(
            Docs.Entry("ours", "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe"),
            Docs.Entry("foreign", @"C:\Tools\outlookai-wrapper.exe"))));

        McpClientStatusReading reading = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool);

        Assert.True(reading.Answered);
        Assert.Null(reading.Problem);
        Assert.Equal(McpClientRegistrar.StatusArguments(Docs.InstallDir), Assert.Single(tool.Calls));
        Assert.Equal(McpClientRegistrar.StatusWait, Assert.Single(tool.Waits));
        Assert.Equal(new[] { "claude-code", "codex" }, reading.Readings.Select(r => r.Client));
        Assert.Equal("ours", reading.For(McpClients.ClaudeCode)!.State);
        McpClientReading codex = reading.For(McpClients.Codex)!;
        Assert.Equal("foreign", codex.State);
        Assert.Equal(Docs.CodexPath, codex.ClientPath);
        Assert.Contains("did not write", McpClientRegistrar.Describe(codex), StringComparison.Ordinal);
    }

    [Fact]
    public void ARegisterAiThatCouldNotBeAskedIsNeverNothingRegistered()
    {
        McpClientStatusReading missing = McpClientRegistrar.ReadStatus(Docs.InstallDir, new FakeRegisterAi(new RegisterAiRun(0, "", "", false, null)) { Exists = false });
        McpClientStatusReading late = McpClientRegistrar.ReadStatus(Docs.InstallDir, new FakeRegisterAi(new RegisterAiRun(null, "", "", true, null)));

        foreach (McpClientStatusReading reading in new[] { missing, late })
        {
            Assert.False(reading.Answered);
            Assert.NotNull(reading.Problem);
            Assert.All(reading.Readings, r => Assert.Equal("unknown", r.State));
            Assert.DoesNotContain(reading.Readings, r => r.State == "absent");
        }

        Assert.Contains("not installed at", missing.Problem, StringComparison.Ordinal);
        Assert.Contains("gave no answer", late.Problem, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("ours", "pointing at this install")]
    [InlineData("ours-stale", "is gone or is not this install's mail server")]
    [InlineData("foreign", "OutlookAI did not write")]
    [InlineData("absent", "has no OutlookAI entry")]
    [InlineData("unknown", "was not found for this user")]
    public void EveryStateHasASentence(string state, string words)
    {
        var reading = new McpClientReading("codex", state, @"C:\x.exe", null, null, null, null, Array.Empty<string>());

        Assert.Contains(words, McpClientRegistrar.Describe(reading), StringComparison.Ordinal);
        Assert.StartsWith("Codex", McpClientRegistrar.Describe(reading), StringComparison.Ordinal);
    }

    // ===== The record's words =====

    [Fact]
    public void EveryWordReadsBackAsWhatWroteIt()
    {
        foreach (McpClientPass pass in Enum.GetValues<McpClientPass>())
            Assert.Equal(pass, McpClientPassReport.ParsePass(McpClientPassReport.Word(pass)));
        foreach (McpClientOutcome outcome in Enum.GetValues<McpClientOutcome>())
            Assert.Equal(outcome, McpClientPassReport.ParseOutcome(McpClientPassReport.Word(outcome)));

        Assert.Equal(Enum.GetValues<McpClientPass>().Length, McpClientPassReport.PassWords.Distinct().Count());
        Assert.Equal(Enum.GetValues<McpClientOutcome>().Length, McpClientPassReport.OutcomeWords.Distinct().Count());
        Assert.Null(McpClientPassReport.ParseOutcome("bogus"));
    }

    /// <summary>
    /// outlook_health surfaces these words verbatim as registration.registerAi.codexLastPass.outcome and
    /// .pass, and Markdown cannot read a C# constant: McpServer/README.md's two lists are held to the code,
    /// as a set, in both directions.
    /// </summary>
    [Fact]
    public void TheReadmePublishesExactlyTheWordsTheRecordWrites()
    {
        string readme = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "McpServer", "README.md"));

        Assert.Equal(McpClientPassReport.OutcomeWords.OrderBy(w => w, StringComparer.Ordinal), ListAfter(readme, "Outcomes:"));
        Assert.Equal(McpClientPassReport.PassWords.OrderBy(w => w, StringComparer.Ordinal), ListAfter(readme, "Passes:"));

        static IEnumerable<string> ListAfter(string text, string label)
        {
            int at = text.IndexOf(label, StringComparison.Ordinal);
            Assert.True(at >= 0, "McpServer/README.md has no '" + label + "' list");
            int end = text.IndexOf('.', at);
            return System.Text.RegularExpressions.Regex.Matches(text.Substring(at, end - at), "`([a-z_]+)`")
                .Select(m => m.Groups[1].Value)
                .OrderBy(w => w, StringComparer.Ordinal)
                .ToList();
        }
    }
}
