using OutlookAI.Core.AddIn;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The registrar over RegisterAI (Q246, decided by the maintainer 2026-12-15: "do it the same as
/// browserai"; for Claude Code and Codex alike since his answer to Q250 and Q252): the command lines
/// handed to RegisterAI for each app, what each of RegisterAI's answers comes to, and the reading of every
/// app's entry - against a fake RegisterAI that answers with RegisterAI's own documents, so no app and no
/// configuration is touched. When to write is the reconcile's, <see cref="McpClientReconcilerTests"/>; the
/// real RegisterAI 0.3.0 against real clients, in scratch homes, is the measurement of 2026-12-15 the
/// CHANGELOG records.
/// </summary>
public sealed class McpClientRegistrarTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 15, 10, 0, 0, DateTimeKind.Utc);

    private static RegisterAiResult Result(string document, string client)
    {
        Assert.True(RegisterAiDocument.TryRead(Docs.Ran(document), out RegisterAiDocument? read, out string problem), problem);
        return read!.For(client)!;
    }

    // ===== The command lines =====

    [Theory]
    [InlineData("claude-code")]
    [InlineData("codex")]
    public void EachAppIsWrittenAtUserScope_TheInstallFolderOwned_NamingTheInstalledServer(string client)
    {
        Assert.Equal(
            new[] { "register", "--name", "outlookai", "--client", client, "--scope", "user", "--owned-root", Docs.InstallDir, "--timeout", "30", "--", Docs.Server },
            McpClientRegistrar.RegisterArguments(client, Docs.InstallDir));
        Assert.Equal(
            new[] { "unregister", "--name", "outlookai", "--client", client, "--scope", "user", "--owned-root", Docs.InstallDir, "--timeout", "30", "--", Docs.Server },
            McpClientRegistrar.UnregisterArguments(client, Docs.InstallDir));
    }

    /// <summary>RegisterAI refuses Codex's options for Claude Code, so only Codex's line carries them, before the "--".</summary>
    [Fact]
    public void CodexsOptionsGoOnCodexsLineAlone_BeforeTheCommand()
    {
        var options = new[] { RegisterAiCodexOptions.ToolApprovalOption, "approve" };

        List<string> codex = McpClientRegistrar.RegisterArguments(McpClients.Codex, Docs.InstallDir, options);
        List<string> claude = McpClientRegistrar.RegisterArguments(McpClients.ClaudeCode, Docs.InstallDir, options);

        int separator = codex.IndexOf("--");
        Assert.Equal(RegisterAiCodexOptions.ToolApprovalOption, codex[separator - 2]);
        Assert.Equal("approve", codex[separator - 1]);
        Assert.Equal(Docs.Server, codex[separator + 1]);
        Assert.DoesNotContain(RegisterAiCodexOptions.ToolApprovalOption, claude);
    }

    /// <summary>
    /// No command after "--", and never --replace: with the absolute command, RegisterAI reads the add-in's
    /// old ${LOCALAPPDATA} entry for Claude Code as ours-stale (measured 2026-12-15); and a rewrite drops the
    /// timeouts and tool approvals a person set on a Codex entry.
    /// </summary>
    [Fact]
    public void StatusIsJudgedByTheInstallFolderAlone_AndNoLineRewritesAnEntryThatIsAlreadyRight()
    {
        List<string> status = McpClientRegistrar.StatusArguments(Docs.InstallDir);

        Assert.Equal(new[] { "status", "--name", "outlookai", "--owned-root", Docs.InstallDir, "--timeout", "10" }, status);
        Assert.DoesNotContain("--", status);
        foreach (string client in McpClients.All)
        {
            foreach (List<string> line in new[] { status, McpClientRegistrar.RegisterArguments(client, Docs.InstallDir), McpClientRegistrar.UnregisterArguments(client, Docs.InstallDir) })
            {
                Assert.DoesNotContain("--replace", line);
                Assert.DoesNotContain("--take-over", line);
                Assert.DoesNotContain("--client-exe", line);
            }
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

    [Fact]
    public void TheLinesToRunByHandAreEachAppsOwn()
    {
        Assert.Equal("claude mcp add outlookai --scope user -- \"" + Docs.Server + "\"", McpClientRegistrar.ManualAddCommand(McpClients.ClaudeCode, Docs.Server));
        Assert.Equal("codex mcp add outlookai -- \"" + Docs.Server + "\"", McpClientRegistrar.ManualAddCommand(McpClients.Codex, Docs.Server));
        Assert.Equal("claude mcp remove outlookai --scope user", McpClientRegistrar.ManualRemoveCommand(McpClients.ClaudeCode));
        Assert.Equal("codex mcp remove outlookai", McpClientRegistrar.ManualRemoveCommand(McpClients.Codex));
    }

    // ===== What each answer to a write comes to =====

    [Theory]
    [InlineData("claude-code", "Claude Code", "A Claude Code session already open")]
    [InlineData("codex", "Codex", "A conversation already open in Codex")]
    public void AnAbsentEntryIsAdded_AndTheSentenceIsTheAppsOwn(string client, string app, string session)
    {
        RegisterAiResult result = Result(Docs.Change("register", "added", Docs.Entry("absent"), Docs.Entry("ours", Docs.Server), client: client), client);

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(client, McpClientPass.Install, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Equal("added", report.Action);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Equal(Docs.Server, report.Command);
        Assert.StartsWith("Registered OutlookAI's mail server in " + app + " for this user", report.Detail, StringComparison.Ordinal);
        Assert.Contains(session, report.Detail, StringComparison.Ordinal);
        Assert.Equal(Now, report.Utc);
    }

    [Fact]
    public void AnEntryOfOursNamingAnotherFileIsPointedAtThisOne()
    {
        const string old = "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe";
        RegisterAiResult result = Result(Docs.Change("register", "replaced", Docs.Entry("ours-stale", old), Docs.Entry("ours", Docs.Server), client: "claude-code"), "claude-code");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.ClaudeCode, McpClientPass.Launch, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Contains(old, report.Detail, StringComparison.Ordinal);
        Assert.Contains("it now points at '" + Docs.Server + "'", report.Detail, StringComparison.Ordinal);
    }

    /// <summary>RegisterAI 0.4.0's word for a write of Codex's settings alone, which 0.3.0's reader would have called a failure.</summary>
    [Fact]
    public void AWriteOfCodexsSettingsAloneIsItsOwnOutcome()
    {
        RegisterAiResult result = Result(Docs.Change("register", "updated", Docs.Entry("ours", Docs.Server, Docs.CodexKeys(null)), Docs.Entry("ours", Docs.Server, Docs.CodexKeys("approve")), version: "0.4.0"), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Settings, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.SettingsUpdated, report.Outcome);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Contains("only its settings were brought to OutlookAI Settings'", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void ASettingThatDidNotTakeIsSaid_AndTheEntryStands()
    {
        RegisterAiResult result = Result(Docs.Change("register", "added", Docs.Entry("absent"), Docs.Entry("ours", Docs.Server), advice: new[] { RegisterAiCodexOptions.SettingsNotSetAdvice }, version: "0.4.0"), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Install, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Contains("Text for " + RegisterAiCodexOptions.SettingsNotSetAdvice + ".", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEntryOfOursNamingThisInstallIsLeftExactlyAsItIs()
    {
        RegisterAiResult result = Result(Docs.Change("register", "none", Docs.Entry("ours", Docs.Server), Docs.Entry("ours", Docs.Server)), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Update, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.AlreadyRegistered, report.Outcome);
        Assert.Contains("left exactly as it is", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEntryOutlookAIDidNotWriteIsRefused_AndThePersonIsToldHowToReplaceIt()
    {
        const string wrapper = @"C:\Tools\outlookai-wrapper.exe";
        RegisterAiResult result = Result(Docs.Change("register", "refused-foreign", Docs.Entry("foreign", wrapper), Docs.Entry("foreign", wrapper), exitCode: 3, client: "claude-code"), "claude-code");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.ClaudeCode, McpClientPass.Install, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Refused, report.Outcome);
        Assert.False(report.IsWhatWasAskedFor);
        Assert.Contains(wrapper, report.Detail, StringComparison.Ordinal);
        Assert.Contains("never adopts, overwrites or removes", report.Detail, StringComparison.Ordinal);
        Assert.Contains(McpClientRegistrar.ManualRemoveCommand(McpClients.ClaudeCode), report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AConfigurationThatCannotBeReadIsRefused()
    {
        RegisterAiResult result = Result(Docs.Change("register", "refused-unreadable", Docs.Entry("unreadable"), Docs.Entry("unreadable"), exitCode: 4,
            error: "codex mcp list --json exited 1: failed to load configuration."), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Update, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Refused, report.Outcome);
        Assert.Contains("failed to load configuration", report.Detail, StringComparison.Ordinal);
        Assert.Contains("changes nothing it could not read", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAppThatIsNotThereIsWhatWasAskedFor_AndTheNextStartRegistersIt()
    {
        RegisterAiResult result = Result(Docs.Change("register", "client-not-found", Docs.Entry("unknown"), Docs.Entry("unknown"), exitCode: 5, clientFound: false), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Install, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.ClientNotFound, report.Outcome);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Contains("at the first Outlook start after it is installed", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailedWriteSaysWhatTheAppSaid_AndTheLineThatAddsItByHand()
    {
        RegisterAiResult result = Result(Docs.Change("register", "failed", Docs.Entry("absent"), Docs.Entry("absent"), exitCode: 1,
            error: "The entry did not read back as written.", said: "Error: permission denied"), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Install, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Failed, report.Outcome);
        Assert.Contains("did not read back as written", report.Detail, StringComparison.Ordinal);
        Assert.Contains("What Codex printed: Error: permission denied", report.Detail, StringComparison.Ordinal);
        Assert.Contains("codex mcp add outlookai -- '" + Docs.Server + "'", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void ARunThatGaveNoAnswerIsAFailure_WithTheLineToRunByHand()
    {
        var tool = new FakeRegisterAi(new RegisterAiRun(null, "", "", true, null));

        McpClientPassReport adding = McpClientRegistrar.NoAnswer(McpClients.ClaudeCode, McpClientPass.Launch, false, tool, "it did not answer in time", Docs.Server, Now);
        McpClientPassReport removing = McpClientRegistrar.NoAnswer(McpClients.Codex, McpClientPass.Uninstall, true, tool, "it did not answer in time", Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Failed, adding.Outcome);
        Assert.Contains("claude mcp add outlookai --scope user", adding.Detail, StringComparison.Ordinal);
        Assert.Equal(McpClientOutcome.Failed, removing.Outcome);
        Assert.Contains("codex mcp remove outlookai", removing.Detail, StringComparison.Ordinal);
    }

    // ===== What each answer to a removal comes to =====

    [Fact]
    public void ARemovalTakesOnlyAnEntryOfOurs()
    {
        RegisterAiResult removed = Result(Docs.Change("unregister", "removed", Docs.Entry("ours", Docs.Server), Docs.Entry("absent"), client: "claude-code"), "claude-code");
        RegisterAiResult nothing = Result(Docs.Change("unregister", "none", Docs.Entry("absent"), Docs.Entry("absent")), "codex");
        RegisterAiResult foreign = Result(Docs.Change("unregister", "refused-foreign", Docs.Entry("foreign", @"C:\Tools\x.exe"), Docs.Entry("foreign", @"C:\Tools\x.exe"), exitCode: 3), "codex");

        McpClientPassReport gone = McpClientRegistrar.RemovalReport(McpClients.ClaudeCode, McpClientPass.Settings, removed, Docs.Server, Now);
        Assert.Equal(McpClientOutcome.Unregistered, gone.Outcome);
        Assert.Contains("It stays out while OutlookAI Settings say so.", gone.Detail, StringComparison.Ordinal);
        Assert.DoesNotContain("stays out", McpClientRegistrar.RemovalReport(McpClients.ClaudeCode, McpClientPass.Uninstall, removed, Docs.Server, Now).Detail, StringComparison.Ordinal);

        Assert.Equal(McpClientOutcome.NothingToUnregister, McpClientRegistrar.RemovalReport(McpClients.Codex, McpClientPass.Uninstall, nothing, Docs.Server, Now).Outcome);

        McpClientPassReport left = McpClientRegistrar.RemovalReport(McpClients.Codex, McpClientPass.Settings, foreign, Docs.Server, Now);
        Assert.Equal(McpClientOutcome.Refused, left.Outcome);
        Assert.Contains("left as it is", left.Detail, StringComparison.Ordinal);
    }

    // ===== Reading every app's entry =====

    [Fact]
    public void StatusReadsEveryAppsEntry_AndTheVersionRegisterAiGave()
    {
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Status(
            Docs.Entry("ours", "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe"),
            Docs.Entry("foreign", @"C:\Tools\outlookai-wrapper.exe"))));

        McpClientStatusReading reading = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool);

        Assert.True(reading.Answered);
        Assert.Null(reading.Problem);
        Assert.Equal("0.3.0", reading.Version);
        Assert.False(reading.TakesCodexOptions);
        Assert.Equal(McpClientRegistrar.StatusArguments(Docs.InstallDir), Assert.Single(tool.Calls));
        Assert.Equal(McpClientRegistrar.StatusWait, Assert.Single(tool.Waits));
        Assert.Equal(new[] { "claude-code", "codex" }, reading.Readings.Select(r => r.Client));
        Assert.Equal("ours", reading.For(McpClients.ClaudeCode)!.State);
        McpClientReading codex = reading.For(McpClients.Codex)!;
        Assert.Equal("foreign", codex.State);
        Assert.Equal(Docs.CodexPath, codex.ClientPath);
        Assert.Null(codex.CodexToolApproval);
        Assert.Contains("did not write", McpClientRegistrar.Describe(codex), StringComparison.Ordinal);
    }

    [Fact]
    public void ARegisterAiThatReadsCodexsSettingsHasTheApprovalLineRead()
    {
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Status(Docs.Entry("absent"), Docs.Entry("ours", Docs.Server, Docs.CodexKeys("approve", 60, 300)), version: "0.4.0")));

        McpClientStatusReading reading = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool);

        Assert.Equal("0.4.0", reading.Version);
        Assert.True(reading.TakesCodexOptions);
        Assert.Equal("approve", reading.For(McpClients.Codex)!.CodexToolApproval);
        Assert.Null(reading.For(McpClients.ClaudeCode)!.CodexToolApproval);
    }

    /// <summary>
    /// A RegisterAI that sets Codex's options writes the member <c>codex</c> on every result, null or not
    /// (RegisterAI's 4f9b5e7), and 0.3.0 never does: that, more than a release number not yet chosen,
    /// tells which RegisterAI may be given them.
    /// </summary>
    [Fact]
    public void ARegisterAiThatTakesCodexsOptionsIsToldByTheMemberItWrites()
    {
        static RegisterAiDocument Read(string document)
        {
            Assert.True(RegisterAiDocument.TryRead(Docs.Ran(document), out RegisterAiDocument? read, out string problem), problem);
            return read!;
        }

        RegisterAiDocument old = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent")));
        RegisterAiDocument numberedOddly = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent"), version: "0.3.1", codexMembers: true));
        RegisterAiDocument write = Read(Docs.Change("register", "added", Docs.Entry("absent"), Docs.Entry("ours", Docs.Server, Docs.CodexKeys(null)), version: "0.4.0"));

        Assert.False(old.CarriesCodexSettings);
        Assert.False(RegisterAiCodexOptions.TakenBy(old));
        Assert.True(numberedOddly.CarriesCodexSettings);
        Assert.True(RegisterAiCodexOptions.TakenBy(numberedOddly));
        Assert.True(write.CarriesCodexSettings);
        Assert.False(RegisterAiCodexOptions.TakenBy(null));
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
        Assert.Null(McpClientPassReport.ParsePass("settings_register"));
    }

    /// <summary>
    /// outlook_health surfaces these words verbatim as registration.registerAi.lastPasses[].outcome and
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
