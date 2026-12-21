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
/// real RegisterAI against real clients, in scratch homes, is the measurement the CHANGELOG records: 0.3.0
/// on 2026-12-15, 0.4.0 on 2026-12-21.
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

    /// <summary>
    /// The options go before the "--" on any app's line: RegisterAI 0.4.0 takes <c>--tool-approval</c> for every
    /// client, and which options an app is given is <see cref="RegisterAiOptions.Arguments"/>'s.
    /// </summary>
    [Theory]
    [InlineData("claude-code")]
    [InlineData("codex")]
    public void TheOptionsGoBeforeTheCommand_OnAnyAppsLine(string client)
    {
        var options = new[] { RegisterAiOptions.ToolApprovalOption, RegisterAiOptions.Unset };

        List<string> line = McpClientRegistrar.RegisterArguments(client, Docs.InstallDir, options);

        int separator = line.IndexOf("--");
        Assert.Equal(RegisterAiOptions.ToolApprovalOption, line[separator - 2]);
        Assert.Equal(RegisterAiOptions.Unset, line[separator - 1]);
        Assert.Equal(Docs.Server, line[separator + 1]);
        Assert.Equal(McpClientRegistrar.RegisterArguments(client, Docs.InstallDir), McpClientRegistrar.RegisterArguments(client, Docs.InstallDir, Array.Empty<string>()));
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

    /// <summary>RegisterAI 0.4.0's word for a write of an entry's settings alone, which 0.3.0's reader would have called a failure.</summary>
    [Fact]
    public void AWriteOfTheSettingsAloneIsItsOwnOutcome()
    {
        RegisterAiResult result = Result(Docs.Change("register", "updated", Docs.Entry("ours", Docs.Server, "none", Docs.CodexKeys(60, 700)), Docs.Entry("ours", Docs.Server, "approve", Docs.CodexKeys(60, 700)), version: Docs.WithOptions), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Settings, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.SettingsUpdated, report.Outcome);
        Assert.True(report.IsWhatWasAskedFor);
        Assert.Contains("only its settings were brought to OutlookAI Settings'", report.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void ASettingThatDidNotTakeIsSaid_AndTheEntryStands()
    {
        RegisterAiResult result = Result(Docs.Change("register", "added", Docs.Entry("absent"), Docs.Entry("ours", Docs.Server, "none", Docs.CodexKeys()), advice: new[] { RegisterAiOptions.SettingsNotSetAdvice }, version: Docs.WithOptions), "codex");

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClients.Codex, McpClientPass.Install, result, Docs.Server, Now);

        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Contains("Text for " + RegisterAiOptions.SettingsNotSetAdvice + ".", report.Detail, StringComparison.Ordinal);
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
        Assert.False(reading.TakesOptions);
        Assert.Equal(McpClientRegistrar.StatusArguments(Docs.InstallDir), Assert.Single(tool.Calls));
        Assert.Equal(McpClientRegistrar.StatusWait, Assert.Single(tool.Waits));
        Assert.Equal(new[] { "claude-code", "codex" }, reading.Readings.Select(r => r.Client));
        Assert.Equal("ours", reading.For(McpClients.ClaudeCode)!.State);
        McpClientReading codex = reading.For(McpClients.Codex)!;
        Assert.Equal("foreign", codex.State);
        Assert.Equal(Docs.CodexPath, codex.ClientPath);
        Assert.Null(codex.ToolApproval);
        Assert.Contains("did not write", McpClientRegistrar.Describe(codex), StringComparison.Ordinal);
    }

    /// <summary>
    /// RegisterAI 0.4.0's word for each entry is read under the member's one name, the same for every app: Codex's
    /// own, and null for Claude Code, which that version does not set - and never Codex's own copy of the word
    /// in its <c>codex</c> object, which says nothing where the entry has no line.
    /// </summary>
    [Fact]
    public void ARegisterAiThatTakesTheOptionsHasEachAppsWordRead()
    {
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Status(Docs.Entry("ours", Docs.Server), Docs.Entry("ours", Docs.Server, "none", Docs.CodexKeys(60, 300)), version: Docs.WithOptions)));

        McpClientStatusReading reading = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool, out RegisterAiDocument? document);

        Assert.Equal("0.4.0", reading.Version);
        Assert.True(reading.TakesOptions);
        Assert.Equal("none", reading.For(McpClients.Codex)!.ToolApproval);
        Assert.Null(reading.For(McpClients.ClaudeCode)!.ToolApproval);
        RegisterAiEntry codex = document!.For(McpClients.Codex)!.Before;
        Assert.Equal((60.0, 300.0), (codex.Codex!.StartupTimeoutSeconds!.Value, codex.Codex.ToolTimeoutSeconds!.Value));
        Assert.Null(codex.Codex.Error);
        Assert.Null(document.For(McpClients.ClaudeCode)!.Before.Codex);
    }

    /// <summary>Codex takes a timeout as a fraction of a second, and RegisterAI gives it as it reads it: a hand-written 900.5 is read, not lost.</summary>
    [Fact]
    public void ATimeoutWithAFractionIsReadAsItIs()
    {
        RegisterAiDocument document = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("ours", Docs.Server, "prompt", Docs.CodexKeys(60.5, 900.5)), version: Docs.WithOptions));

        RegisterAiCodexSettings codex = document.For(McpClients.Codex)!.Before.Codex!;
        Assert.Equal(60.5, codex.StartupTimeoutSeconds);
        Assert.Equal(900.5, codex.ToolTimeoutSeconds);
        Assert.Equal("prompt", document.For(McpClients.Codex)!.Before.ToolApproval);
    }

    /// <summary>
    /// A RegisterAI that takes the options writes the member <c>toolApproval</c> on every status result and
    /// every <c>before</c> and <c>after</c>, null or not, and 0.3.0 never does: that, more than a release
    /// number, tells which RegisterAI may be given them - the 0.4.0 candidate of 2026-12-21 names itself
    /// 0.3.1-alpha.0.4. The build before it, fae2a21, wrote <c>codex</c> alone and has no <c>--tool-approval</c>:
    /// it is given nothing.
    /// </summary>
    [Fact]
    public void ARegisterAiThatTakesTheOptionsIsToldByTheMemberItWrites()
    {
        RegisterAiDocument old = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent")));
        RegisterAiDocument codexOnly = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("ours", Docs.Server, null, Docs.CodexKeys(60, 700)), version: "0.3.1-alpha.0.2", members: RegisterAiMembers.CodexOnly));
        RegisterAiDocument candidate = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent"), version: "0.3.1-alpha.0.4"));
        RegisterAiDocument write = Read(Docs.Change("register", "added", Docs.Entry("absent"), Docs.Entry("ours", Docs.Server, "approve", Docs.CodexKeys()), version: "0.3.1-alpha.0.4"));
        RegisterAiDocument numbered = Read(Docs.Status(Docs.Entry("absent"), Docs.Entry("absent"), version: "0.4.0", members: RegisterAiMembers.None));

        Assert.False(old.CarriesToolApproval);
        Assert.False(RegisterAiOptions.TakenBy(old));
        Assert.False(codexOnly.CarriesToolApproval);
        Assert.False(RegisterAiOptions.TakenBy(codexOnly));
        Assert.True(candidate.CarriesToolApproval);
        Assert.True(RegisterAiOptions.TakenBy(candidate));
        Assert.True(write.CarriesToolApproval);
        Assert.True(RegisterAiOptions.TakenBy(write));
        Assert.True(RegisterAiOptions.TakenBy(numbered));
        Assert.False(RegisterAiOptions.TakenBy(null));
    }

    private static RegisterAiDocument Read(string document)
    {
        Assert.True(RegisterAiDocument.TryRead(Docs.Ran(document), out RegisterAiDocument? read, out string problem), problem);
        return read!;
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
