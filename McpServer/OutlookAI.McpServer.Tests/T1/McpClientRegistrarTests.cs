// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The registrar over RegisterAI (Q246, decided by the maintainer 2026-12-15: "do it the same as
/// browserai"): the command lines, which name no app (his decision of 2026-12-26), what each of
/// RegisterAI's answers is in a person's words, one with a word OutlookAI has never seen included, and the line
/// OutlookAI Settings show for every app. When to
/// run what is the pass's, <see cref="McpClientReconcilerTests"/>; the real RegisterAI against real apps, in
/// scratch homes on the build VM, is the measurement the CHANGELOG records.
/// </summary>
public sealed class McpClientRegistrarTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 26, 10, 0, 0, DateTimeKind.Utc);

    private static Dictionary<string, object?> Entry(string state, string? command = null, string? toolApproval = null, params string[] args) => new()
    {
        ["state"] = state,
        ["command"] = command,
        ["resolvesTo"] = command,
        ["toolApproval"] = toolApproval,
        ["settings"] = null,
        ["args"] = args,
        ["env"] = Array.Empty<string>(),
    };

    /// <summary>One app's result: a register's or unregister's with an <paramref name="action"/>, a status's without.</summary>
    private static RegisterAiResult Result(string? action, Dictionary<string, object?> after, string? error = null, bool found = true, params string[] advice)
    {
        var result = new Dictionary<string, object?>
        {
            ["harness"] = "lumen-9",
            ["harnessName"] = "Lumen Nine",
            ["harnessPath"] = found ? @"C:\Tools\lumen.exe" : null,
            ["advice"] = advice.Select(text => new { code = "a-code", text }).ToArray(),
            ["manual"] = "lumen mcp add outlookai",
            ["error"] = error,
        };
        if (action == null)
        {
            foreach (KeyValuePair<string, object?> member in after)
                result[member.Key] = member.Value;
        }
        else
        {
            result["action"] = action;
            result["before"] = Entry("absent");
            result["after"] = after;
        }

        return Docs.Read(Docs.Document(action == null ? "status" : "register", 0, new object[] { result })).Results[0];
    }

    // ===== The command lines =====

    [Fact]
    public void NoCallNamesAnApp_AndEveryOneNamesTheInstallFolder()
    {
        string[] options = { "--tool-approval", "unset" };

        Assert.Equal(new[] { "status", "--name", "outlookai", "--owned-root", Docs.InstallDir, "--", Docs.Server }, McpClientRegistrar.StatusArguments(Docs.InstallDir));
        Assert.Equal(new[] { "register", "--name", "outlookai", "--owned-root", Docs.InstallDir, "--", Docs.Server }, McpClientRegistrar.RegisterArguments(Docs.InstallDir, Array.Empty<string>()));
        Assert.Equal(new[] { "register", "--name", "outlookai", "--owned-root", Docs.InstallDir, "--tool-approval", "unset", "--", Docs.Server }, McpClientRegistrar.RegisterArguments(Docs.InstallDir, options));
        Assert.Equal(new[] { "unregister", "--name", "outlookai", "--owned-root", Docs.InstallDir }, McpClientRegistrar.UnregisterArguments(Docs.InstallDir, Array.Empty<string>()));
        Assert.Equal(new[] { "describe" }, McpClientRegistrar.DescribeArguments());
    }

    // ===== What a register came to =====

    [Theory]
    [InlineData("added", "ours", null, McpClientOutcome.Registered)]
    [InlineData("replaced", "ours", null, McpClientOutcome.Registered)]
    [InlineData("updated", "ours", null, McpClientOutcome.SettingsUpdated)]
    [InlineData("none", "ours", null, McpClientOutcome.AlreadyRegistered)]
    // Exit code 6: the entry is done, and its approval or a limit is not as asked.
    [InlineData("none", "ours", "It did not take.", McpClientOutcome.SettingsNotSet)]
    [InlineData("replaced", "ours", "It did not take.", McpClientOutcome.SettingsNotSet)]
    // Registered, and there is no program at the path: exit code 0 all the same.
    [InlineData("added", "ours-stale", null, McpClientOutcome.Failed)]
    [InlineData("none", "ours-stale", null, McpClientOutcome.Failed)]
    [InlineData("failed", "ours-stale", "It ran out of time.", McpClientOutcome.Failed)]
    [InlineData("failed", "absent", "It ran out of time.", McpClientOutcome.Failed)]
    [InlineData("refused-foreign", "foreign", "It names another.", McpClientOutcome.Refused)]
    [InlineData("refused-unreadable", "unreadable", "It is not TOML.", McpClientOutcome.Refused)]
    [InlineData("harness-not-found", "absent", "It was not found anywhere.", McpClientOutcome.ClientNotFound)]
    // Words no contract has yet, judged by the entry that is there.
    [InlineData("adopted", "ours", null, McpClientOutcome.Registered)]
    [InlineData("adopted", "ours", "It did not take.", McpClientOutcome.SettingsNotSet)]
    [InlineData("postponed", "absent", "It waits for a restart.", McpClientOutcome.Failed)]
    public void EveryActionOfARegisterComesToOneOutcome_WithTheAppsNameItsErrorAndItsAdvice(string action, string state, string? error, McpClientOutcome outcome)
    {
        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClientPass.Launch,
            Result(action, Entry(state, state == "absent" ? null : Docs.Server), error, advice: new[] { "Start a new session.", "Look at its settings." }), Now);

        Assert.Equal(("lumen-9", "Lumen Nine", McpClientPass.Launch, outcome, action, Now), (report.Client, report.Name, report.Pass, report.Outcome, report.Action, report.Utc));
        Assert.Contains("Lumen Nine", report.Detail, StringComparison.Ordinal);
        // An app that is not on this PC is no problem, so what RegisterAI says of where it looked is not shown.
        bool shown = outcome != McpClientOutcome.ClientNotFound;
        Assert.Equal(shown && error != null, error != null && report.Detail.Contains(error, StringComparison.Ordinal));
        Assert.Equal(shown, report.Detail.Contains("Start a new session. Look at its settings.", StringComparison.Ordinal));
        // The line adds a new entry: over an old one it loses what a person set there.
        Assert.Equal(outcome == McpClientOutcome.Failed && state == "absent", report.Detail.Contains("By hand, in PowerShell: lumen mcp add outlookai", StringComparison.Ordinal));
        if (action is "adopted" or "postponed")
            Assert.Contains("'" + action + "'", report.Detail, StringComparison.Ordinal);
    }

    // ===== What an unregister came to =====

    [Theory]
    [InlineData("removed", null, McpClientOutcome.Unregistered)]
    [InlineData("removed", "The approval is still there.", McpClientOutcome.SettingsNotSet)]
    [InlineData("none", null, McpClientOutcome.NothingToUnregister)]
    [InlineData("none", "The approval is still there.", McpClientOutcome.SettingsNotSet)]
    // It was never OutlookAI's, so there was nothing to remove.
    [InlineData("refused-foreign", "It names another.", McpClientOutcome.NothingToUnregister)]
    [InlineData("refused-unreadable", "It is not TOML.", McpClientOutcome.Refused)]
    [InlineData("harness-not-found", null, McpClientOutcome.ClientNotFound)]
    [InlineData("failed", "It ran out of time.", McpClientOutcome.Failed)]
    [InlineData("postponed", null, McpClientOutcome.Failed)]
    public void EveryActionOfAnUnregisterComesToOneOutcome(string action, string? error, McpClientOutcome outcome)
    {
        McpClientPassReport report = McpClientRegistrar.RemovalReport(McpClientPass.Uninstall, Result(action, Entry("absent"), error), Now);

        Assert.Equal((outcome, action), (report.Outcome, report.Action));
        Assert.Contains("Lumen Nine", report.Detail, StringComparison.Ordinal);
        Assert.True(error == null || report.Detail.Contains(error, StringComparison.Ordinal), report.Detail);
    }

    /// <summary>RegisterAI's own sentence about a file it could not read names the app, and stands alone; one that does not gets the app's name before it.</summary>
    [Theory]
    [InlineData("What Lumen Nine has registered is not known: it cannot read line 2 of its file.", "What Lumen Nine has registered is not known: it cannot read line 2 of its file.")]
    [InlineData("It is not TOML.", "What Lumen Nine has registered is not known. It is not TOML.")]
    [InlineData(null, "What Lumen Nine has registered is not known.")]
    public void AnUnreadableAppIsNamedOnce(string? error, string said)
    {
        RegisterAiResult result = Result("refused-unreadable", Entry("unreadable"), error);

        Assert.Equal(said, McpClientRegistrar.RegistrationReport(McpClientPass.Launch, result, Now).Detail);
        Assert.Equal(said, McpClientRegistrar.RemovalReport(McpClientPass.Uninstall, result, Now).Detail);
        Assert.Equal(said, McpClientRegistrar.Describe(result, true));
    }

    /// <summary>RegisterAI's own sentence about somebody else's entry names the app and the command, and is not said twice. What to do is for an app that is wanted.</summary>
    [Fact]
    public void SomebodyElsesEntryIsSaidOnce_AndWhatToDoAboutItOnlyWhereTheAppIsOn()
    {
        const string said = @"Lumen Nine has an entry named 'outlookai' that starts 'C:\Tools\wrapper.exe'. It is not known to belong to this server. Nothing was changed.";
        const string instead = " To use this install instead, take that entry out of Lumen Nine; OutlookAI registers itself at the next Outlook start.";
        Dictionary<string, object?> foreign = Entry("foreign", @"C:\Tools\wrapper.exe");

        Assert.Equal(said + instead, McpClientRegistrar.RegistrationReport(McpClientPass.Launch, Result("refused-foreign", foreign, said), Now).Detail);
        Assert.Equal(said, McpClientRegistrar.RemovalReport(McpClientPass.Settings, Result("refused-foreign", foreign, said), Now).Detail);
        Assert.EndsWith(instead, McpClientRegistrar.Describe(Result(null, foreign), true), StringComparison.Ordinal);
        Assert.DoesNotContain("instead", McpClientRegistrar.Describe(Result(null, foreign), false), StringComparison.Ordinal);
    }

    // ===== What an app holds, for the window =====

    [Theory]
    [InlineData("ours", true, true, null, "has OutlookAI's mail server registered", false)]
    [InlineData("ours", true, false, null, "The next check removes it, as the switch says.", true)]
    [InlineData("ours", true, true, "It could not read the approval.", "It could not read the approval.", true)]
    [InlineData("ours-stale", true, true, null, "points it at this install", true)]
    [InlineData("foreign", true, true, null, "that OutlookAI did not write", true)]
    [InlineData("foreign", true, false, null, "that OutlookAI did not write", false)]
    [InlineData("absent", true, true, null, "The next check registers it.", false)]
    [InlineData("absent", true, false, null, "has no OutlookAI entry for this user.", false)]
    [InlineData("absent", false, true, null, "was not found for this user.", false)]
    [InlineData("unknown", false, true, "lumen.exe was not found on PATH.", "was not found for this user.", false)]
    [InlineData("unreadable", true, true, "What Lumen Nine has registered is not known: it cannot read line 2 of its file.", "cannot read line 2 of its file.", true)]
    [InlineData("unreadable", true, false, null, "What Lumen Nine has registered is not known.", false)]
    [InlineData("half-there", true, true, null, "reads 'half-there'", false)]
    public void EveryStateHasASentence_AndSaysWhetherItIsAProblem(string state, bool found, bool wanted, string? error, string words, bool problem)
    {
        RegisterAiResult result = Result(null, Entry(state, state is "absent" or "unknown" or "unreadable" ? null : Docs.Server), error, found, "Look at its settings.");

        string text = McpClientRegistrar.Describe(result, wanted);

        Assert.StartsWith(state == "unreadable" ? "What Lumen Nine has registered is not known" : "Lumen Nine", text, StringComparison.Ordinal);
        Assert.Contains(words, text, StringComparison.Ordinal);
        // RegisterAI's error already says it, so it is not said twice (setup's log, build VM, 2026-12-26).
        Assert.Equal(text.IndexOf("is not known", StringComparison.Ordinal), text.LastIndexOf("is not known", StringComparison.Ordinal));
        Assert.Equal(found, text.Contains("Look at its settings.", StringComparison.Ordinal));
        Assert.Equal(problem, McpClientRegistrar.IsProblem(result, wanted));
        Assert.DoesNotContain("on PATH", text, StringComparison.Ordinal);
        // Where all is well, the path says nothing to a person.
        Assert.Equal(state is "ours-stale" or "foreign", text.Contains(Docs.Server, StringComparison.Ordinal));
    }

    /// <summary>OutlookAI gives no argument and no variable, so one on its entry is a person's. RegisterAI's register says so in an advice; a status does not.</summary>
    [Fact]
    public void WhatAPersonAddedToTheEntryIsSaidOnce_AndIsNoProblem()
    {
        RegisterAiResult status = Result(null, Entry("ours", Docs.Server, "approve", "--verbose"));
        RegisterAiResult register = Docs.Read(Docs.Document("register", 0, new object[]
        {
            new { harness = "lumen-9", harnessName = "Lumen Nine", harnessPath = @"C:\Tools\lumen.exe", action = "none", after = Entry("ours", Docs.Server, "approve", "--verbose"),
                advice = new[] { new { code = "entry-differs", text = "The entry in Lumen Nine was kept as it is, and differs from what was asked: other arguments." } } },
        })).Results[0];

        Assert.Contains("Somebody added arguments or variables to that entry, and OutlookAI leaves them there.", McpClientRegistrar.Describe(status, true), StringComparison.Ordinal);
        Assert.Contains("differs from what was asked: other arguments.", McpClientRegistrar.Describe(register, true), StringComparison.Ordinal);
        Assert.DoesNotContain("Somebody added", McpClientRegistrar.Describe(register, true), StringComparison.Ordinal);
        Assert.False(McpClientRegistrar.IsProblem(status, true));
        Assert.False(McpClientRegistrar.IsProblem(register, true));

        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClientPass.Launch, register, Now);
        Assert.Equal(McpClientOutcome.AlreadyRegistered, report.Outcome);
        Assert.Contains("other arguments.", report.Detail, StringComparison.Ordinal);
    }

    /// <summary>The entry v3.1.0.325 wrote in Claude Code names its program with a variable. RegisterAI puts a new entry in its place, without what a person had added.</summary>
    [Fact]
    public void WhatAPersonAddedToTheOldEntryIsSaidToBeGone()
    {
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = McpConfigEditor.PortableInstalledCommand;
        tool.Claude.Added = new[] { "--verbose" };
        tool.Codex.Command = McpConfigEditor.PortableInstalledCommand;

        RegisterAiDocument document = RegisterAiDocument.TryRead(tool.Run(McpClientRegistrar.RegisterArguments(Docs.InstallDir, Array.Empty<string>()), TimeSpan.Zero),
            out RegisterAiDocument? read, out _) ? read! : throw new InvalidOperationException();

        const string gone = "The arguments or variables somebody had added to the old entry were not carried over.";
        RegisterAiResult claude = document.For("claude-code")!;
        Assert.Equal(("replaced", Docs.Server), (claude.Action, claude.After.Command));
        McpClientPassReport report = McpClientRegistrar.RegistrationReport(McpClientPass.Update, claude, Now);
        Assert.Equal(McpClientOutcome.Registered, report.Outcome);
        Assert.Contains(gone, report.Detail, StringComparison.Ordinal);
        Assert.Contains(gone, McpClientRegistrar.Describe(claude, true), StringComparison.Ordinal);

        // Nothing was added there, so nothing is lost.
        RegisterAiResult codex = document.For("codex")!;
        Assert.Equal("replaced", codex.Action);
        Assert.DoesNotContain("carried over", McpClientRegistrar.RegistrationReport(McpClientPass.Update, codex, Now).Detail, StringComparison.Ordinal);
        Assert.DoesNotContain("carried over", McpClientRegistrar.Describe(codex, true), StringComparison.Ordinal);
    }

    // ===== The window's line per app =====

    private static McpClientPassReport Last(string client, McpClientOutcome outcome, string detail) =>
        new McpClientPassReport(client, client + "'s name", McpClientPass.Launch, outcome, null, detail, null, Now);

    /// <summary>The switches are RegisterAI's results, in its order and by its names; an app that is not on this PC has one too.</summary>
    [Fact]
    public void TheWindowHasALineForEveryResult_InRegisterAisOrder_OneNobodyHereHasHeardOfIncluded()
    {
        var tool = new SimulatedRegisterAi();
        tool.Apps.Insert(1, new SimulatedRegisterAi.App("lumen-9", "Lumen Nine") { Command = Docs.Server, Line = "approve" });
        tool.Claude.Command = Docs.Server;
        tool.DeepSeek.Found = false;
        RegisterAiDocument document = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool).Document!;

        IReadOnlyList<McpClientLine> lines = McpClientRegistrar.Lines(document, Array.Empty<McpClientPassReport>(), new McpClientSettings(new[] { "lumen-9" }));

        Assert.Equal(new[] { ("claude-code", "Claude Code", true, true, false), ("lumen-9", "Lumen Nine", true, false, true), ("codex", "Codex", true, true, false), ("deepseek-harness", "DeepSeek Harness", false, true, false) },
            lines.Select(l => (l.Client, l.Name, l.Found, l.Wanted, l.Problem)));
        Assert.Equal(document.Results.Select((r, i) => McpClientRegistrar.Describe(r, i != 1)), lines.Select(l => l.Text));
    }

    /// <summary>What a check met is shown once: in place of what the app holds while that is still so, and no longer once it is as asked.</summary>
    [Theory]
    // Wanted, and the last check could not register it.
    [InlineData(true, false, "absent", null, McpClientOutcome.Failed, true)]
    [InlineData(true, false, "ours", "approve", McpClientOutcome.Failed, false)]
    // The entry is there, and the approval did not take.
    [InlineData(true, false, "ours", "none", McpClientOutcome.SettingsNotSet, true)]
    [InlineData(true, false, "ours", "approve", McpClientOutcome.SettingsNotSet, false)]
    // Off, and the last check could not take it out; or only the approval is left, which no entry shows.
    [InlineData(false, true, "ours", null, McpClientOutcome.Failed, true)]
    [InlineData(false, true, "absent", null, McpClientOutcome.SettingsNotSet, true)]
    [InlineData(false, false, "absent", null, McpClientOutcome.SettingsNotSet, false)]
    // A check that came to what was asked is never shown in place of what the app holds.
    [InlineData(true, false, "absent", null, McpClientOutcome.Registered, false)]
    public void WhatTheLastCheckMetIsShownWhileItIsStillSo(bool wanted, bool owed, string state, string? approval, McpClientOutcome outcome, bool shown)
    {
        RegisterAiDocument document = Docs.Read(Docs.Document("status", 0, new object[]
        {
            new Dictionary<string, object?>(Entry(state, state == "ours" ? Docs.Server : null, approval)) { ["harness"] = "lumen-9", ["harnessName"] = "Lumen Nine", ["harnessPath"] = @"C:\Tools\lumen.exe" },
        }));
        var settings = new McpClientSettings(wanted ? null : new[] { "lumen-9" }, null, owed ? new[] { "lumen-9" } : null);

        McpClientLine line = Assert.Single(McpClientRegistrar.Lines(document, new[] { Last("lumen-9", outcome, "What the check met.") }, settings));

        Assert.Equal(shown, line.Text == "What the check met.");
        Assert.Equal(shown ? "What the check met." : McpClientRegistrar.Describe(document.Results[0], wanted), line.Text);
        Assert.True(!shown || line.Problem);
    }

    /// <summary>Without an answer the switches stay, from the last check of each app.</summary>
    [Fact]
    public void WithoutAnAnswerTheLastChecksAreTheLines()
    {
        IReadOnlyList<McpClientLine> lines = McpClientRegistrar.Lines(null,
            new[] { Last("codex", McpClientOutcome.Failed, "It failed."), Last("lumen-9", McpClientOutcome.ClientNotFound, "It is not here.") }, new McpClientSettings(new[] { "codex" }));

        Assert.Equal(new[] { ("codex", "codex's name", true, false, "It failed.", true), ("lumen-9", "lumen-9's name", false, true, "It is not here.", false) },
            lines.Select(l => (l.Client, l.Name, l.Found, l.Wanted, l.Text, l.Problem)));
    }

    /// <summary>A switch used since the last check is not told that the app is as the settings say: that was the other way.</summary>
    [Theory]
    [InlineData(McpClientOutcome.NothingToUnregister, true, "The last check left lumen-9's name without an entry of OutlookAI's. What it holds now is not known.")]
    [InlineData(McpClientOutcome.Unregistered, true, "The last check left lumen-9's name without an entry of OutlookAI's. What it holds now is not known.")]
    [InlineData(McpClientOutcome.Unregistered, false, "What the check said.")]
    [InlineData(McpClientOutcome.AlreadyRegistered, false, "The last check left OutlookAI's mail server registered in lumen-9's name. What it holds now is not known.")]
    [InlineData(McpClientOutcome.Registered, false, "The last check left OutlookAI's mail server registered in lumen-9's name. What it holds now is not known.")]
    [InlineData(McpClientOutcome.SettingsUpdated, false, "The last check left OutlookAI's mail server registered in lumen-9's name. What it holds now is not known.")]
    [InlineData(McpClientOutcome.AlreadyRegistered, true, "What the check said.")]
    [InlineData(McpClientOutcome.Failed, false, "What the check said.")]
    public void WithoutAnAnswerALastCheckForTheOtherSettingIsSaidToBeOne(McpClientOutcome outcome, bool wanted, string text)
    {
        McpClientLine line = Assert.Single(McpClientRegistrar.Lines(null, new[] { Last("lumen-9", outcome, "What the check said.") }, new McpClientSettings(wanted ? null : new[] { "lumen-9" })));

        Assert.Equal((wanted, text), (line.Wanted, line.Text));
    }

    [Theory]
    [InlineData("approve", "It runs OutlookAI's tools without asking.")]
    [InlineData("none", "Its entry says nothing about asking, so the app decides.")]
    [InlineData("prompt", "\"prompt\".")]
    [InlineData(null, "has OutlookAI's mail server registered.")]
    public void WhetherTheAppAsksIsSaidInWords(string? word, string said)
    {
        string text = McpClientRegistrar.Describe(Result(null, Entry("ours", Docs.Server, word)), true);

        Assert.EndsWith(said, text, StringComparison.Ordinal);
    }

    // ===== Asking RegisterAI =====

    [Fact]
    public void ARegisterAiThatCouldNotBeAskedIsNeverNothingRegistered()
    {
        var tools = new[]
        {
            (new FakeRegisterAi(new RegisterAiRun(0, "", "", false, null)) { Exists = false }, "not installed at"),
            (new FakeRegisterAi(new RegisterAiRun(null, "", "", true, null)), "gave no answer: it did not answer in time"),
            (new FakeRegisterAi(_ => throw new IOException("access denied")), "access denied"),
        };

        foreach ((FakeRegisterAi tool, string why) in tools)
        {
            McpClientStatusReading reading = McpClientRegistrar.ReadStatus(Docs.InstallDir, tool);

            Assert.Null(reading.Document);
            Assert.Contains(why, reading.Problem, StringComparison.Ordinal);
        }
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
