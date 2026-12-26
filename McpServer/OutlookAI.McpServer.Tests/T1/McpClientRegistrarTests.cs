using OutlookAI.Core.AddIn;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The registrar over RegisterAI (Q246, decided by the maintainer 2026-12-15: "do it the same as
/// browserai"): the command lines, which name no app (his decision of 2026-12-26), and what each of
/// RegisterAI's answers is in a person's words, one with a word OutlookAI has never seen included. When to
/// run what is the pass's, <see cref="McpClientReconcilerTests"/>; the real RegisterAI against real apps, in
/// scratch homes on the build VM, is the measurement the CHANGELOG records.
/// </summary>
public sealed class McpClientRegistrarTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 26, 10, 0, 0, DateTimeKind.Utc);

    private static Dictionary<string, object?> Entry(string state, string? command = null, string? toolApproval = null) => new()
    {
        ["state"] = state,
        ["command"] = command,
        ["resolvesTo"] = command,
        ["toolApproval"] = toolApproval,
        ["settings"] = null,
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
        Assert.Equal(outcome == McpClientOutcome.Failed, report.Detail.Contains("By hand, in PowerShell: lumen mcp add outlookai", StringComparison.Ordinal));
        if (action is "adopted" or "postponed")
            Assert.Contains("'" + action + "'", report.Detail, StringComparison.Ordinal);
    }

    // ===== What an unregister came to =====

    [Theory]
    [InlineData("removed", null, McpClientOutcome.Unregistered)]
    [InlineData("removed", "The approval is still there.", McpClientOutcome.SettingsNotSet)]
    [InlineData("none", null, McpClientOutcome.NothingToUnregister)]
    [InlineData("refused-foreign", "It names another.", McpClientOutcome.Refused)]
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

    // ===== What an app holds, for the window =====

    [Theory]
    [InlineData("ours", true, true, null, "has OutlookAI's mail server registered", false)]
    [InlineData("ours", true, false, null, "The next check removes it, as the switch says.", true)]
    [InlineData("ours", true, true, "It could not read the approval.", "It could not read the approval.", true)]
    [InlineData("ours-stale", true, true, null, "points it at this install", true)]
    [InlineData("foreign", true, true, null, "that OutlookAI did not write", true)]
    [InlineData("absent", true, true, null, "The next check registers it.", false)]
    [InlineData("absent", true, false, null, "has no OutlookAI entry for this user.", false)]
    [InlineData("absent", false, true, null, "was not found for this user.", false)]
    [InlineData("unknown", false, true, "lumen.exe was not found on the PATH.", "was not found for this user.", false)]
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
        Assert.DoesNotContain("on the PATH", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("approve", "It runs OutlookAI's tools without asking.")]
    [InlineData("none", "Its entry says nothing about asking, so the app decides.")]
    [InlineData("prompt", "\"prompt\"")]
    [InlineData(null, null)]
    public void WhetherTheAppAsksIsSaidInWords(string? word, string? said)
    {
        string text = McpClientRegistrar.Describe(Result(null, Entry("ours", Docs.Server, word)), true);

        Assert.EndsWith(said == null ? Docs.Server + "." : said + (word == "prompt" ? "." : ""), text, StringComparison.Ordinal);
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
            Assert.Equal(Docs.Tool, reading.RegisterAi);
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
