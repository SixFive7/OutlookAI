using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What OutlookAI keeps each app at (the maintainer's answer of 2026-12-15 to Q250 and Q252: "if enabled
/// ... and by default it is"), read from the stored values, and what it asks RegisterAI for beside the
/// command (<see cref="RegisterAiOptions"/>): one switch for every app, whether it runs OutlookAI's tools
/// without asking (his answers of 2026-12-21 to BrowserAI's questions 231 and 232), and Codex's two
/// timeouts as floors (his answer to Q251).
/// </summary>
public sealed class McpClientSettingsTests
{
    private static readonly McpClientSettings Nobody = McpClientSettingsStore.From(null, null, null, null);

    private static readonly McpClientSettings TurnedOn = McpClientSettingsStore.From(null, null, null, 1);

    private static readonly McpClientSettings TurnedOff = McpClientSettingsStore.From(null, null, null, 0);

    [Theory]
    // Nothing stored: both on.
    [InlineData(null, null, null, true, true)]
    // Each switch as stored.
    [InlineData(0, null, null, false, true)]
    [InlineData(1, null, 0, true, false)]
    // The add-in's old answer to its question: only its "no" carries over, and only while Claude Code's own
    // switch was never set. "Never asked" and "yes" are both on.
    [InlineData(null, 0, null, false, true)]
    [InlineData(null, 1, null, true, true)]
    [InlineData(1, 0, null, true, true)]
    [InlineData(0, 1, null, false, true)]
    // Codex's switch never looks at the old Claude Code answer.
    [InlineData(null, 0, 1, false, true)]
    public void EachAppIsOnUnlessAPersonTurnedItOff(int? claudeCode, int? legacy, int? codex, bool claudeOn, bool codexOn)
    {
        McpClientSettings settings = McpClientSettingsStore.From(claudeCode, legacy, codex, null);

        Assert.Equal(claudeOn, settings.ClaudeCode);
        Assert.Equal(codexOn, settings.Codex);
        Assert.Equal(claudeOn, settings.Wants(McpClients.ClaudeCode));
        Assert.Equal(codexOn, settings.Wants(McpClients.Codex));
        Assert.False(settings.Wants("some-other-app"));
    }

    /// <summary>
    /// One switch for every app. Nothing stored is nobody having used it, which shows on - RegisterAI then
    /// approves where an entry says nothing, and a line somebody wrote stays - and only a person's 0 turns it off.
    /// </summary>
    [Theory]
    [InlineData(null, null, true, "default")]
    [InlineData(1, true, true, "approve")]
    [InlineData(0, false, false, "unset")]
    [InlineData(2, true, true, "approve")]
    public void TheApprovalSwitchIsOneForEveryApp_AndNobodyHasUsedItUntilAPersonDoes(int? stored, bool? chosen, bool shows, string word)
    {
        McpClientSettings settings = McpClientSettingsStore.From(null, null, null, stored);

        Assert.Equal(chosen, settings.ToolsWithoutAsking);
        Assert.Equal(shows, settings.RunsToolsWithoutAsking);
        Assert.Equal(word, settings.ToolApprovalWord);
    }

    /// <summary>Each default is the maintainer's decision, and the stored settings carry the timeouts whatever else is stored.</summary>
    [Fact]
    public void TheDefaultsAreTheDecisions()
    {
        Assert.True(McpClientDefaults.Registered);
        Assert.True(McpClientDefaults.ToolsWithoutAsking);
        Assert.Equal(60, McpClientDefaults.CodexStartupTimeoutSeconds);
        Assert.Equal(700, McpClientDefaults.CodexToolTimeoutSeconds);
        foreach (McpClientSettings settings in new[] { Nobody, TurnedOn, TurnedOff, McpClientSettingsStore.From(0, 0, 0, 0) })
        {
            Assert.Equal(60, settings.CodexStartupTimeoutSeconds);
            Assert.Equal(700, settings.CodexToolTimeoutSeconds);
        }
    }

    /// <summary>
    /// Codex's limit per call stays above the longest single wait one OutlookAI call can have: a full scan's
    /// deadline, a sweep's or a thread walk's budget, or an ordinary call's, after waiting behind a start of
    /// the helper that talks to Outlook and starting it again. A change to one of those budgets - Q253's design
    /// sets the scan's - fails this test until the limit is checked again. It does not cover a whole call whose
    /// steps each run to their limit: nothing bounds one, which is TODO.md's item on one deadline per call.
    /// </summary>
    [Fact]
    public void CodexsLimitPerCallIsAboveTheLongestSingleWaitOfOneCall()
    {
        int longestWait = new[]
        {
            ComOperationBudgets.ExhaustiveScanDeadlineMs,
            MailService.SweepBudgetMs,
            MailService.ThreadWalkBudgetMs,
            ComOperationBudgets.OperationDeadlineMs,
        }.Max();
        int longestCall = longestWait + 2 * ComOperationBudgets.HandshakeBudgetMs;

        Assert.True(McpClientDefaults.CodexToolTimeoutSeconds * 1000 > longestCall,
            "Codex's limit, " + McpClientDefaults.CodexToolTimeoutSeconds + " s, is not above the longest single wait of one call, " + longestCall / 1000 + " s.");
    }

    [Fact]
    public void TheUninstallerKeepsEveryAppOut_AndAsksForNothingBesideTheCommand()
    {
        McpClientSettings none = McpClientSettings.NoneWanted;

        Assert.False(none.ClaudeCode);
        Assert.False(none.Codex);
        Assert.Null(none.ToolsWithoutAsking);
        Assert.Empty(RegisterAiOptions.Arguments(McpClients.Codex, none, null));
        Assert.Empty(RegisterAiOptions.Arguments(McpClients.ClaudeCode, none, null));
    }

    /// <summary>The member's name is RegisterAI's published word, named in one place: a rename there is a change here and in this test.</summary>
    [Fact]
    public void TheMembersAndOptionsAreRegisterAisOwnWords()
    {
        Assert.Equal("toolApproval", RegisterAiOptions.ToolApprovalMember);
        Assert.Equal("none", RegisterAiOptions.NoLine);
        Assert.Equal("--tool-approval", RegisterAiOptions.ToolApprovalOption);
        Assert.Equal("--codex-startup-timeout", RegisterAiOptions.StartupTimeoutOption);
        Assert.Equal("--codex-tool-timeout", RegisterAiOptions.ToolTimeoutOption);
        Assert.Equal("codex-settings-not-set", RegisterAiOptions.SettingsNotSetAdvice);
    }

    [Theory]
    [InlineData("0.3.0", false)]
    [InlineData("0.3.9", false)]
    [InlineData("0.4.0", true)]
    [InlineData("v0.4.0", true)]
    [InlineData("0.4.0+8d85e7d", true)]
    [InlineData("0.4.1", true)]
    [InlineData("1.0.0", true)]
    // A build before the 0.4.0 tag, as MinVer names it, comes before 0.4.0 - the candidates of 2026-12-21 among them.
    [InlineData("0.4.0-alpha.0.3", false)]
    [InlineData("0.3.1-alpha.0.2", false)]
    [InlineData("0.3.1-alpha.0.4", false)]
    [InlineData("0.4.1-alpha.0.1", true)]
    [InlineData("", false)]
    [InlineData(null, false)]
    [InlineData("not a version", false)]
    public void TheOptionsGoOnlyToARegisterAiWhoseVersionHasThem(string? version, bool taken)
    {
        Assert.Equal(taken, RegisterAiOptions.IsSupportedBy(version));
    }

    // ===== What one register carries =====

    /// <summary>
    /// What a person chose goes on every register of every app, also where the entry says it already: left out,
    /// RegisterAI approves where there is no line, so a switch that is off and not said would be on again. While
    /// nobody chose, it is left out, and RegisterAI's own default stands.
    /// </summary>
    [Theory]
    [InlineData("claude-code")]
    [InlineData("codex")]
    public void WhatAPersonChoseGoesOnEveryRegisterOfEveryApp(string client)
    {
        RegisterAiEntry entry = Read(Docs.Entry("ours", Docs.Server, "approve", client == McpClients.Codex ? Docs.CodexKeys(60, 700) : null), client);

        Assert.Empty(RegisterAiOptions.Arguments(client, Nobody, entry));
        Assert.Equal(new[] { "--tool-approval", "approve" }, RegisterAiOptions.Arguments(client, TurnedOn, entry));
        Assert.Equal(new[] { "--tool-approval", "unset" }, RegisterAiOptions.Arguments(client, TurnedOff, entry));
        Assert.Equal(new[] { "--tool-approval", "unset" }, RegisterAiOptions.Arguments(client, TurnedOff, null).Take(2));
    }

    /// <summary>The timeouts are Codex's alone, after the approval, each clamped to what RegisterAI takes.</summary>
    [Fact]
    public void TheTimeoutsAreCodexsAlone_InRegisterAisRange()
    {
        Assert.Equal(new[] { "--tool-approval", "approve", "--codex-startup-timeout", "60", "--codex-tool-timeout", "700" },
            RegisterAiOptions.Arguments(McpClients.Codex, TurnedOn, null));
        Assert.Equal(new[] { "--tool-approval", "approve" }, RegisterAiOptions.Arguments(McpClients.ClaudeCode, TurnedOn, null));
        Assert.Equal(new[] { "--codex-startup-timeout", "1", "--codex-tool-timeout", "86400" },
            RegisterAiOptions.Arguments(McpClients.Codex, new McpClientSettings(true, true, null, 0, 999999), null));
        Assert.Empty(RegisterAiOptions.Arguments(McpClients.Codex, new McpClientSettings(true, true, null, null, null), null));
    }

    // ===== When an entry of ours differs =====

    /// <summary>
    /// The same question for every app, from the word RegisterAI gives: nobody used the switch and the entry
    /// has no line; it is on and the entry says anything but approve; it is off and the entry says approve. A
    /// line somebody wrote that asks stays while nobody chose, and while the switch is off. Where RegisterAI
    /// says nothing - an app this version does not set, or an entry it could not read - nothing differs.
    /// </summary>
    [Theory]
    [InlineData(null, "none", true)]
    [InlineData(null, "approve", false)]
    [InlineData(null, "prompt", false)]
    [InlineData(null, "writes", false)]
    [InlineData(null, "auto", false)]
    [InlineData(null, null, false)]
    [InlineData(true, "none", true)]
    [InlineData(true, "prompt", true)]
    [InlineData(true, "auto", true)]
    [InlineData(true, "approve", false)]
    [InlineData(true, null, false)]
    [InlineData(false, "approve", true)]
    [InlineData(false, "none", false)]
    [InlineData(false, "prompt", false)]
    [InlineData(false, null, false)]
    public void TheApprovalIsOneQuestionForEveryApp(bool? toolsWithoutAsking, string? word, bool differs)
    {
        var settings = new McpClientSettings(true, true, toolsWithoutAsking, null, null);

        foreach (string client in McpClients.All)
        {
            var entry = new RegisterAiEntry("ours", Docs.Server, Docs.Server, word);
            Assert.Equal(differs, RegisterAiOptions.Differs(settings, entry));
            Assert.Equal(differs, RegisterAiOptions.DidNotTake(settings, Result(Docs.Entry("ours", Docs.Server, word), client)));
        }
    }

    /// <summary>
    /// A timeout is a floor, each on its own: ours is passed where the entry has none or a lower one, and
    /// left out where it has ours or more, so a higher value set by hand stays.
    /// </summary>
    [Theory]
    // Neither set, both lower, both ours, both higher.
    [InlineData(null, null, "60", "700")]
    [InlineData(30.0, 300.0, "60", "700")]
    [InlineData(60.0, 700.0, null, null)]
    [InlineData(120.0, 3600.0, null, null)]
    // Each on its own.
    [InlineData(60.0, null, null, "700")]
    [InlineData(null, 700.0, "60", null)]
    [InlineData(90.0, 300.0, null, "700")]
    [InlineData(10.0, 1200.0, "60", null)]
    // Codex takes fractions of a second: one just under ours is lower, one just over is higher.
    [InlineData(59.5, 700.5, "60", null)]
    [InlineData(60.5, 699.9, null, "700")]
    public void ATimeoutIsWrittenOnlyWhereTheEntryHasNoneOrALowerOne(double? startup, double? tool, string? startupOption, string? toolOption)
    {
        RegisterAiEntry observed = Read(Docs.Entry("ours", Docs.Server, "approve", Docs.CodexKeys(startup, tool)), McpClients.Codex);
        var expected = new List<string>();
        if (startupOption != null)
            expected.AddRange(new[] { RegisterAiOptions.StartupTimeoutOption, startupOption });
        if (toolOption != null)
            expected.AddRange(new[] { RegisterAiOptions.ToolTimeoutOption, toolOption });

        Assert.Equal(expected, RegisterAiOptions.Arguments(McpClients.Codex, Nobody, observed));
        Assert.Equal(expected.Count > 0, RegisterAiOptions.Differs(Nobody, observed));
    }

    /// <summary>
    /// An entry that is kept and whose settings RegisterAI could not read is left alone: a timeout there may
    /// be higher than ours, and RegisterAI writes what it is asked whatever it could read. One that is
    /// written, new or again, gets every value.
    /// </summary>
    [Fact]
    public void SettingsThatWereNotReadAreNotWrittenOver_ButAWrittenEntryGetsThemAll()
    {
        RegisterAiEntry unread = Read(Docs.Entry("ours", Docs.Server, null, Docs.CodexKeys(error: "'codex mcp get outlookai' exited 1")), McpClients.Codex);
        string[] all = { "--tool-approval", "approve", "--codex-startup-timeout", "60", "--codex-tool-timeout", "700" };

        Assert.False(RegisterAiOptions.Differs(TurnedOn, unread));
        Assert.False(RegisterAiOptions.Differs(Nobody, unread));
        Assert.False(RegisterAiOptions.Differs(TurnedOn, null));
        Assert.Equal(all, RegisterAiOptions.Arguments(McpClients.Codex, TurnedOn, unread));
        Assert.Equal(all, RegisterAiOptions.Arguments(McpClients.Codex, TurnedOn, null));
    }

    /// <summary>A register that left a setting as it was: RegisterAI says so, or the entry it read back still differs.</summary>
    [Fact]
    public void ASettingThatDidNotTakeIsToldByTheAdvice_OrByTheEntryReadBack()
    {
        var asked = Docs.Entry("ours", Docs.Server, "approve", Docs.CodexKeys(60, 700));
        var lower = Docs.Entry("ours", Docs.Server, "approve", Docs.CodexKeys(60, 300));

        Assert.False(RegisterAiOptions.DidNotTake(Nobody, Result(asked, McpClients.Codex)));
        Assert.True(RegisterAiOptions.DidNotTake(Nobody, Result(asked, McpClients.Codex, RegisterAiOptions.SettingsNotSetAdvice)));
        Assert.True(RegisterAiOptions.DidNotTake(Nobody, Result(lower, McpClients.Codex)));
        Assert.True(RegisterAiOptions.DidNotTake(TurnedOff, Result(asked, McpClients.Codex)));
    }

    private static RegisterAiResult Result(object after, string client, string? advice = null)
    {
        string document = Docs.Change("register", "updated", Docs.Entry("ours", Docs.Server), after, advice: advice == null ? null : new[] { advice }, client: client, version: Docs.WithOptions);
        Assert.True(RegisterAiDocument.TryRead(Docs.Ran(document), out RegisterAiDocument? read, out string problem), problem);
        return read!.For(client)!;
    }

    /// <summary>An entry as OutlookAI reads it from a 0.4.0 status document.</summary>
    private static RegisterAiEntry Read(object entry, string client)
    {
        object other = Docs.Entry("absent");
        object claude = client == McpClients.ClaudeCode ? entry : other;
        object codex = client == McpClients.Codex ? entry : other;
        string document = Docs.Status(claude, codex, version: Docs.WithOptions);
        Assert.True(RegisterAiDocument.TryRead(Docs.Ran(document), out RegisterAiDocument? read, out string problem), problem);
        return read!.For(client)!.Before;
    }
}
