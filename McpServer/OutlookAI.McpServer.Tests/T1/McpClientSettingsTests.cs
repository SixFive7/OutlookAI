using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What OutlookAI keeps each app at (the maintainer's answer of 2026-12-15 to Q250 and Q252: "if enabled
/// ... and by default it is"), read from the stored values, and the seam that passes Codex's approval line
/// and timeouts to a RegisterAI that takes them (planned for RegisterAI 0.4.0).
/// </summary>
public sealed class McpClientSettingsTests
{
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
    /// With nothing chosen, Codex's approval line is left as it is - BrowserAI's question 231, whose answer
    /// OutlookAI follows, was open on 2026-12-21, and a line written by hand, the maintainer's own, must
    /// survive until it is answered - and both timeouts are kept at OutlookAI's own at least (his answer to
    /// Q251: "251 b").
    /// </summary>
    [Fact]
    public void NothingChosenLeavesCodexsLineAsItIs_AndKeepsBothTimeouts()
    {
        McpClientSettings settings = McpClientSettingsStore.From(null, null, null, null);

        Assert.Null(settings.CodexToolApproval);
        Assert.Equal(60, settings.CodexStartupTimeoutSeconds);
        Assert.Equal(700, settings.CodexToolTimeoutSeconds);
        Assert.True(settings.HasCodexOptions);
        Assert.Equal(new[] { "--codex-startup-timeout", "60", "--codex-tool-timeout", "700" }, RegisterAiCodexOptions.Arguments(settings, null, entryKept: false));
    }

    [Theory]
    [InlineData("approve", "approve")]
    [InlineData("prompt", "prompt")]
    [InlineData("writes", "writes")]
    [InlineData("auto", "auto")]
    [InlineData("unset", "unset")]
    // Codex's words are case-sensitive, and RegisterAI refuses anything else: such a value is ignored.
    [InlineData("Approve", null)]
    [InlineData("always", null)]
    [InlineData("", null)]
    public void OnlyCodexsOwnWordsAreStoredForTheLine(string stored, string? read)
    {
        Assert.Equal(read, McpClientSettingsStore.From(null, null, null, stored).CodexToolApproval);
        Assert.Equal(read != null, RegisterAiCodexOptions.IsToolApprovalValue(stored));
    }

    [Fact]
    public void TheUninstallerKeepsEveryAppOut()
    {
        McpClientSettings none = McpClientSettings.NoneWanted;

        Assert.False(none.ClaudeCode);
        Assert.False(none.Codex);
        Assert.False(none.HasCodexOptions);
    }

    [Theory]
    [InlineData("0.3.0", false)]
    [InlineData("0.3.9", false)]
    [InlineData("0.4.0", true)]
    [InlineData("v0.4.0", true)]
    [InlineData("0.4.0+8d85e7d", true)]
    [InlineData("0.4.1", true)]
    [InlineData("1.0.0", true)]
    // A build before the 0.4.0 tag, as MinVer names it, comes before 0.4.0.
    [InlineData("0.4.0-alpha.0.3", false)]
    [InlineData("0.4.1-alpha.0.1", true)]
    [InlineData("", false)]
    [InlineData(null, false)]
    [InlineData("not a version", false)]
    public void TheOptionsGoOnlyToARegisterAiWhoseVersionHasThem(string? version, bool taken)
    {
        Assert.Equal(taken, RegisterAiCodexOptions.IsSupportedBy(version));
    }

    [Fact]
    public void OnlyTheSetValuesBecomeOptions_InTheirPlannedNames()
    {
        Assert.Equal(new[] { "--codex-tool-approval", "approve" }, RegisterAiCodexOptions.Arguments(new McpClientSettings(true, true, "approve", null, null), null, entryKept: false));
        Assert.Equal(new[] { "--codex-tool-approval", "unset", "--codex-startup-timeout", "60", "--codex-tool-timeout", "86400" },
            RegisterAiCodexOptions.Arguments(new McpClientSettings(true, true, "unset", 60, 999999), null, entryKept: false));
        Assert.Empty(RegisterAiCodexOptions.Arguments(new McpClientSettings(true, true, null, null, null), null, entryKept: false));
    }

    [Theory]
    // The line asked for against the line found.
    [InlineData("approve", null, true)]
    [InlineData("approve", "approve", false)]
    [InlineData("approve", "prompt", true)]
    // unset asks for no line.
    [InlineData("unset", null, false)]
    [InlineData("unset", "approve", true)]
    // Nothing asked: never a difference.
    [InlineData(null, "approve", false)]
    public void ADifferenceIsOnlyInAKeyASetValueNames(string? wanted, string? found, bool differs)
    {
        var settings = new McpClientSettings(true, true, wanted, null, null);

        Assert.Equal(differs, RegisterAiCodexOptions.Differs(settings, new RegisterAiCodexSettings(found, 60, 300, null)));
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
        McpClientSettings settings = McpClientSettingsStore.From(null, null, null, null);
        var observed = new RegisterAiCodexSettings("approve", startup, tool, null);
        var expected = new List<string>();
        if (startupOption != null)
            expected.AddRange(new[] { RegisterAiCodexOptions.StartupTimeoutOption, startupOption });
        if (toolOption != null)
            expected.AddRange(new[] { RegisterAiCodexOptions.ToolTimeoutOption, toolOption });

        Assert.Equal(expected, RegisterAiCodexOptions.Arguments(settings, observed, entryKept: true));
        Assert.Equal(expected, RegisterAiCodexOptions.Arguments(settings, observed, entryKept: false));
        Assert.Equal(expected.Count > 0, RegisterAiCodexOptions.Differs(settings, observed));
    }

    /// <summary>
    /// An entry that is kept and whose settings RegisterAI could not read is left alone: a timeout there may
    /// be higher than ours, and RegisterAI writes what it is asked whatever it could read. One that is
    /// written, new or again, gets every set value.
    /// </summary>
    [Fact]
    public void SettingsThatWereNotReadAreNotWrittenOver_ButAWrittenEntryGetsThemAll()
    {
        var settings = new McpClientSettings(true, true, "approve", 60, 700);
        var unread = new RegisterAiCodexSettings(null, null, null, "'codex mcp get outlookai' exited 1");
        string[] all = { "--codex-tool-approval", "approve", "--codex-startup-timeout", "60", "--codex-tool-timeout", "700" };

        Assert.False(RegisterAiCodexOptions.Differs(settings, unread));
        Assert.False(RegisterAiCodexOptions.Differs(settings, null));
        Assert.Equal(all, RegisterAiCodexOptions.Arguments(settings, unread, entryKept: false));
        Assert.Equal(all, RegisterAiCodexOptions.Arguments(settings, null, entryKept: false));
    }
}
