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
    /// Undecided leaves the line as it is: BrowserAI's question 231, whose answer OutlookAI follows, was open
    /// on 2026-12-15, and a line written by hand - the maintainer's own - must survive until it is answered.
    /// So are the timeouts, while Q251 is open.
    /// </summary>
    [Fact]
    public void NothingChosenLeavesCodexsLineAndTimeoutsAsTheyAre()
    {
        McpClientSettings settings = McpClientSettingsStore.From(null, null, null, null);

        Assert.Null(settings.CodexToolApproval);
        Assert.Null(settings.CodexStartupTimeoutSeconds);
        Assert.Null(settings.CodexToolTimeoutSeconds);
        Assert.False(settings.HasCodexOptions);
        Assert.Empty(RegisterAiCodexOptions.Arguments(settings));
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
        Assert.Equal(new[] { "--codex-tool-approval", "approve" }, RegisterAiCodexOptions.Arguments(new McpClientSettings(true, true, "approve", null, null)));
        Assert.Equal(new[] { "--codex-tool-approval", "unset", "--codex-startup-timeout", "60", "--codex-tool-timeout", "86400" },
            RegisterAiCodexOptions.Arguments(new McpClientSettings(true, true, "unset", 60, 999999)));
        Assert.Equal(new[] { "--codex-startup-timeout", "unset" }, RegisterAiCodexOptions.Arguments(new McpClientSettings(true, true, null, 0, null)));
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

    [Fact]
    public void SettingsRegisterAiDidNotReadDifferForEverySetValue()
    {
        Assert.True(RegisterAiCodexOptions.Differs(new McpClientSettings(true, true, "approve", null, null), null));
        Assert.False(RegisterAiCodexOptions.Differs(new McpClientSettings(true, true, null, null, null), null));
        Assert.True(RegisterAiCodexOptions.Differs(new McpClientSettings(true, true, null, 60, null), new RegisterAiCodexSettings(null, 30, null, null)));
    }
}
