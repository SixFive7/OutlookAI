// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a person chose about the AI apps, read from the stored values (the maintainer's answer of 2026-12-15 to
/// Q250 and Q252: "if enabled ... and by default it is"; and of 2026-12-26: every app RegisterAI supports), and
/// what a register carries beside the command for it (<see cref="RegisterAiOptions"/>).
/// </summary>
public sealed class McpClientSettingsTests
{
    private static McpClientSettings Stored(int? claudeCode = null, int? legacy = null, int? codex = null, int? toolsWithoutAsking = null)
    {
        var registered = new Dictionary<string, int>();
        if (claudeCode.HasValue)
            registered[McpClients.ClaudeCode] = claudeCode.Value;
        if (codex.HasValue)
            registered[McpClients.Codex] = codex.Value;
        return McpClientSettingsStore.From(registered, legacy, toolsWithoutAsking);
    }

    [Theory]
    // Nothing stored: every app on.
    [InlineData(null, null, null, "")]
    // Each switch as stored.
    [InlineData(0, null, null, "claude-code")]
    [InlineData(1, null, 0, "codex")]
    [InlineData(0, null, 0, "claude-code codex")]
    // The add-in's old answer to its question: only its "no" carries over, and only while Claude Code's own
    // switch was never set. "Never asked" and "yes" are both on.
    [InlineData(null, 0, null, "claude-code")]
    [InlineData(null, 1, null, "")]
    [InlineData(1, 0, null, "")]
    [InlineData(0, 1, null, "claude-code")]
    // Codex's switch never looks at the old Claude Code answer.
    [InlineData(null, 0, 1, "claude-code")]
    public void EveryAppIsOnUnlessAPersonTurnedItOff(int? claudeCode, int? legacy, int? codex, string off)
    {
        McpClientSettings settings = Stored(claudeCode, legacy, codex);

        Assert.Equal(off.Split(' ', StringSplitOptions.RemoveEmptyEntries), settings.SwitchedOff);
        Assert.Equal(!off.Contains("claude-code", StringComparison.Ordinal), settings.Wants(McpClients.ClaudeCode));
        Assert.Equal(!off.Contains("codex", StringComparison.Ordinal), settings.Wants(McpClients.Codex));
        Assert.True(settings.Wants("an-app-nobody-here-has-heard-of"));
    }

    /// <summary>A switch is found by the app's id, whichever app it is, so one a later RegisterAI adds needs nothing here.</summary>
    [Fact]
    public void ASwitchOfAnyAppCounts()
    {
        McpClientSettings settings = McpClientSettingsStore.From(new Dictionary<string, int> { ["lumen-9"] = 0 }, null, null);

        Assert.False(settings.Wants("lumen-9"));
        Assert.True(settings.Wants(McpClients.Codex));
    }

    /// <summary>A removal is owed only to an app that is off: one that is on again has its entry put back.</summary>
    [Fact]
    public void ARemovalIsOwedOnlyToAnAppThatIsOff()
    {
        McpClientSettings settings = McpClientSettingsStore.From(new Dictionary<string, int> { ["lumen-9"] = 0, ["codex"] = 1 }, 0, null, new[] { "codex", "lumen-9", "gone" });

        Assert.Equal(new[] { "lumen-9", "claude-code" }, settings.SwitchedOff);
        Assert.Equal("lumen-9", Assert.Single(settings.RemovalOwed));
    }

    /// <summary>
    /// One switch for every app. Nothing stored is nobody having used it, which shows on - RegisterAI then
    /// approves where an entry says nothing, and a line somebody wrote stays - and only a person's 0 turns it off.
    /// </summary>
    [Theory]
    [InlineData(null, null, true, "default", "")]
    [InlineData(1, true, true, "approve", "--tool-approval approve")]
    [InlineData(0, false, false, "unset", "--tool-approval unset")]
    [InlineData(2, true, true, "approve", "--tool-approval approve")]
    public void TheApprovalSwitchIsOneForEveryApp_AndIsPassedOnlyWhereAPersonUsedIt(int? stored, bool? chosen, bool shows, string word, string passed)
    {
        McpClientSettings settings = Stored(toolsWithoutAsking: stored);

        Assert.Equal(chosen, settings.ToolsWithoutAsking);
        Assert.Equal(shows, settings.RunsToolsWithoutAsking);
        Assert.Equal(word, settings.ToolApprovalWord);
        Assert.Equal(passed, string.Join(" ", RegisterAiOptions.Approval(settings)));
        Assert.True(McpClientDefaults.ToolsWithoutAsking);
    }

    /// <summary>
    /// The two limits OutlookAI once wrote on Codex's entry are found there by their exact value, each on its own.
    /// Another app's are never OutlookAI's, and an entry RegisterAI gives no limits for - somebody else's, one that
    /// could not be read - has none to take off.
    /// </summary>
    [Fact]
    public void OnlyOutlookAIsOwnOldLimitsAreTakenOff()
    {
        static string Off(double? startup, double? tool, string app = "codex") => string.Join(" ", RegisterAiOptions.LimitsToTakeOff(app, new RegisterAiEntry("ours", "x", "x", null, new RegisterAiLimits(startup, tool))));

        Assert.Equal("--startup-timeout unset --tool-timeout unset", Off(60, 700));
        Assert.Equal("--startup-timeout unset", Off(60, null));
        Assert.Equal("--tool-timeout unset", Off(59.9, 700));
        Assert.Equal("", Off(61, 701));
        Assert.Equal("", Off(null, null));
        Assert.Equal("", Off(60, 700, "deepseek-harness"));
        Assert.Equal("", Off(60, 700, "an-app-of-later"));
        Assert.Empty(RegisterAiOptions.LimitsToTakeOff("codex", new RegisterAiEntry("ours", "x", "x")));
    }
}
