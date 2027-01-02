// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a person chose about the AI apps, read from the stored values: every app is on unless a person switched it off.
/// And what a register carries beside the command for it (<see cref="RegisterAiOptions"/>).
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
    // The add-in's old opt-in for Claude Code: only its "no" counts, and only while Claude Code's own switch was
    // never used. "Never asked" and "yes" are both on.
    [InlineData(null, 0, null, "claude-code")]
    [InlineData(null, 1, null, "")]
    [InlineData(1, 0, null, "")]
    [InlineData(0, 1, null, "claude-code")]
    // Codex's switch never looks at that old opt-in.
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
    /// The registry takes a key in any case, so a switch in another case than RegisterAI writes the app's id is that app's too. The
    /// same app is not off a second time through Claude Code's old opt-in.
    /// </summary>
    [Fact]
    public void ASwitchCountsInAnyCase()
    {
        var registry = new FakeRegistry();
        registry.Set(KeyOf("Codex"), AddInServerContract.McpClientRegisteredValueName, 0);
        registry.Set(KeyOf("CODEX"), AddInServerContract.McpClientRemovalOwedValueName, 1);
        registry.Set(KeyOf("Claude-Code"), AddInServerContract.McpClientRegisteredValueName, 1);
        registry.Set(AddInServerContract.McpKeyPath, AddInServerContract.McpGlobalRegistrationValueName, 0);

        McpClientSettings settings = McpClientSettingsStore.ReadToActOn(registry);

        Assert.False(settings.Wants("codex"));
        Assert.True(settings.OwesRemoval("codex"));
        Assert.True(settings.Wants("claude-code"));
    }

    /// <summary>
    /// A value that is there and is no number may be a person's "off", so nothing acts on it: with the default in its place, OutlookAI
    /// would go back into that app. The window shows the default, and the next click stores a number.
    /// </summary>
    [Theory]
    [InlineData(AddInServerContract.McpClientRegisteredValueName, "0")]
    [InlineData(AddInServerContract.McpClientRegisteredValueName, 0L)]
    [InlineData(AddInServerContract.McpClientRemovalOwedValueName, "1")]
    [InlineData(AddInServerContract.McpToolsWithoutAskingValueName, "0")]
    [InlineData(AddInServerContract.McpGlobalRegistrationValueName, 0L)]
    public void AValueThatIsNoNumberStopsWhoeverActsOnIt(string name, object value)
    {
        string key = name == AddInServerContract.McpToolsWithoutAskingValueName ? AddInServerContract.McpClientsKeyPath
            : name == AddInServerContract.McpGlobalRegistrationValueName ? AddInServerContract.McpKeyPath
            : KeyOf("codex");
        var registry = new FakeRegistry();
        registry.Set(key, name, value);

        var refused = Assert.Throws<InvalidDataException>(() => McpClientSettingsStore.ReadToActOn(registry));

        Assert.Contains(name, refused.Message, StringComparison.Ordinal);
        McpClientSettings shown = McpClientSettingsStore.Read(registry);
        Assert.Empty(shown.SwitchedOff);
        Assert.Null(shown.ToolsWithoutAsking);

        Assert.True(McpClientSettingsStore.WriteWanted("codex", false, registry));
        Assert.Equal(0, registry.Get(KeyOf("codex"), AddInServerContract.McpClientRegisteredValueName));
        Assert.Equal(1, registry.Get(KeyOf("codex"), AddInServerContract.McpClientRemovalOwedValueName));
    }

    /// <summary>A click stores the switch whole or leaves it as it was, whichever of its writes Windows refuses.</summary>
    [Theory]
    [InlineData("codex", AddInServerContract.McpClientRegisteredValueName)]
    [InlineData("codex", AddInServerContract.McpClientRemovalOwedValueName)]
    [InlineData("claude-code", AddInServerContract.McpClientRegisteredValueName)]
    [InlineData("claude-code", AddInServerContract.McpClientRemovalOwedValueName)]
    [InlineData("claude-code", AddInServerContract.McpGlobalRegistrationValueName)]
    public void AClickThatIsNotStoredLeavesTheSwitchAsItWas(string client, string refused)
    {
        foreach (bool on in new[] { true, false })
        {
            var registry = new FakeRegistry();
            if (client == McpClients.ClaudeCode)
                registry.Set(AddInServerContract.McpKeyPath, AddInServerContract.McpGlobalRegistrationValueName, on ? 1 : 0);
            Assert.True(McpClientSettingsStore.WriteWanted(client, on, registry));
            Assert.Equal(on, McpClientSettingsStore.ReadToActOn(registry).Wants(client));

            registry.BrokenValueNames.Add(refused);
            bool stored = McpClientSettingsStore.WriteWanted(client, !on, registry);

            Assert.Equal(stored ? !on : on, McpClientSettingsStore.ReadToActOn(registry).Wants(client));
            registry.BrokenValueNames.Clear();
            Assert.True(McpClientSettingsStore.WriteWanted(client, !on, registry));
            Assert.Equal(!on, McpClientSettingsStore.ReadToActOn(registry).Wants(client));
            Assert.Equal(on, McpClientSettingsStore.ReadToActOn(registry).OwesRemoval(client));
        }
    }

    private static string KeyOf(string client) => AddInServerContract.McpClientsKeyPath + "\\" + client;

    /// <summary>
    /// One switch for every app. While nobody has used it, it shows as on, and RegisterAI approves where an entry says
    /// nothing and keeps a line that somebody wrote. Only a person's 0 turns it off.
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
    /// The two limits that builds between two releases wrote on Codex's entry are known by their exact value, each on
    /// its own. A limit in another app is never OutlookAI's, and an entry that RegisterAI gives no limits for (somebody
    /// else's, or one that could not be read) has none to take off.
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
