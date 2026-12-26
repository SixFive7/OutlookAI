using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// outlook_health's registration.registerAi block (Q246, Q250, Q252): what OutlookAI Settings keep each app
/// at, the reading every process shares, at most ten minutes old, and each app's last check - built from
/// inputs handed in, so no test reads this machine's registry or starts RegisterAI. outlook_health itself
/// never runs RegisterAI; that rule is <see cref="McpClientStatusCacheTests"/>'s.
/// </summary>
public sealed class RegisterAiHealthTests
{
    private static readonly DateTime ReadAt = new DateTime(2026, 12, 15, 9, 30, 0, DateTimeKind.Utc);

    private static readonly McpClientSettings Defaults = McpClientSettingsStore.From(null, null, null, null);

    private static readonly IReadOnlyDictionary<string, McpClientPassReport?> NoPasses = new Dictionary<string, McpClientPassReport?>();

    private static McpClientStatusReading Reading() => new McpClientStatusReading(
        Docs.Tool,
        true,
        null,
        new[]
        {
            new McpClientReading("claude-code", "ours", "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe", Docs.Server, Docs.ClaudePath, Docs.ClaudeConfig, null, Array.Empty<string>()),
            new McpClientReading("codex", "ours", Docs.Server, Docs.Server, Docs.CodexPath, Docs.CodexConfig, null, Array.Empty<string>(), "prompt"),
        });

    [Fact]
    public void AFreshReadingIsShownWithItsTime_EachAppsSetting_AndEachAppsLastCheck()
    {
        var last = new McpClientPassReport(McpClientPass.Update, McpClientOutcome.AlreadyRegistered, "none", "Left as it is.", Docs.Server, Docs.CodexPath,
            new DateTime(2026, 12, 15, 9, 0, 0, DateTimeKind.Utc));
        var launch = new McpClientPassReport(McpClientPass.Launch, McpClientOutcome.AlreadyRegistered, null, "Nothing was written.", Docs.Server, null,
            new DateTime(2026, 12, 15, 9, 5, 0, DateTimeKind.Utc));
        var passes = new Dictionary<string, McpClientPassReport?> { [McpClients.Codex] = last, [McpClients.ClaudeCode] = launch };
        var settings = new McpClientSettings(false, true, true, null, null);

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(Reading(), ReadAt, true, false), settings, passes);

        Assert.True(view.Answered);
        Assert.Null(view.Problem);
        Assert.Null(view.Refreshing);
        Assert.Equal("2026-12-15T09:30:00.0000000Z", view.ReadUtc);
        Assert.Equal(Docs.Tool, view.Path);
        Assert.Equal(Docs.InstallDir, view.InstallDir);
        Assert.Equal(new[] { "claude-code", "codex" }, view.Clients!.Select(c => c.Client));
        RegisterAiClientHealthView codex = view.Clients!.Single(c => c.Client == "codex");
        Assert.Equal("ours", codex.State);
        Assert.Equal(Docs.Server, codex.Command);
        Assert.Equal(Docs.CodexPath, codex.ClientPath);
        Assert.Null(codex.Advice);
        Assert.Equal("prompt", codex.ToolApproval);
        Assert.Null(view.Clients!.Single(c => c.Client == "claude-code").ToolApproval);

        Assert.Equal(new[] { "claude-code", "codex" }, view.Settings!.Select(s => s.Client));
        Assert.False(view.Settings!.Single(s => s.Client == "claude-code").Registered);
        Assert.True(view.Settings!.Single(s => s.Client == "codex").Registered);
        // One switch for every app: each row shows it.
        Assert.All(view.Settings!, s => Assert.Equal("approve", s.ToolApproval));

        Assert.Equal(new[] { "claude-code", "codex" }, view.LastPasses!.Select(p => p.Client));
        RegisterAiPassHealthView codexPass = view.LastPasses!.Single(p => p.Client == "codex");
        Assert.Equal("update", codexPass.Pass);
        Assert.Equal("already_registered", codexPass.Outcome);
        Assert.Equal("none", codexPass.Action);
        Assert.Equal("2026-12-15T09:00:00.0000000Z", codexPass.Utc);
        Assert.Equal("launch", view.LastPasses!.Single(p => p.Client == "claude-code").Pass);
    }

    /// <summary>The settings and the records come from the registry, not from RegisterAI, so they are there whatever the reading is.</summary>
    [Fact]
    public void TheSettingsAreThereWithoutAReading_AndNoRecordIsNoList()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, null, false, true), Defaults, NoPasses);

        Assert.Null(view.Clients);
        Assert.Null(view.LastPasses);
        Assert.All(view.Settings!, s => Assert.True(s.Registered));
        Assert.All(view.Settings!, s => Assert.Equal(McpClientSettings.NobodyChose, s.ToolApproval));
        Assert.All(HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, null, false, true), McpClientSettingsStore.From(null, null, null, 0), NoPasses).Settings!,
            s => Assert.Equal("unset", s.ToolApproval));
    }

    /// <summary>The coordinator's rule of 2026-12-15: nothing older than ten minutes is shown as what an app holds.</summary>
    [Fact]
    public void AnOlderReadingIsNotShown_AndTheBlockSaysANewOneIsBeingTaken()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, ReadAt, false, true), Defaults, NoPasses);

        Assert.False(view.Answered);
        Assert.Null(view.Clients);
        Assert.True(view.Refreshing);
        Assert.Equal("2026-12-15T09:30:00.0000000Z", view.ReadUtc);
        Assert.Contains("older than 10 minutes", view.Problem, StringComparison.Ordinal);
        Assert.Contains("the next outlook_health shows it", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void NoReadingYetSaysSo()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, null, false, true), Defaults, NoPasses);

        Assert.Null(view.ReadUtc);
        Assert.Null(view.Clients);
        Assert.Contains("has not been read yet", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void NoInstallFolderAsksNothing_AndSaysSo()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(null, null, null, Defaults, NoPasses);

        Assert.False(view.Answered);
        Assert.Null(view.Clients);
        Assert.Null(view.Path);
        Assert.Null(view.LastPasses);
        Assert.Equal(2, view.Settings!.Count);
        Assert.Contains("no installed OutlookAI was found", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void AReadingWhoseRegisterAiGaveNoAnswerListsNoApp_SoNothingReadsAsNotRegistered()
    {
        var unanswered = new McpClientStatusReading(Docs.Tool, false, "RegisterAI at 'x' gave no answer: it could not be started", Array.Empty<McpClientReading>());

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(unanswered, ReadAt, true, false), Defaults, NoPasses);

        Assert.False(view.Answered);
        Assert.Null(view.Clients);
        Assert.Contains("gave no answer", view.Problem, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(@"C:\Users\<user>\AppData\Local\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe", @"C:\Users\<user>\AppData\Local\OutlookAI\Setup")]
    [InlineData(@"C:\src\OutlookAI\McpServer\OutlookAI.McpServer\bin\Release\net11.0-windows\OutlookAI.McpServer.exe", null)]
    [InlineData(null, null)]
    [InlineData("", null)]
    public void TheInstallFolderOfAServerIsTheOneAboveItsMcpServerFolder(string? server, string? expected)
    {
        Assert.Equal(expected, HealthReporting.InstallDirOf(server));
    }
}
