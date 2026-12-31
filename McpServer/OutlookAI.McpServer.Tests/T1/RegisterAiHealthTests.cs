// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// outlook_health's registration.registerAi block (Q246, Q250, Q252): the reading every process shares, at
/// most ten minutes old, with a row for every app RegisterAI knows; the apps a person switched off; and each
/// app's last check - built from inputs handed in, so no test reads this machine's registry or starts RegisterAI. outlook_health itself
/// never runs RegisterAI; that rule is <see cref="McpClientStatusCacheTests"/>'s.
/// </summary>
public sealed class RegisterAiHealthTests
{
    private static readonly DateTime ReadAt = new DateTime(2026, 12, 15, 9, 30, 0, DateTimeKind.Utc);

    private static readonly McpClientSettings Defaults = new McpClientSettings();

    private static readonly IReadOnlyList<McpClientPassReport> NoPasses = Array.Empty<McpClientPassReport>();

    /// <summary>What RegisterAI reads on a PC with Codex's entry asking, Claude Code's switched off by a rule, and no DeepSeek Harness.</summary>
    private static McpClientStatusReading Reading()
    {
        var tool = new SimulatedRegisterAi();
        tool.Claude.Command = Docs.Server;
        tool.Claude.Standing = "A rule of the project wins over the approval.";
        tool.Codex.Command = Docs.Server;
        tool.Codex.Line = "prompt";
        tool.DeepSeek.Found = false;
        return McpClientRegistrar.ReadStatus(Docs.InstallDir, tool);
    }

    [Fact]
    public void AFreshReadingIsShownWithItsTime_WithEveryAppsName_TheSwitchesAndEachAppsLastCheck()
    {
        var last = new McpClientPassReport("codex", "Codex", McpClientPass.Update, McpClientOutcome.AlreadyRegistered, "none", "Left as it is.", Docs.Server,
            new DateTime(2026, 12, 15, 9, 0, 0, DateTimeKind.Utc));
        var problem = new McpClientPassReport("", "", McpClientPass.Launch, McpClientOutcome.NotAttempted, null, "Nothing was run.", null,
            new DateTime(2026, 12, 15, 9, 5, 0, DateTimeKind.Utc));

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(Reading(), ReadAt, true, false),
            new McpClientSettings(new[] { "claude-code" }, true), new[] { last }, problem);

        Assert.True(view.Answered);
        Assert.Null(view.Problem);
        Assert.Null(view.Refreshing);
        Assert.Equal("2026-12-15T09:30:00.0000000Z", view.ReadUtc);
        Assert.Equal(Docs.Tool, view.Path);
        Assert.Equal(Docs.InstallDir, view.InstallDir);
        Assert.Equal(new[] { ("claude-code", "Claude Code", "ours"), ("codex", "Codex", "ours"), ("deepseek-harness", "DeepSeek Harness", "absent") }, view.Clients!.Select(c => (c.Client, c.Name, c.State)));
        Assert.Equal("A rule of the project wins over the approval.", Assert.Single(view.Clients![0].Advice!));
        RegisterAiClientHealthView codex = view.Clients![1];
        Assert.Equal((Docs.Server, "prompt"), (codex.Command, codex.ToolApproval));
        Assert.NotNull(codex.ClientPath);
        Assert.Null(codex.Advice);
        Assert.Null(codex.Error);
        Assert.Null(view.Clients![2].ClientPath);

        Assert.Equal("claude-code", Assert.Single(view.SwitchedOff!));
        Assert.Equal("approve", view.ToolApproval);

        RegisterAiPassHealthView pass = Assert.Single(view.LastPasses!);
        Assert.Equal(("codex", "Codex", "update", "already_registered", "none", "2026-12-15T09:00:00.0000000Z"), (pass.Client, pass.Name, pass.Pass, pass.Outcome, pass.Action, pass.Utc));
        Assert.Equal((null, null, "launch", "not_attempted", "Nothing was run."), (view.LastProblem!.Client, view.LastProblem.Name, view.LastProblem.Pass, view.LastProblem.Outcome, view.LastProblem.Detail));
    }

    /// <summary>The settings and the records come from the registry, not from RegisterAI, so they are there whatever the reading is.</summary>
    [Fact]
    public void TheSettingsAreThereWithoutAReading_AndNothingToSayIsNoList()
    {
        var none = new McpClientStatusSnapshot(null, null, false, true);

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, none, Defaults, NoPasses, null);

        Assert.Null(view.Clients);
        Assert.Null(view.LastPasses);
        Assert.Null(view.LastProblem);
        Assert.Null(view.SwitchedOff);
        Assert.Equal(McpClientSettings.NobodyChose, view.ToolApproval);
        Assert.Equal("unset", HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, none, new McpClientSettings(null, false), NoPasses, null).ToolApproval);
    }

    /// <summary>The coordinator's rule of 2026-12-15: nothing older than ten minutes is shown as what an app holds.</summary>
    [Fact]
    public void AnOlderReadingIsNotShown_AndTheBlockSaysANewOneIsBeingTaken()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, ReadAt, false, true), Defaults, NoPasses, null);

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
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, null, false, true), Defaults, NoPasses, null);

        Assert.Null(view.ReadUtc);
        Assert.Null(view.Clients);
        Assert.Contains("has not been read yet", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void NoInstallFolderAsksNothing_AndSaysSo()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(null, null, null, Defaults, NoPasses, null);

        Assert.False(view.Answered);
        Assert.Null(view.Clients);
        Assert.Null(view.Path);
        Assert.Null(view.LastPasses);
        Assert.Contains("no installed OutlookAI was found", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void AReadingWhoseRegisterAiGaveNoAnswerListsNoApp_SoNothingReadsAsNotRegistered()
    {
        var unanswered = new McpClientStatusReading(null, new RegisterAiProblem("RegisterAI at 'x' gave no answer: it could not be started"));

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(unanswered, ReadAt, true, false), Defaults, NoPasses, null);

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

    [Fact]
    public void TheRunningServerIsAnExecutable()
    {
        string? path = HealthReporting.CurrentProcessPath();

        Assert.False(string.IsNullOrWhiteSpace(path));
        Assert.EndsWith(".exe", path, StringComparison.OrdinalIgnoreCase);
    }
}
