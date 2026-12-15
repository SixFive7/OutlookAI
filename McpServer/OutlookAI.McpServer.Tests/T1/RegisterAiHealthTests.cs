using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// outlook_health's registration.registerAi block (Q246): the reading every process shares, at most ten
/// minutes old, and the record of the last pass in Codex - built from inputs handed in, so no test reads
/// this machine's registry or starts RegisterAI. outlook_health itself never runs RegisterAI; that rule
/// is <see cref="McpClientStatusCacheTests"/>'s.
/// </summary>
public sealed class RegisterAiHealthTests
{
    private static readonly DateTime ReadAt = new DateTime(2026, 12, 15, 9, 30, 0, DateTimeKind.Utc);

    private static McpClientStatusReading Reading() => new McpClientStatusReading(
        Docs.Tool,
        true,
        null,
        new[]
        {
            new McpClientReading("claude-code", "ours", "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe", Docs.Server, Docs.ClaudePath, Docs.ClaudeConfig, null, Array.Empty<string>()),
            new McpClientReading("codex", "ours", Docs.Server, Docs.Server, Docs.CodexPath, Docs.CodexConfig, null, Array.Empty<string>()),
        });

    [Fact]
    public void AFreshReadingIsShownWithItsTime_AndTheLastPassInCodex()
    {
        var last = new McpClientPassReport(McpClientPass.Update, McpClientOutcome.AlreadyRegistered, "none", "Left as it is.", Docs.Server, Docs.CodexPath,
            new DateTime(2026, 12, 15, 9, 0, 0, DateTimeKind.Utc));

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(Reading(), ReadAt, true, false), last);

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
        Assert.Equal("update", view.CodexLastPass!.Pass);
        Assert.Equal("already_registered", view.CodexLastPass.Outcome);
        Assert.Equal("none", view.CodexLastPass.Action);
        Assert.Equal("2026-12-15T09:00:00.0000000Z", view.CodexLastPass.Utc);
    }

    /// <summary>The coordinator's rule of 2026-12-15: nothing older than ten minutes is shown as what an app holds.</summary>
    [Fact]
    public void AnOlderReadingIsNotShown_AndTheBlockSaysANewOneIsBeingTaken()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, ReadAt, false, true), null);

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
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(null, null, false, true), null);

        Assert.Null(view.ReadUtc);
        Assert.Null(view.Clients);
        Assert.Contains("has not been read yet", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void NoInstallFolderAsksNothing_AndSaysSo()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(null, null, null, null);

        Assert.False(view.Answered);
        Assert.Null(view.Clients);
        Assert.Null(view.Path);
        Assert.Null(view.CodexLastPass);
        Assert.Contains("no installed OutlookAI was found", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void AReadingWhoseRegisterAiGaveNoAnswerListsNoApp_SoNothingReadsAsNotRegistered()
    {
        var unanswered = new McpClientStatusReading(Docs.Tool, false, "RegisterAI at 'x' gave no answer: it could not be started", Array.Empty<McpClientReading>());

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, Docs.Tool, new McpClientStatusSnapshot(unanswered, ReadAt, true, false), null);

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
