using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

using Xunit;

using Docs = OutlookAI.McpServer.Tests.RegisterAiDocuments;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// outlook_health's registration.registerAi block (Q246): what RegisterAI reads each app to hold, and the
/// record of the last pass in Codex - built from a fake RegisterAI and a record handed in, so no test
/// reads this machine's registry or starts RegisterAI.
/// </summary>
public sealed class RegisterAiHealthTests
{
    [Fact]
    public void TheBlockCarriesEveryAppsReading_AndTheLastPassInCodex()
    {
        var tool = new FakeRegisterAi(Docs.Ran(Docs.Status(
            Docs.Entry("ours", "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe"),
            Docs.Entry("ours", Docs.Server))));
        var last = new McpClientPassReport(McpClientPass.Update, McpClientOutcome.AlreadyRegistered, "none", "Left as it is.", Docs.Server, Docs.CodexPath,
            new DateTime(2026, 12, 15, 9, 30, 0, DateTimeKind.Utc));

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, tool, last);

        Assert.True(view.Answered);
        Assert.Null(view.Problem);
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
        Assert.Equal("2026-12-15T09:30:00.0000000Z", view.CodexLastPass.Utc);
    }

    [Fact]
    public void NoInstallFolderAsksNoRegisterAi_AndSaysSo()
    {
        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(null, null, null);

        Assert.False(view.Answered);
        Assert.Null(view.Clients);
        Assert.Null(view.Path);
        Assert.Null(view.CodexLastPass);
        Assert.Contains("no installed OutlookAI was found", view.Problem, StringComparison.Ordinal);
    }

    [Fact]
    public void ARegisterAiThatGaveNoAnswerListsNoApp_SoNothingReadsAsNotRegistered()
    {
        var tool = new FakeRegisterAi(new RegisterAiRun(1, "Unhandled exception.", "", false, null));

        RegisterAiHealthView view = HealthReporting.ReadRegisterAi(Docs.InstallDir, tool, null);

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
