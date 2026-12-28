using System.Diagnostics;
using System.Text.RegularExpressions;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The repair that restarts Windows Search (question 260): only when it is stuck or does not run, only through Windows' own
/// prompt, and with one command that takes nothing from anybody. No test starts it.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class RestartWindowsSearchTests
{
    private const string Words = "Restart Windows Search yourself when it hangs";

    private static SearchFixRequest Restart(string? token = null, string? words = null) =>
        new() { Fix = SearchFixNames.RestartWindowsSearch, ConfirmToken = token, UserDirection = words };

    private static SearchFixRefusedException NotRestarted(MailService service, string? token = null, string? words = Words) =>
        Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(Restart(token, words)));

    /// <summary>A Windows Search that stopped moving 23 minutes ago with 1,069 items waiting, as this server has seen it.</summary>
    private static MailService WhileStuck(out SearchWorld world)
    {
        world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = Working(waiting: 1069);
        MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += TimeSpan.FromMinutes(23);
        return service;
    }

    // ================================================================ when it helps

    [Fact]
    public void AStuckWindowsSearch_IsRestartedOnlyAfterTheYes_AndTheLookSaysWhatWindowsWillAsk()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        SearchFixOffer offer = Refused(service).Refusal.Repair!;
        Assert.Equal(new Dictionary<string, object> { ["fix"] = SearchFixNames.RestartWindowsSearch }, offer.Arguments);

        SearchFixOutcome shown = service.FixSearch(Restart());

        Assert.Equal(("needs_yes", 0), (shown.Status, world.WindowsSearchService.Restarts));
        Assert.StartsWith("Nothing was changed yet. Windows Search stopped moving 23 minutes ago while 1,069 items wait. ", shown.Message, StringComparison.Ordinal);
        Assert.Contains("Windows then asks for administrator rights, and the person at this PC has to say yes to that too", shown.Message, StringComparison.Ordinal);
        Assert.Contains("blinking button in the taskbar", shown.Message, StringComparison.Ordinal);

        world.WindowsSearchService.WhileItRestarts = () => world.Windows = Working(waiting: 900);
        SearchFixOutcome done = service.FixSearch(Restart(shown.ConfirmToken));

        Assert.Equal(("done", 1), (done.Status, world.WindowsSearchService.Restarts));
        Assert.Equal("The Windows Search service was stopped and started again. Windows Search says now: processingNotifications, 900 items wait.", done.Message);
        Assert.Contains("This does not say that searches answer again", Assert.Single(done.Advice!), StringComparison.Ordinal);
    }

    [Fact]
    public void AfterTheRestart_TheStandstillBeginsAnew_SoThatTheServiceIsNotCalledStuckAtOnce()
    {
        using MailService service = WhileStuck(out SearchWorld world);

        // Right after the start it says what it said before: as many items wait, and not one has gone in.
        Assert.Equal("done", service.FixSearch(Restart(words: Words)).Status);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        Assert.Equal("windowsSearchWorks", NotRestarted(service).Reason);

        world.Now += TimeSpan.FromMinutes(23);
        Assert.Equal("windowsSearchStuck", Refused(service).Refusal.Reason);
        Assert.Equal(1, world.WindowsSearchService.Restarts);
    }

    [Theory]
    [InlineData(true, "Windows Search does not answer yet, which is usual right after a start.")]
    [InlineData(false, "The service does not run now.")]
    public void AServiceThatDoesNotRun_CanBeStarted_AndSaysLittleRightAfter(bool runsAfterwards, string says)
    {
        SearchWorld world = OneDataFile(out _);
        world.Windows = new WindowsSearchReading { Running = false };
        using MailService service = world.Service();
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("windowsSearchDoesNotRun", SearchFixNames.RestartWindowsSearch), (refusal.Reason, refusal.Repair!.Arguments["fix"]));

        SearchFixOutcome shown = service.FixSearch(Restart());
        Assert.StartsWith("Nothing was changed yet. The Windows Search service does not run. ", shown.Message, StringComparison.Ordinal);
        world.WindowsSearchService.WhileItRestarts = () => world.Windows = new WindowsSearchReading { Running = runsAfterwards, Error = "no answer within 30 seconds" };
        SearchFixOutcome done = service.FixSearch(Restart(shown.ConfirmToken));

        Assert.Equal(1, world.WindowsSearchService.Restarts);
        Assert.EndsWith(says, done.Message, StringComparison.Ordinal);
    }

    // ================================================================ when it does not

    [Theory]
    [InlineData(0, 0L, 0, "windowsSearchWorks", "it is done: idle, with nothing waiting")]
    [InlineData(5, 1350L, 0, "windowsSearchWorks", "it is at work (processingNotifications, 1,350 items wait)")]
    [InlineData(1, 12L, 8, "windowsSearchWorks", "it is at work (paused, 12 items wait)")]
    [InlineData(1, 12L, 9, "windowsSearchPaused", "Windows Search is paused because a person or a program paused it")]
    [InlineData(null, 0L, 0, "windowsSearchDoesNotAnswer", "Windows Search does not answer (no answer within 30 seconds)")]
    public void WhileWindowsSearchWorks_OrIsPausedOnPurpose_OrIsLateWithItsAnswer_ItIsNotRestarted(
        int? status, long waiting, int pausedReason, string reason, string says)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = new WindowsSearchReading
        {
            Status = status, Waiting = waiting, PausedReason = pausedReason, ItemsInIndex = 100, Error = status == null ? "no answer within 30 seconds" : null,
        };
        using MailService service = world.Service();

        SearchFixRefusedException refused = NotRestarted(service);

        Assert.Equal((reason, 0), (refused.Reason, world.WindowsSearchService.Restarts));
        Assert.Contains("and now " + says + ".", refused.Message, StringComparison.Ordinal);
        Assert.Null(refused.Instead);
    }

    [Fact]
    public void AYesGivenWhileItWasStuck_RestartsNothingOnceItMovesAgain()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        string? token = service.FixSearch(Restart()).ConfirmToken;
        world.Windows = Working(waiting: 1068);

        Assert.Equal("windowsSearchWorks", NotRestarted(service, token, words: null).Reason);

        // Nor when something else is wrong with it than what the user said yes to.
        world.Windows = new WindowsSearchReading { Running = false };
        Assert.Equal("stateChanged", NotRestarted(service, token, words: null).Reason);
        Assert.Equal(0, world.WindowsSearchService.Restarts);
    }

    [Fact]
    public void ADisabledService_IsLeftAsItIs_AndNothingIsAskedOfIt()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        world.WindowsSearchService.Disabled = true;
        int counted = world.Times("count");

        SearchFixRefusedException refused = NotRestarted(service);

        Assert.Equal(("serviceDisabled", 0), (refused.Reason, world.WindowsSearchService.Restarts));
        Assert.Contains("is disabled on this PC. Somebody chose that, so no repair changes it.", refused.Message, StringComparison.Ordinal);
        Assert.Contains("services.msc", refused.Message, StringComparison.Ordinal);
        Assert.Equal(counted, world.Times("count"));
    }

    [Fact]
    public void AServiceWindowsDoesNotSayItOf_IsNotTakenForDisabled()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        world.WindowsSearchService.Disabled = null;

        Assert.Equal("done", service.FixSearch(Restart(words: Words)).Status);
    }

    // ================================================================ what can come of it

    [Theory]
    [InlineData((int)ServiceRestart.PromptRefused, "promptRefused", "was refused, or nobody answered it in time")]
    [InlineData((int)ServiceRestart.NotStarted, "notStarted", "Windows did not start the restart (no such file)")]
    [InlineData((int)ServiceRestart.Disabled, "serviceDisabled", "is disabled on this PC")]
    public void WhenNothingWasRestarted_ItIsARefusal_AndTheStandstillGoesOnCounting(int comes, string reason, string says)
    {
        using MailService service = WhileStuck(out SearchWorld world);
        (world.WindowsSearchService.Comes, world.WindowsSearchService.Detail) = ((ServiceRestart)comes, "no such file.");

        SearchFixRefusedException refused = NotRestarted(service);

        Assert.Equal((reason, 1), (refused.Reason, world.WindowsSearchService.Restarts));
        Assert.StartsWith("Nothing was changed: ", refused.Message, StringComparison.Ordinal);
        Assert.Contains(says, refused.Message, StringComparison.Ordinal);
        Assert.Equal("windowsSearchStuck", Refused(service).Refusal.Reason);
    }

    [Theory]
    [InlineData((int)ServiceRestart.DidNotStop, "was asked to stop and did not within two minutes. Restarting the PC ends it.")]
    [InlineData((int)ServiceRestart.DidNotStart, "was stopped and did not run again within a minute. The person at this PC can do it")]
    [InlineData((int)ServiceRestart.Unknown, "What became of the restart is not known (it ended with code 1).")]
    public void WhenItWentHalfWay_TheAnswerSaysWhichHalf(int comes, string says)
    {
        using MailService service = WhileStuck(out SearchWorld world);
        (world.WindowsSearchService.Comes, world.WindowsSearchService.Detail) = ((ServiceRestart)comes, "it ended with code 1");

        SearchFixOutcome partly = service.FixSearch(Restart(words: Words));

        Assert.Equal("partly_done", partly.Status);
        Assert.Contains(says, partly.Message, StringComparison.Ordinal);
    }

    // ================================================================ the command

    [Fact]
    public void TheCommand_IsTheSameForEverybody_FromSystem32_ThroughWindowsOwnPrompt_AndWithoutAWindow()
    {
        ProcessStartInfo start = WindowsSearchService.StartInfo();

        Assert.Equal(Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"), start.FileName);
        Assert.Equal(Environment.SystemDirectory, start.WorkingDirectory);
        Assert.Equal((true, "runas", ProcessWindowStyle.Hidden), (start.UseShellExecute, start.Verb, start.WindowStyle));

        // -NoProfile and no cmdlet: both would run files the user can write, with administrator rights.
        Assert.StartsWith("-NoLogo -NoProfile -NonInteractive -Command \"try{", start.Arguments, StringComparison.Ordinal);
        Assert.Equal(2, start.Arguments.Count(c => c == '"'));
        string script = start.Arguments[(start.Arguments.IndexOf('"', StringComparison.Ordinal) + 1)..^1];
        Assert.DoesNotMatch("[A-Za-z]{3,}-[A-Z][a-z]+", script);
        Assert.Equal(1, Regex.Count(script, "WSearch"));
        Assert.DoesNotContain("Kill", script, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("$env:", script, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void EveryWayTheCommandCanEnd_IsRead()
    {
        int[] codes = Regex.Matches(WindowsSearchService.StartInfo().Arguments, @"exit (\d+)").Select(m => int.Parse(m.Groups[1].Value)).Order().ToArray();

        Assert.Equal(new[] { 0, 1, 10, 11, 12 }, codes);
        Assert.Equal(
            new[] { ServiceRestart.Restarted, ServiceRestart.Unknown, ServiceRestart.DidNotStop, ServiceRestart.DidNotStart, ServiceRestart.Disabled },
            codes.Select(c => WindowsSearchService.OutcomeOf(c)));
        Assert.Equal(ServiceRestart.Unknown, WindowsSearchService.OutcomeOf(null));
    }
}
