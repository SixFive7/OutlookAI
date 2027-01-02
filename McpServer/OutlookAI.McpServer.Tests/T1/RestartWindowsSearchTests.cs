// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.RepairAsks;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The repair that restarts Windows Search: only when it is stuck or does not run, without administrator rights where that
/// does, and else through Windows' own prompt with one command that takes nothing from the caller. No test starts it.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class RestartWindowsSearchTests
{
    private const string Words = "Restart Windows Search yourself when it hangs";

    /// <summary>The indexer's process as the scenes start with it, and the one after a restart.</summary>
    private const int Before = 100;
    private const int After = 200;

    private static SearchFixRequest Restart(string? words = null) =>
        new() { Fix = SearchFixNames.RestartWindowsSearch, UserDirection = words };

    private static SearchFixRefusedException NotRestarted(MailService service) => NotRestarted(service, Restart(Words));

    private static SearchFixRefusedException NotRestarted(MailService service, SearchFixRequest request) =>
        Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(request));

    private static WindowsSearchReading AtWork(int process, long waiting = 1069)
    {
        WindowsSearchReading reading = Working(waiting);
        reading.ProcessId = process;
        return reading;
    }

    /// <summary>A Windows Search that stopped moving 23 minutes ago with 1,069 items waiting, as this server has seen it.</summary>
    private static MailService WhileStuck(out SearchWorld world)
    {
        world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = AtWork(Before);
        MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.GoesBy(service, TimeSpan.FromMinutes(23));
        return service;
    }

    // ================================================================ when it helps

    [Fact]
    public void AStuckWindowsSearch_IsRestartedAfterTheYes_AndHeldBackItSaysWhatWindowsMayAsk()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        SearchFixOffer offer = Refused(service).Refusal.Repair!;
        Assert.Equal(new Dictionary<string, object> { ["fix"] = SearchFixNames.RestartWindowsSearch }, offer.Arguments);

        SearchFixRequest request = Restart();
        string would = HeldBack(service, request);

        Assert.Equal(0, world.WindowsSearchService.Restarts);
        Assert.StartsWith("Windows Search stopped moving 23 minutes ago while 1,069 items wait. ", would, StringComparison.Ordinal);
        Assert.Contains("Windows may ask for administrator rights, and the person at this PC has to say yes to that too", would, StringComparison.Ordinal);
        Assert.Contains("the prompt names the Windows Command Processor, and can show as no more than a blinking button in the taskbar", would, StringComparison.Ordinal);

        world.WindowsSearchService.WhenItStarts = () => world.Windows = AtWork(After, 900);
        SearchFixOutcome done = service.FixSearch(request);

        // It runs, so it is not started by asking it something.
        Assert.Equal(("done", 1, 0, 1), (done.Status, world.WindowsSearchService.Restarts, world.WindowsSearchService.Asked, world.WindowsSearchService.Stops));
        Assert.Equal("The Windows Search service was stopped and started again. Windows Search says now: processingNotifications, 900 items wait.", done.Message);
        Assert.Contains("This does not say that searches answer again", Assert.Single(done.Advice!), StringComparison.Ordinal);
    }

    /// <summary>Whoever restarted it, this server or another one or a person: a new process is not called stuck for what the one before did.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AfterARestart_TheStandstillBeginsAnew(bool byThisServer)
    {
        using MailService service = WhileStuck(out SearchWorld world);

        // Right after the start it says what it said before: as many items wait, and not one has gone in.
        world.WindowsSearchService.WhenItStarts = () => world.Windows = AtWork(After);
        if (byThisServer)
        {
            Assert.Equal("done", service.FixSearch(Restart(words: Words)).Status);
        }
        else
        {
            Assert.Equal("windowsSearchStuck", Refused(service).Refusal.Reason);
            world.Windows = AtWork(After);
        }

        Assert.Equal("behind", Refused(service).Refusal.Reason);
        Assert.Equal("windowsSearchWorks", NotRestarted(service).Reason);

        world.GoesBy(service, TimeSpan.FromMinutes(23));
        Assert.Equal("windowsSearchStuck", Refused(service).Refusal.Reason);
        Assert.Equal(byThisServer ? 1 : 0, world.WindowsSearchService.Restarts);
    }

    /// <summary>The mails a new process has yet to be told of are not called unreadable for how long they stood under the one before.</summary>
    [Fact]
    public void AfterARestart_AMissingMailGetsItsTimeAnew()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = Idle();
        world.Windows.ProcessId = Before;
        using MailService service = world.Service();
        world.StaysOut(service);
        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);

        world.Windows = Idle();
        world.Windows.ProcessId = After;
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.StaysOut(service);
        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        string address = AddressOf(inbox, inbox.InOutlook[^1]);
        Assert.Equal(new[] { address, address }, world.ReadAgain);
    }

    /// <summary>Asking Windows Search something starts it, without administrator rights; only when that does not is the prompt shown.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AServiceThatDoesNotRun_IsStartedByAsking_AndByThePromptOnlyWhenThatFails(bool startsWhenAsked)
    {
        SearchWorld world = OneDataFile(out _);
        world.Windows = new WindowsSearchReading { Running = false };
        using MailService service = world.Service();
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("windowsSearchDoesNotRun", SearchFixNames.RestartWindowsSearch), (refusal.Reason, refusal.Repair!.Arguments["fix"]));

        SearchFixRequest request = Restart();
        Assert.StartsWith(
            "The Windows Search service does not run. The Windows Search service of this PC would be started. As a rule that takes no administrator rights.",
            HeldBack(service, request), StringComparison.Ordinal);
        Assert.Equal((0, 0), (world.WindowsSearchService.Asked, world.WindowsSearchService.Restarts));
        world.WindowsSearchService.StartsWhenAsked = startsWhenAsked;
        world.WindowsSearchService.WhenItStarts = () => world.Windows = new WindowsSearchReading { ProcessId = After, Error = "no answer within 30 seconds" };
        SearchFixOutcome done = service.FixSearch(request);

        // The user said yes to a start, so that is all the prompt is for.
        Assert.Equal((1, startsWhenAsked ? 0 : 1, 0), (world.WindowsSearchService.Asked, world.WindowsSearchService.Restarts, world.WindowsSearchService.Stops));
        Assert.Equal(
            ("done", "The Windows Search service was started. Windows Search does not answer yet, which is usual right after a start."), (done.Status, done.Message));
    }

    [Fact]
    public void AServiceThatDoesNotStartEitherWay_IsNamedAsSuch_WithWhatAPersonCanDo()
    {
        SearchWorld world = OneDataFile(out _);
        world.Windows = new WindowsSearchReading { Running = false };
        world.WindowsSearchService.Comes = ServiceRestart.DidNotStart;
        using MailService service = world.Service();

        SearchFixOutcome partly = service.FixSearch(Restart(words: Words));

        Assert.Equal("partly_done", partly.Status);
        Assert.StartsWith("The Windows Search service did not start. The person at this PC can do it: in Services (services.msc)", partly.Message, StringComparison.Ordinal);
        Assert.EndsWith("The service does not run now.", partly.Message, StringComparison.Ordinal);
    }

    /// <summary>A folder that is not counted says nothing of the service, so neither a failing count nor a slow one stands in the way of its restart.</summary>
    [Theory]
    [InlineData("count", "notChecked", "windowsSearchStuck")]
    [InlineData("folders", "foldersNotAllRead", "foldersNotAllRead")]
    public void WhenNothingCanBeCounted_AStuckServiceIsKnownAllTheSame(string failing, string first, string later)
    {
        SearchWorld world = OneDataFile(out _);
        world.Windows = AtWork(Before);
        world.Before = (step, _) =>
        {
            if (step == failing)
            {
                throw new InvalidOperationException("it broke off");
            }
        };
        using MailService service = world.Service();
        Assert.Equal(first, Refused(service).Refusal.Reason);
        Assert.Equal("windowsSearchWorks", NotRestarted(service).Reason);
        world.GoesBy(service, TimeSpan.FromMinutes(23));
        Assert.Equal(later, Refused(service).Refusal.Reason);
        (int Folders, int Count) counted = (world.Times("folders"), world.Times("count"));

        SearchFixOutcome done = AfterTheYes(service, Restart());

        Assert.Equal(("done", 1), (done.Status, world.WindowsSearchService.Restarts));
        Assert.Equal(counted, (world.Times("folders"), world.Times("count")));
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
        SearchFixRequest request = Restart();
        HeldBack(service, request);
        world.Windows = AtWork(Before, 1068);

        Assert.Equal("windowsSearchWorks", NotRestarted(service, request).Reason);

        // Nor when something else is wrong with it than what the user said yes to.
        world.Windows = new WindowsSearchReading { Running = false };
        Assert.StartsWith("The Windows Search service does not run.", HeldBack(service, request), StringComparison.Ordinal);
        Assert.Equal((0, 0), (world.WindowsSearchService.Asked, world.WindowsSearchService.Restarts));
    }

    /// <summary>
    /// Windows, another program or a person can start the service, and a stuck one can move again, between the look that the yes was checked by and
    /// the repair itself. A service that works is not stopped.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AServiceThatCameBackJustBeforeTheRepair_IsLeftAlone(bool ranBefore)
    {
        using MailService service = WhileStuck(out SearchWorld world);
        if (!ranBefore)
        {
            world.Windows = new WindowsSearchReading { Running = false };
        }

        service.SearchFixes = service.SearchFixes
            .Select(fix => fix.Name == SearchFixNames.RestartWindowsSearch ? new JustBefore(fix, () => world.Windows = AtWork(ranBefore ? Before : After, 900)) : fix).ToList();

        SearchFixRefusedException refused = NotRestarted(service);

        Assert.Equal("windowsSearchWorks", refused.Reason);
        Assert.StartsWith("Nothing was changed. ", refused.Message, StringComparison.Ordinal);
        Assert.Equal((0, 0), (world.WindowsSearchService.Asked, world.WindowsSearchService.Restarts));
    }

    /// <summary>A repair, and what happens between its plan and the repair itself.</summary>
    private sealed class JustBefore : ISearchFix
    {
        private readonly ISearchFix _fix;
        private readonly Action _happens;

        internal JustBefore(ISearchFix fix, Action happens) => (_fix, _happens) = (fix, happens);

        public string Name => _fix.Name;

        public SearchFixPlan Plan(SearchFixRequest request) => _fix.Plan(request);

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            _happens();
            return _fix.Apply(request, plan);
        }
    }

    /// <summary>The user was away for an hour. Nothing moved since they were asked, so it is the same standstill and the yes stands.</summary>
    [Fact]
    public void AYesThatComesAnHourLater_StillRestartsIt()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        SearchFixRequest request = Restart();
        HeldBack(service, request);
        world.Now += TimeSpan.FromHours(1);

        Assert.Equal(("windowsSearchStuck", "done"), (Refused(service).Refusal.Reason, service.FixSearch(request).Status));
    }

    /// <summary>A yes is for the standstill the user was told of. Stuck once more, in the same process or in a new one, is another.</summary>
    [Theory]
    [InlineData(Before, 1068L)]
    [InlineData(After, 1069L)]
    public void AYesGivenForOneStandstill_DoesNotServeForTheNext(int process, long waiting)
    {
        using MailService service = WhileStuck(out SearchWorld world);
        SearchFixRequest request = Restart();
        HeldBack(service, request);
        world.Windows = AtWork(process, waiting);
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.GoesBy(service, TimeSpan.FromMinutes(23));

        HeldBack(service, request);
        Assert.Equal(0, world.WindowsSearchService.Restarts);
        Assert.Equal("done", service.FixSearch(request).Status);
    }

    /// <summary>Stopped, a disabled service would not start again, so no refusal offers the repair and the repair does not do it.</summary>
    [Theory]
    [InlineData(true, "windowsSearchStuck", "Windows Search stopped moving 23 minutes ago while 1,069 items wait, and its service is disabled on this PC")]
    [InlineData(false, "windowsSearchDisabled", "The Windows Search service is disabled on this PC, and does not run")]
    public void ADisabledService_IsNotOfferedARestart_AndIsLeftAsItIs(bool runs, string reason, string says)
    {
        using MailService service = WhileStuck(out SearchWorld world);
        world.WindowsSearchIsDisabled = true;
        if (!runs)
        {
            world.Windows = new WindowsSearchReading { Running = false };
        }

        SearchRefusedException search = Refused(service);
        Assert.Equal((reason, null), (search.Refusal.Reason, search.Refusal.Repair));
        Assert.Contains(says, search.Message, StringComparison.Ordinal);
        Assert.Contains(SearchRefusalTexts.NobodyStartsIt, search.Message, StringComparison.Ordinal);

        SearchFixRefusedException refused = NotRestarted(service);

        Assert.Equal(reason, refused.Reason);
        Assert.Equal("Nothing was changed: " + says + ". " + SearchRefusalTexts.NobodyStartsIt, refused.Message);
        Assert.Equal((0, 0), (world.WindowsSearchService.Asked, world.WindowsSearchService.Restarts));
    }

    [Fact]
    public void AServiceWindowsDoesNotSayItOf_IsNotTakenForDisabled()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        world.WindowsSearchIsDisabled = null;

        Assert.Equal("done", service.FixSearch(Restart(words: Words)).Status);
    }

    // ================================================================ what can come of it

    [Theory]
    [InlineData((int)ServiceRestart.PromptRefused, "promptRefused", "was refused, or nobody answered it in time")]
    [InlineData((int)ServiceRestart.NotStarted, "notStarted", "Windows did not start the restart (no such file)")]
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
    [InlineData((int)ServiceRestart.DidNotStop, "did not stop. Restarting the PC ends it.")]
    [InlineData((int)ServiceRestart.DidNotStart, "was stopped and does not run again. The person at this PC can do it")]
    public void WhenItWentHalfWay_TheAnswerSaysWhichHalf(int comes, string says)
    {
        using MailService service = WhileStuck(out SearchWorld world);
        world.WindowsSearchService.Comes = (ServiceRestart)comes;

        SearchFixOutcome partly = service.FixSearch(Restart(words: Words));

        Assert.Equal("partly_done", partly.Status);
        Assert.Contains(says, partly.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AServiceThatStaysBehind_IsNamed()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        world.WindowsSearchService.StillStopped = new[] { "WMPNetworkSvc", "WorkFolders" };

        SearchFixOutcome partly = service.FixSearch(Restart(words: Words));

        Assert.Equal("partly_done", partly.Status);
        Assert.Contains(
            "was stopped and started again. Services that depend on it were stopped with it, and these are not seen to run again: WMPNetworkSvc, WorkFolders.",
            partly.Message, StringComparison.Ordinal);
    }

    /// <summary>What Windows Search says right after is an extra. Without it the repair has its answer all the same, and the next one can run.</summary>
    [Fact]
    public void AWindowsSearchThatDoesNotAnswerAfterTheRestart_KeepsNobodyWaiting()
    {
        using MailService service = WhileStuck(out SearchWorld world);
        using ManualResetEventSlim answers = new();
        AnswersLate windows = new(service.WindowsSearch, answers);
        service.WindowsSearch = windows;
        service.CheckIndexSeconds = 0;
        world.WindowsSearchService.WhenItStarts = () => windows.IsLate = true;

        SearchFixOutcome done = service.FixSearch(Restart(words: Words));
        windows.IsLate = false;
        answers.Set();

        Assert.Equal(
            ("done", "The Windows Search service was stopped and started again. Windows Search does not answer yet, which is usual right after a start."),
            (done.Status, done.Message));
        world.WindowsSearchService.WhenItStarts = null;
        Assert.True(SpinWait.SpinUntil(() => service.LateQuestions.OpenFor == null, TimeSpan.FromSeconds(30)));

        // It stands still again, which is counted from the first answer on.
        world.GoesBy(service, 3 * DifferenceWatch.NobodyLooked);
        Assert.Equal("done", service.FixSearch(Restart(words: Words)).Status);
    }

    /// <summary>A Windows Search that does not say what it is doing until it is let. It gives up by itself, so that no test waits for ever.</summary>
    private sealed class AnswersLate : IWindowsSearch
    {
        private readonly IWindowsSearch _windows;
        private readonly ManualResetEventSlim _answers;

        internal AnswersLate(IWindowsSearch windows, ManualResetEventSlim answers) => (_windows, _answers) = (windows, answers);

        internal bool IsLate { get; set; }

        public bool? IsRunning() => _windows.IsRunning();

        public bool? IsDisabled() => _windows.IsDisabled();

        public WindowsSearchReading Read()
        {
            return IsLate && !_answers.Wait(TimeSpan.FromSeconds(10)) ? throw new TimeoutException("Somebody waited for this answer.") : _windows.Read();
        }

        public bool? Indexes(string url) => _windows.Indexes(url);

        public IReadOnlyList<bool> ReadAgain(IReadOnlyList<string> urls) => _windows.ReadAgain(urls);
    }

    // ================================================================ the command

    /// <summary>
    /// With administrator rights run three programs of Windows' own, and none is a .NET one: such a program takes over the user's
    /// environment. Each step comes whatever became of the one before, so the services that ran are started again on every way out.
    /// </summary>
    [Fact]
    public void TheCommand_IsWindowsOwn_FromSystem32_ThroughThePrompt_WithoutAWindow_AndStartsAgainWhatItStopped()
    {
        ProcessStartInfo start = WindowsSearchService.StartInfo(new[] { "WMPNetworkSvc", "Work Folders" }, Before, stopFirst: true);

        Assert.Equal(Path.Combine(Environment.SystemDirectory, "cmd.exe"), start.FileName);
        Assert.Equal(Environment.SystemDirectory, start.WorkingDirectory);
        Assert.Equal((true, "runas", ProcessWindowStyle.Hidden), (start.UseShellExecute, start.Verb, start.WindowStyle));

        // /d leaves out the user's own AutoRun command, which would run with administrator rights.
        string net = "\"" + Path.Combine(Environment.SystemDirectory, "net.exe") + "\" ";

        // Whatever net.exe says of the stop, the program that ran before is ended when it still runs, and no other. First with those it started, and
        // then alone, because taskkill lets a program run when one that it started cannot be ended.
        string end = "\"" + Path.Combine(Environment.SystemDirectory, "taskkill.exe") + "\" /f /fi \"PID eq 100\" /im SearchIndexer.exe";
        string starts = net + "start WSearch & " + net + "start \"WMPNetworkSvc\" & " + net + "start \"Work Folders\"\"";
        Assert.Equal("/d /s /c \"" + net + "stop WSearch /y & " + end + " /t & " + end + " & " + starts, start.Arguments);

        // Where Windows does not say which program ran none is ended, and where only a start was approved nothing is stopped either.
        string Without(bool stopFirst) => WindowsSearchService.StartInfo(new[] { "WMPNetworkSvc", "Work Folders" }, null, stopFirst).Arguments;
        Assert.Equal(("/d /s /c \"" + net + "stop WSearch /y & " + starts, "/d /s /c \"" + starts), (Without(stopFirst: true), Without(stopFirst: false)));
    }

    [Theory]
    [InlineData("a&calc")]
    [InlineData("a\" & calc & \"")]
    [InlineData("%TEMP%")]
    [InlineData("a^b")]
    [InlineData("caf\u00e9")]
    public void ANameThatTheCommandProcessorCouldReadAsMore_StaysOutOfTheCommand(string name)
    {
        string With(params string[] dependants) => WindowsSearchService.StartInfo(dependants, Before, stopFirst: true).Arguments;
        Assert.Equal(With(), With(name));
    }
}
