// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the tests that write draft text drive Outlook with: a COM client, the stops and starts of Outlook, and the watches
/// of its process, its windows and the foreground.
/// <para>
/// What keeps the mailbox safe: every item written is a draft in the test hub (<see cref="LiveStoreWriteGuard"/> refuses any
/// other store before Outlook is asked). It carries <see cref="LiveOutlookTestMailer.SubjectTag"/> and the run's marker in
/// its subject from its first save on (<see cref="Q149ProbeGuards.RefuseSubject"/>), and its EntryID is in the run's list. A
/// change checks the tag, the marker and that list first. A delete goes through
/// <see cref="LiveOutlookTestMailer.DeleteItemByEntryId"/>, which asks for the EntryID, the tag and the marker. The fixture
/// ends with the sweep and the count tripwire. Nothing is addressed to anyone but the hub
/// (<see cref="Q149ProbeGuards.RefuseRecipients"/>), and it is sent only by the product's own send.
/// </para>
/// <para>
/// OUTLOOK.EXE is never killed. <see cref="LiveOutlookRestart"/>, the one stop that the live tests share, ends it as a
/// person would, and only when no inspector is open and every Outbox is empty. When that does not end it, the test fails.
/// </para>
/// <para>
/// No inspector is ever opened on an object that <c>Items.Add</c>, <c>Reply</c> or <c>Forward</c> returned: closing one
/// crashes Outlook about once in 40. Every draft is saved, released and opened again by its EntryID first.
/// </para>
/// </summary>
public static class LiveComposeProbe
{
    /// <summary>How a stop of Outlook names what did not run (<see cref="LiveOutlookRestart.Stop"/>).</summary>
    internal const string Scenario = "the measurement of how draft text is written, which ends and restarts Outlook";

    /// <summary>How long one step on the client's thread may take before the test fails and names it.</summary>
    internal static readonly TimeSpan StepBudget = TimeSpan.FromMinutes(3);

    /// <summary>olFolderDrafts; <see cref="Inbox"/> is olFolderInbox.</summary>
    internal const int Drafts = 16;

    internal const int Inbox = 6;

    /// <summary>OlInspectorClose: olSave 0, olDiscard 1.</summary>
    internal const int OlSave = 0;

    internal const int OlDiscard = 1;

    /// <summary>The properties that make an attachment an inline picture. PR_ATTACH_FLAGS cannot be written, and is not needed.</summary>
    internal const string PrAttachContentId = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";

    internal const string PrAttachmentHidden = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B";

    internal const string PrAttachMimeTag = "http://schemas.microsoft.com/mapi/proptag/0x370E001F";

    /// <summary>Runs <paramref name="work"/> on a thread of its own and fails after <paramref name="budget"/>, naming the step.</summary>
    internal static T Bounded<T>(string step, TimeSpan budget, Func<T> work)
    {
        return LiveOutlookRestart.Bounded("the step '" + step + "'", budget, work);
    }

    /// <summary>
    /// Ends Outlook through <see cref="LiveOutlookRestart.Stop"/>, and throws when that left Outlook alone because a person
    /// is at the keyboard.
    /// </summary>
    internal static void StopOutlook(LiveTestSettings settings, Action<string> log)
    {
        if (!LiveOutlookRestart.Stop(settings, Scenario, log))
        {
            throw new InvalidOperationException("Stood aside for a person at the keyboard: the measurement did not run.");
        }
    }

    /// <summary>
    /// Starts OUTLOOK.EXE as a person does, with its main window, and waits until that window is there and the object model
    /// answers. An Outlook that runs without a window is ended first, so that the test has one that was started normally.
    /// </summary>
    internal static void EnsureWindowedOutlook(LiveTestSettings settings, Action<string> log)
    {
        EnsureWindowedOutlook(settings, log, coldStart: null);
    }

    /// <summary>
    /// As <see cref="EnsureWindowedOutlook(LiveTestSettings, Action{string})"/>, and tells <paramref name="coldStart"/> when
    /// OUTLOOK.EXE was started, when its window came and when its object model first answered.
    /// </summary>
    internal static void EnsureWindowedOutlook(LiveTestSettings settings, Action<string> log, Q180ColdStartWatch? coldStart)
    {
        if (!LiveOutlookRestart.EnsureWindowed(settings, Scenario, log, windowBudget: null, coldStart))
        {
            throw new InvalidOperationException("Stood aside for a person at the keyboard: the measurement did not run.");
        }
    }

    /// <summary>Outlook's top-level windows of class OpusApp: the frame of Word, which is Outlook's editor.</summary>
    internal static int CountOpusAppWindows()
    {
        int count = 0;
        foreach (Q149Native.TopWindow w in Q149Native.OutlookTopWindows())
        {
            if (string.Equals(w.ClassName, "OpusApp", StringComparison.Ordinal))
            {
                count++;
            }
        }

        return count;
    }

    /// <summary>The frames of every OUTLOOK.EXE now (class rctrl_renwnd32); taken before an inspector or an Explorer is made.</summary>
    internal static HashSet<IntPtr> FrameSnapshot()
    {
        return Q149Native.OutlookTopWindows()
            .Where(w => string.Equals(w.ClassName, "rctrl_renwnd32", StringComparison.Ordinal))
            .Select(w => w.Handle)
            .ToHashSet();
    }

    /// <summary>
    /// The frame of an inspector or Explorer that was just made, and how it was found: Outlook named it (IOleWindow), or it
    /// is the one frame that was not there before.
    /// </summary>
    internal static (IntPtr Handle, string FoundBy) FrameOf(object outlookWindowObject, HashSet<IntPtr> framesBefore)
    {
        IntPtr hwnd = NativeWindows.WindowOf(outlookWindowObject);
        if (hwnd != IntPtr.Zero)
        {
            return (hwnd, "IOleWindow");
        }

        List<IntPtr> added = FrameSnapshot().Where(h => !framesBefore.Contains(h)).ToList();
        return added.Count == 1 ? (added[0], "snapshot") : (IntPtr.Zero, "none (" + added.Count.ToString(CultureInfo.InvariantCulture) + " new frames)");
    }
}

/// <summary>
/// Watches one cold start of Outlook: how long until it is ready, what Windows says of it every 100 ms until two seconds
/// after that (<see cref="OutlookLiveness"/>), the moments that the caller names, and every hang, which is a step that did
/// not return in time or the answer "not responding". <see cref="Finish"/> writes it as one line. It touches neither COM nor
/// Outlook's windows.
/// </summary>
internal sealed class Q180ColdStartWatch : IDisposable
{
    private const int SampleMs = 100;
    private const int AfterReadyMs = 2000;

    private readonly Stopwatch _clock = Stopwatch.StartNew();
    private readonly object _gate = new();
    private readonly List<(long Ms, string Verdict)> _samples = new();
    private readonly List<string> _details = new();
    private readonly SortedDictionary<string, long> _milestones = new(StringComparer.Ordinal);
    private readonly List<string> _hangs = new();
    private readonly Thread _sampler;
    private readonly string _kind;
    private readonly string _during;
    private readonly int _iteration;
    private volatile bool _stop;
    private long _readyMs = -1;
    private long _processSeenMs = -1;
    private bool _finished;

    /// <param name="kind">"com" for a start through Outlook.Application, "windowed" for OUTLOOK.EXE started with its window.</param>
    /// <param name="during">The test whose start this is.</param>
    /// <param name="iteration">Which of its starts.</param>
    public Q180ColdStartWatch(string kind, string during, int iteration)
    {
        _kind = kind;
        _during = during;
        _iteration = iteration;
        _sampler = new Thread(Sample) { IsBackground = true, Name = "Q180.ColdStartWatch" };
        _sampler.Start();
    }

    /// <summary>Milliseconds since the start was requested.</summary>
    public long ElapsedMs => _clock.ElapsedMilliseconds;

    /// <summary>Records a moment of the start; of each name the first one counts.</summary>
    public void Milestone(string name)
    {
        lock (_gate)
        {
            if (!_milestones.ContainsKey(name))
            {
                _milestones[name] = _clock.ElapsedMilliseconds;
            }
        }
    }

    /// <summary>The object model gave its first answer. The samples go on for two seconds more.</summary>
    public void Ready()
    {
        Interlocked.CompareExchange(ref _readyMs, _clock.ElapsedMilliseconds, -1);
        Milestone("ready");
    }

    /// <summary>Records a step of the start that did not return in time.</summary>
    public void Hang(string step)
    {
        lock (_gate)
        {
            _hangs.Add(step + " at " + _clock.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) + " ms");
        }
    }

    /// <summary>Stops the samples, two seconds after ready, and writes the line; once, however often it is called.</summary>
    public void Finish(Q149Run run)
    {
        ArgumentNullException.ThrowIfNull(run);
        if (_finished)
        {
            return;
        }

        _finished = true;
        long ready = Interlocked.Read(ref _readyMs);
        if (ready >= 0)
        {
            long wait = ready + AfterReadyMs - _clock.ElapsedMilliseconds;
            if (wait > 0)
            {
                Thread.Sleep((int)Math.Min(wait, AfterReadyMs));
            }
        }

        _stop = true;
        _sampler.Join(TimeSpan.FromSeconds(5));
        Q149Attempt attempt = new(Q149Cells.Q180, _iteration);
        lock (_gate)
        {
            (IReadOnlyList<object[]> changes, int hungSamples, long longestHungMs, long? firstResponsive) = Q180Verdicts.Summarize(_samples);
            attempt.Set("kind", _kind)
                .Set("during", _during)
                .Set("readyMs", ready < 0 ? null : ready)
                .Set("processSeenMs", Interlocked.Read(ref _processSeenMs) < 0 ? null : Interlocked.Read(ref _processSeenMs))
                .Set("firstResponsiveMs", firstResponsive)
                .Set("verdicts", changes.ToArray())
                .Set("verdictDetails", _details.Distinct(StringComparer.Ordinal).Take(12).ToArray())
                .Set("samples", _samples.Count)
                .Set("hungSamples", hungSamples)
                .Set("longestHungMs", longestHungMs)
                .Set("milestones", new SortedDictionary<string, long>(_milestones, StringComparer.Ordinal))
                .Set("hangs", _hangs.Count == 0 ? null : _hangs.ToArray())
                .Set("hung", _hangs.Count > 0 || hungSamples > 0);
        }

        run.Write(attempt);
    }

    public void Dispose()
    {
        _stop = true;
        _sampler.Join(TimeSpan.FromSeconds(5));
    }

    private void Sample()
    {
        while (!_stop)
        {
            long now = _clock.ElapsedMilliseconds;
            long ready = Interlocked.Read(ref _readyMs);
            if (ready >= 0 && now > ready + AfterReadyMs)
            {
                return;
            }

            OutlookLivenessState state = OutlookLiveness.Probe(out string detail);
            if (state != OutlookLivenessState.NotRunning)
            {
                Interlocked.CompareExchange(ref _processSeenMs, now, -1);
            }

            lock (_gate)
            {
                _samples.Add((now, state.ToString()));
                if (_details.Count < 64 && (_details.Count == 0 || !string.Equals(_details[_details.Count - 1], state + ": " + detail, StringComparison.Ordinal)))
                {
                    _details.Add(state + ": " + detail);
                }
            }

            Thread.Sleep(SampleMs);
        }
    }
}

/// <summary>
/// Watches every start of OUTLOOK.EXE during the run, whoever caused it, also one that no test makes itself. Each is
/// followed from when it is first seen until two seconds after Windows calls it responsive, until it ends, or for three
/// minutes. It writes one line for each, to the console only, because it runs past the end of any one test.
/// </summary>
internal sealed class Q180StartObserver : IDisposable
{
    private const int SampleMs = 100;
    private const int AfterResponsiveMs = 2000;
    private const int WatchLimitMs = 180_000;

    private readonly HashSet<int> _known = new();
    private readonly Thread _thread;
    private volatile bool _stop;
    private int _starts;

    public Q180StartObserver()
    {
        foreach (int pid in OutlookPids())
        {
            _ = _known.Add(pid);
        }

        _thread = new Thread(Watch) { IsBackground = true, Name = "Q180.StartObserver" };
        _thread.Start();
    }

    /// <summary>How many starts it has logged.</summary>
    public int Starts => Volatile.Read(ref _starts);

    public void Dispose()
    {
        _stop = true;
        _thread.Join(TimeSpan.FromSeconds(10));
    }

    private void Watch()
    {
        while (!_stop)
        {
            try
            {
                foreach (int pid in OutlookPids())
                {
                    if (_known.Add(pid))
                    {
                        Observe(pid, Interlocked.Increment(ref _starts));
                    }
                }
            }
            catch (Exception ex)
            {
                // This watch must not fail the run; the line says what it missed.
                Console.WriteLine(new Q149Attempt(Q149Cells.Q180, 999).Set("kind", "observed").Set("observerFailure", ex.GetType().Name).ToLine());
            }

            Thread.Sleep(SampleMs);
        }
    }

    private void Observe(int pid, int start)
    {
        Q149Attempt attempt = new(Q149Cells.Q180, 1000 + start);
        attempt.Set("kind", "observed").Set("pid", pid);
        // In UTC from the kernel, so that the machine's time zone plays no part.
        long? createdTicks = ProcessStamp.CreationUtcTicks(pid);
        DateTime? startedUtc = createdTicks == null ? null : new DateTime(createdTicks.Value, DateTimeKind.Utc);
        using (Process? process = TryOpen(pid))
        {

            string? commandLine = Q149Native.TryReadCommandLine(pid);
            attempt.Set("embedding", commandLine == null ? null : commandLine.Contains("Embedding", StringComparison.OrdinalIgnoreCase))
                .Set("firstSeenMsAfterStart", startedUtc == null ? null : (long)(DateTime.UtcNow - startedUtc.Value).TotalMilliseconds);
            List<(long Ms, string Verdict)> samples = new();
            List<string> details = new();
            long? responsiveAt = null;
            bool exited = false;
            Stopwatch watched = Stopwatch.StartNew();
            while (!_stop && watched.ElapsedMilliseconds < WatchLimitMs)
            {
                if (process == null || HasExited(process))
                {
                    exited = true;
                    break;
                }

                long ms = startedUtc == null ? watched.ElapsedMilliseconds : (long)(DateTime.UtcNow - startedUtc.Value).TotalMilliseconds;
                OutlookLivenessState state = OutlookLiveness.Probe(out string detail);
                samples.Add((ms, state.ToString()));
                if (details.Count < 32 && (details.Count == 0 || details[details.Count - 1] != state + ": " + detail))
                {
                    details.Add(state + ": " + detail);
                }

                if (state == OutlookLivenessState.Responsive && responsiveAt == null)
                {
                    responsiveAt = watched.ElapsedMilliseconds;
                }

                if (responsiveAt != null && watched.ElapsedMilliseconds > responsiveAt.Value + AfterResponsiveMs)
                {
                    break;
                }

                Thread.Sleep(SampleMs);
            }

            (IReadOnlyList<object[]> changes, int hungSamples, long longestHungMs, long? firstResponsive) = Q180Verdicts.Summarize(samples);
            attempt.Set("readyMs", firstResponsive)
                .Set("verdicts", changes.ToArray())
                .Set("verdictDetails", details.ToArray())
                .Set("samples", samples.Count)
                .Set("hungSamples", hungSamples)
                .Set("longestHungMs", longestHungMs)
                .Set("exitedBeforeResponsive", exited && firstResponsive == null)
                .Set("neverResponsiveWithin", firstResponsive == null && !exited ? WatchLimitMs : null)
                .Set("hung", hungSamples > 0 || (firstResponsive == null && !exited));
        }

        Console.WriteLine(attempt.ToLine());
    }

    private static Process? TryOpen(int pid)
    {
        try
        {
            return Process.GetProcessById(pid);
        }
        catch (ArgumentException)
        {
            return null;
        }
    }

    private static bool HasExited(Process process)
    {
        try
        {
            return process.HasExited;
        }
        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
        {
            return true;
        }
    }

    private static List<int> OutlookPids()
    {
        Process[] processes = Process.GetProcessesByName("OUTLOOK");
        try
        {
            return processes.Select(p => p.Id).ToList();
        }
        finally
        {
            foreach (Process p in processes)
            {
                p.Dispose();
            }
        }
    }
}

/// <summary>
/// A small window of the test's own that holds the foreground, in place of the program in which a person types while an
/// agent drafts. A window of Outlook that takes the foreground takes that person's keystrokes, also when nobody can see it;
/// so the tests record whether this window still has the foreground after a draft.
/// <para>
/// It sends keys only when a test has it type (<see cref="StartTyping(int)"/>), and then one character that no draft holds,
/// into its own window or into one of Outlook's, never into another program.
/// </para>
/// </summary>
internal sealed class Q149ForegroundHolder : IDisposable
{
    private const uint WsOverlapped = 0x00000000;
    private const uint WsCaption = 0x00C00000;
    private const uint WsVisible = 0x10000000;
    private const uint WmClose = 0x0010;
    private const uint WmDestroy = 0x0002;
    private const uint WmChar = 0x0102;
    private const uint WmActivate = 0x0006;
    private const uint WmKillFocus = 0x0008;
    private const uint WmActivateApp = 0x001C;

    private readonly Thread _thread;
    private readonly ManualResetEventSlim _ready = new(false);
    private readonly string _className = "Q149ForegroundHolder" + Guid.NewGuid().ToString("N");
    private readonly Stopwatch _since = Stopwatch.StartNew();
    private readonly object _gate = new();
    private readonly List<(long Ms, bool Holder, string What)> _foreground = new();
    private readonly List<(long Ms, bool Holder, string What)> _sampled = new();
    private readonly List<(long Ms, IntPtr Window)> _sampledWindows = new();
    private Thread? _sampler;
    private volatile bool _closing;
    private WndProc? _proc;
    private Q149Native.WinEventProc? _onForeground;
    private IntPtr _hwnd;
    private uint _threadId;
    private Thread? _typist;
    private volatile bool _typing;
    private int _received;
    private int _sent;
    private int _skipped;
    private int _failed;
    private IntPtr _alsoTypeInto;
    private int _deactivated;
    private int _lostFocus;
    private int _appDeactivated;
    private int _sentWhileOutlookForeground;
    private int _sentWhileOutlookFocus;
    private string? _skippedTo;
    private bool _kept;
    private readonly uint _watched;
    private readonly List<(long Ms, string What)> _told = new();
    private Q149Native.WinEventProc? _onTold;

    /// <param name="alsoWatch">A window whose program is watched as well (<see cref="ToldSince"/>); none when left out.</param>
    public Q149ForegroundHolder(IntPtr alsoWatch = default)
    {
        _ = NativeWindows.GetWindowThreadProcessId(alsoWatch, out _watched);
        _thread = new Thread(Loop) { IsBackground = true, Name = "Q149.ForegroundHolder" };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
        _ready.Wait(TimeSpan.FromSeconds(10));
        if (_hwnd != IntPtr.Zero)
        {
            _sampler = new Thread(SampleForeground) { IsBackground = true, Name = "Q149.ForegroundSampler" };
            _sampler.Start();
        }
    }

    private delegate IntPtr WndProc(IntPtr hwnd, uint message, IntPtr wParam, IntPtr lParam);

    /// <summary>
    /// The character that is typed: the currency sign, which nothing in the drafts of the tests holds, so that one found in
    /// a draft was typed here.
    /// </summary>
    public const char TypedKey = '\u00A4';

    /// <summary>True when the holder's window exists.</summary>
    public bool Created => _hwnd != IntPtr.Zero;

    /// <summary>The holder's window.</summary>
    public IntPtr Window => _hwnd;

    /// <summary>
    /// How long since <paramref name="mark"/> another window than <paramref name="window"/> was in the foreground, by asking
    /// Windows every 10 ms; for when the person's window is not this one but that of another program.
    /// </summary>
    public long SampledAwayFrom(IntPtr window, long mark)
    {
        lock (_gate)
        {
            bool startsOn = true;
            foreach ((long ms, IntPtr seen) in _sampledWindows)
            {
                if (ms < mark)
                {
                    startsOn = seen == window;
                }
            }

            long away = 0;
            long? leftAt = startsOn ? null : mark;
            foreach ((long ms, IntPtr seen) in _sampledWindows)
            {
                if (ms < mark)
                {
                    continue;
                }

                if (seen != window && leftAt == null)
                {
                    leftAt = ms;
                }
                else if (seen == window && leftAt != null)
                {
                    away += ms - leftAt.Value;
                    leftAt = null;
                }
            }

            if (leftAt != null)
            {
                away += _since.ElapsedMilliseconds - leftAt.Value;
            }

            return away;
        }
    }

    /// <summary>True when the holder's window is the foreground window now.</summary>
    public bool HasForeground => _hwnd != IntPtr.Zero && TestWin32.GetForegroundWindow() == _hwnd;

    /// <summary>The time now on the clock of the foreground records; pass it to <see cref="AwaySince"/> after a draft.</summary>
    public long Mark()
    {
        return _since.ElapsedMilliseconds;
    }

    /// <summary>
    /// The foreground since <paramref name="mark"/>, in two ways: as Windows announced it (EVENT_SYSTEM_FOREGROUND, of every
    /// process), and as it answered when asked every 10 ms. Each gives the changes, and how long in all another window than
    /// this one had the foreground, the time in which a person's keys would have gone elsewhere. Only names of processes,
    /// classes and places of windows.
    /// </summary>
    public (long AwayMs, string[] Changes, long SampledAwayMs, string[] Samples) AwaySince(long mark)
    {
        lock (_gate)
        {
            (long announced, string[] changes) = Away(_foreground, mark, startsOnHolder: true);
            bool sampledStart = true;
            foreach ((long ms, bool holder, _) in _sampled)
            {
                if (ms < mark)
                {
                    sampledStart = holder;
                }
            }

            (long sampled, string[] samples) = Away(_sampled, mark, sampledStart);
            return (announced, changes, sampled, samples);
        }
    }

    private (long AwayMs, string[] Changes) Away(List<(long Ms, bool Holder, string What)> timeline, long mark, bool startsOnHolder)
    {
        long away = 0;
        long? leftAt = startsOnHolder ? null : mark;
        List<string> changes = new();
        foreach ((long ms, bool holder, string what) in timeline)
        {
            if (ms < mark)
            {
                continue;
            }

            changes.Add("+" + ms.ToString(CultureInfo.InvariantCulture) + " " + what);
            if (!holder && leftAt == null)
            {
                leftAt = ms;
            }
            else if (holder && leftAt != null)
            {
                away += ms - leftAt.Value;
                leftAt = null;
            }
        }

        if (leftAt != null)
        {
            away += _since.ElapsedMilliseconds - leftAt.Value;
        }

        return (away, changes.Take(40).ToArray());
    }

    /// <summary>
    /// Brings this window to the foreground as if a person had clicked it, and says whether it has it. It attaches to the
    /// input of the window that has the foreground, because Windows' foreground lock refuses it otherwise.
    /// </summary>
    public bool TakeForeground() => BringForward(_hwnd);

    /// <summary>
    /// As <see cref="TakeForeground"/>, and no program may take the foreground by itself until this window closes or a
    /// person clicks elsewhere. Windows lets the program that had the last click or key come to the front, and after a test
    /// that clicks in Outlook that is Outlook. When it is asked again it lets go first, because Windows refuses a second
    /// lock on top of the first.
    /// </summary>
    public bool KeepForeground()
    {
        LetForegroundGo();
        return TakeForeground() && (_kept = Q149Native.LockSetForegroundWindow(Q149Native.LsfwLock));
    }

    private void LetForegroundGo()
    {
        if (_kept)
        {
            _ = Q149Native.LockSetForegroundWindow(Q149Native.LsfwUnlock);
            _kept = false;
        }
    }

    /// <summary>Brings another program's window to the foreground, as <see cref="TakeForeground"/> does this one. True when it has it.</summary>
    public static bool BringForward(IntPtr window)
    {
        if (window == IntPtr.Zero)
        {
            return false;
        }

        IntPtr current = TestWin32.GetForegroundWindow();
        if (current == window)
        {
            return true;
        }

        TestWin32.TakeForeground(window);
        PumpedStaRunner.PumpedWait(100);
        return TestWin32.GetForegroundWindow() == window;
    }

    /// <summary>
    /// Types as a person would: one <see cref="TypedKey"/> through SendInput every <paramref name="intervalMs"/> ms. That
    /// also keeps Windows' foreground lock in effect, which runs out on a desktop where nobody types. A key goes out only
    /// while this window or one of Outlook's has the foreground, so that none reaches another program.
    /// <see cref="StopTyping"/> ends it.
    /// </summary>
    public void StartTyping(int intervalMs)
    {
        StartTyping(intervalMs, IntPtr.Zero);
    }

    /// <summary>
    /// As <see cref="StartTyping(int)"/>, and also into <paramref name="alsoInto"/> while that has the foreground: the
    /// window of another program in the place of the person's, which then has the last input.
    /// </summary>
    public void StartTyping(int intervalMs, IntPtr alsoInto)
    {
        _ = StopTyping();
        _alsoTypeInto = alsoInto;
        Interlocked.Exchange(ref _received, 0);
        _sent = 0;
        _skipped = 0;
        _failed = 0;
        _sentWhileOutlookForeground = 0;
        _sentWhileOutlookFocus = 0;
        _skippedTo = null;
        _typing = true;
        _typist = new Thread(() => Type(intervalMs)) { IsBackground = true, Name = "Q149.Typist" };
        _typist.Start();
    }

    /// <summary>
    /// Ends the typing. Gives the keys sent, how many of them came to this window, how many were held back because another
    /// program had the foreground and which one, and how many SendInput refused. Null when nothing was typed.
    /// </summary>
    public (int Sent, int ToHolder, int Skipped, int Failed, string? SkippedTo)? StopTyping()
    {
        return StopTypingCounted()?.Keys;
    }

    /// <summary>
    /// As <see cref="StopTyping"/>, and how many keys went out while a window of Outlook had the foreground, and while one
    /// had the keyboard focus (GetGUIThreadInfo), which is where Windows delivers them.
    /// </summary>
    public ((int Sent, int ToHolder, int Skipped, int Failed, string? SkippedTo) Keys, int WhileOutlookForeground, int WhileOutlookFocus)? StopTypingCounted()
    {
        if (_typist == null)
        {
            return null;
        }

        _typing = false;
        _typist.Join(TimeSpan.FromSeconds(5));
        _typist = null;

        // The last keys arrive a moment after SendInput returns.
        Thread.Sleep(200);
        return ((_sent, Volatile.Read(ref _received), _skipped, _failed, _skippedTo), _sentWhileOutlookForeground, _sentWhileOutlookFocus);
    }

    public void Dispose()
    {
        _ = StopTyping();
        LetForegroundGo();
        _closing = true;
        _sampler?.Join(TimeSpan.FromSeconds(2));
        if (_hwnd != IntPtr.Zero)
        {
            _ = TestWin32.PostMessageW(_hwnd, WmClose, IntPtr.Zero, IntPtr.Zero);
        }
        else if (_threadId != 0)
        {
            _ = Q149Native.PostThreadMessage(_threadId, Q149Native.WmQuit, IntPtr.Zero, IntPtr.Zero);
        }

        _thread.Join(TimeSpan.FromSeconds(5));
    }

    private void Loop()
    {
        _threadId = Q149Native.GetCurrentThreadId();
        _proc = Proc;
        WNDCLASSEX windowClass = new()
        {
            Size = (uint)Marshal.SizeOf<WNDCLASSEX>(),
            WndProc = Marshal.GetFunctionPointerForDelegate(_proc),
            Instance = GetModuleHandle(null),
            ClassName = _className,
        };
        if (RegisterClassEx(ref windowClass) != 0)
        {
            _hwnd = CreateWindowEx(0, _className, "Q149 foreground holder", WsOverlapped | WsCaption | WsVisible, 40, 40, 320, 120, IntPtr.Zero, IntPtr.Zero, windowClass.Instance, IntPtr.Zero);
        }

        // Every change of the foreground, to whichever process it goes.
        _onForeground = OnForeground;
        IntPtr hook = _hwnd == IntPtr.Zero
            ? IntPtr.Zero
            : Q149Native.SetWinEventHook(Q149Native.EventSystemForeground, Q149Native.EventSystemForeground, IntPtr.Zero, _onForeground, 0, 0, Q149Native.WinEventOutOfContext);
        _onTold = OnTold;
        IntPtr[] watched = _watched == 0
            ? Array.Empty<IntPtr>()
            : new[] { (Q149Native.EventSystemCaptureStart, Q149Native.EventSystemCaptureEnd), (Q149Native.EventObjectFocus, Q149Native.EventObjectFocus), (Q149Native.EventObjectLocationChange, Q149Native.EventObjectNameChange) }
                .Select(events => Q149Native.SetWinEventHook(events.Item1, events.Item2, IntPtr.Zero, _onTold, _watched, 0, Q149Native.WinEventOutOfContext)).ToArray();
        _ready.Set();
        if (_hwnd == IntPtr.Zero)
        {
            return;
        }

        while (Q149Native.GetMessage(out Q149Native.MSG msg, IntPtr.Zero, 0, 0) > 0)
        {
            Q149Native.TranslateMessage(ref msg);
            Q149Native.DispatchMessage(ref msg);
        }

        foreach (IntPtr installed in watched.Append(hook).Where(h => h != IntPtr.Zero))
        {
            _ = Q149Native.UnhookWinEvent(installed);
        }
    }

    /// <summary>
    /// What Windows told of the watched program since <paramref name="mark"/>: which window took the mouse or let it go,
    /// which got the keyboard, and which of the add-in's controls moved or changed its text.
    /// </summary>
    public string[] ToldSince(long mark)
    {
        lock (_gate)
        {
            return _told.Where(t => t.Ms >= mark).Select(t => "+" + t.Ms.ToString(CultureInfo.InvariantCulture) + " " + t.What).ToArray();
        }
    }

    private void OnTold(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time)
    {
        string? what = eventType switch
        {
            Q149Native.EventSystemCaptureStart => "has the mouse",
            Q149Native.EventSystemCaptureEnd => "lets the mouse go",
            Q149Native.EventObjectFocus => "has the keyboard",
            Q149Native.EventObjectLocationChange when idObject == 0 => "stands at",
            Q149Native.EventObjectNameChange => "says",
            _ => null,
        };
        bool ofTheAddIn = NativeWindows.ClassNameOf(hwnd).StartsWith("WindowsForms10.", StringComparison.Ordinal);
        if (hwnd == IntPtr.Zero || what == null || (!ofTheAddIn && eventType is Q149Native.EventObjectLocationChange or Q149Native.EventObjectNameChange))
        {
            return;
        }

        long at = _since.ElapsedMilliseconds - unchecked(TestWin32.GetTickCount() - (int)time);
        lock (_gate)
        {
            if (_told.Count < 4000)
            {
                _told.Add((at, (ofTheAddIn ? LivePaneTests.PaneControls.Describe(hwnd) : Q149Native.ClassOf(hwnd)) + " " + what + (what == "stands at" ? " " + Q149Native.DescribePlace(hwnd) : string.Empty)));
            }
        }
    }

    private void OnForeground(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time)
    {
        if (hwnd == IntPtr.Zero)
        {
            return;
        }

        long at = _since.ElapsedMilliseconds;
        string what = Q149Native.Describe(hwnd);
        lock (_gate)
        {
            if (_foreground.Count < 4000)
            {
                _foreground.Add((at, hwnd == _hwnd, what));
            }
        }
    }

    private void Type(int intervalMs)
    {
        while (_typing)
        {
            IntPtr foreground = TestWin32.GetForegroundWindow();
            if (foreground == IntPtr.Zero
                || (foreground != _hwnd && (_alsoTypeInto == IntPtr.Zero || foreground != _alsoTypeInto) && Q149Native.OutlookClassOf(foreground) == null))
            {
                _skipped++;
                _skippedTo ??= foreground == IntPtr.Zero ? "none" : Q149Native.Describe(foreground);
            }
            else if (TestInput.Type(TypedKey))
            {
                _sent++;
                _sentWhileOutlookForeground += foreground != _hwnd ? 1 : 0;
                _sentWhileOutlookFocus += FocusIsOutlooks() ? 1 : 0;
            }
            else
            {
                _failed++;
            }

            Thread.Sleep(intervalMs);
        }
    }

    /// <summary>Whether the keyboard focus is in a window of Outlook, where a key would go.</summary>
    private static bool FocusIsOutlooks()
    {
        IntPtr focus = KeyboardIsAt();
        return focus != IntPtr.Zero && Q149Native.OutlookClassOf(focus) != null;
    }

    /// <summary>The window that has the keyboard focus; zero for none.</summary>
    internal static IntPtr KeyboardIsAt()
    {
        GUITHREADINFO info = new() { Size = (uint)Marshal.SizeOf<GUITHREADINFO>() };
        return GetGUIThreadInfo(0, ref info) ? info.Focus : IntPtr.Zero;
    }

    /// <summary>Asks Windows every 10 ms which window has the foreground, and keeps the changes.</summary>
    private void SampleForeground()
    {
        IntPtr last = new(-1);
        while (!_closing)
        {
            IntPtr now = TestWin32.GetForegroundWindow();
            if (now != last)
            {
                last = now;
                long at = _since.ElapsedMilliseconds;
                string what = now == IntPtr.Zero ? "none" : Q149Native.Describe(now);
                lock (_gate)
                {
                    if (_sampled.Count < 4000)
                    {
                        _sampled.Add((at, now == _hwnd, what));
                        _sampledWindows.Add((at, now));
                    }
                }
            }

            Thread.Sleep(10);
        }
    }

    /// <summary>
    /// How often this window lost the foreground by its own messages: it was deactivated (WM_ACTIVATE), lost the keyboard
    /// focus (WM_KILLFOCUS), or another program became the active one (WM_ACTIVATEAPP). That tells a change that Windows
    /// made from one that it only announced.
    /// </summary>
    public (int Deactivated, int LostFocus, int AppDeactivated) Deactivations =>
        (Volatile.Read(ref _deactivated), Volatile.Read(ref _lostFocus), Volatile.Read(ref _appDeactivated));

    private IntPtr Proc(IntPtr hwnd, uint message, IntPtr wParam, IntPtr lParam)
    {
        if (message == WmActivate && (wParam.ToInt64() & 0xFFFF) == 0)
        {
            Interlocked.Increment(ref _deactivated);
        }
        else if (message == WmKillFocus)
        {
            Interlocked.Increment(ref _lostFocus);
        }
        else if (message == WmActivateApp && wParam == IntPtr.Zero)
        {
            Interlocked.Increment(ref _appDeactivated);
        }

        if (message == WmChar && wParam == (IntPtr)TypedKey)
        {
            Interlocked.Increment(ref _received);
            return IntPtr.Zero;
        }

        if (message == WmClose)
        {
            _ = DestroyWindow(hwnd);
            return IntPtr.Zero;
        }

        if (message == WmDestroy)
        {
            PostQuitMessage(0);
            return IntPtr.Zero;
        }

        return DefWindowProc(hwnd, message, wParam, lParam);
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct WNDCLASSEX
    {
        public uint Size;
        public uint Style;
        public IntPtr WndProc;
        public int ClassExtra;
        public int WindowExtra;
        public IntPtr Instance;
        public IntPtr Icon;
        public IntPtr Cursor;
        public IntPtr Background;
        public string? MenuName;
        public string ClassName;
        public IntPtr SmallIcon;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct GUITHREADINFO
    {
        public uint Size;
        public uint Flags;
        public IntPtr Active;
        public IntPtr Focus;
        public IntPtr Capture;
        public IntPtr MenuOwner;
        public IntPtr MoveSize;
        public IntPtr Caret;
        public int CaretLeft;
        public int CaretTop;
        public int CaretRight;
        public int CaretBottom;
    }

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetGUIThreadInfo(uint thread, ref GUITHREADINFO info);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern ushort RegisterClassEx(ref WNDCLASSEX windowClass);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateWindowEx(uint exStyle, string className, string windowName, uint style, int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr param);

    [DllImport("user32.dll")]
    private static extern IntPtr DefWindowProc(IntPtr hwnd, uint message, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DestroyWindow(IntPtr hwnd);

    [DllImport("user32.dll")]
    private static extern void PostQuitMessage(int exitCode);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr GetModuleHandle(string? moduleName);
}

/// <summary>The release of a COM object, and how a failure stands in the result lines.</summary>
internal static class Q149Com
{
    internal static void Release(object? comObject)
    {
        if (comObject != null && Marshal.IsComObject(comObject))
        {
            try
            {
                Marshal.ReleaseComObject(comObject);
            }
            catch (Exception ex) when (ex is InvalidComObjectException or ArgumentException)
            {
            }
        }
    }

    /// <summary>The type, the HRESULT and Outlook's own message, which is a general text and never holds anything of an item.</summary>
    internal static Dictionary<string, object> Failure(Exception ex)
    {
        Exception inner = ex is System.Reflection.TargetInvocationException { InnerException: not null } tie ? tie.InnerException! : ex;
        return new Dictionary<string, object>(StringComparer.Ordinal)
        {
            ["type"] = inner.GetType().Name,
            ["hresult"] = "0x" + inner.HResult.ToString("X8", CultureInfo.InvariantCulture),
            ["message"] = inner.Message.Length > 160 ? inner.Message.Substring(0, 160) : inner.Message,
        };
    }
}

/// <summary>
/// A COM client on a pumped STA thread of its own, as any program has one: none of the product's pins, retries or other
/// routes. It hears Outlook's Quit event and says when it came.
/// </summary>
internal sealed class Q149OutlookClient : IDisposable
{
    private readonly PumpedStaRunner _runner;
    private readonly Stopwatch _clock;
    private object? _app;
    private object? _ns;
    private OutlookQuitSinkRegistration? _registration;
    private long _quitAtMs = -1;
    private bool _disposed;

    private Q149OutlookClient(Stopwatch clock)
    {
        _clock = clock;
        _runner = new PumpedStaRunner("Q149.Probe.Sta");
    }

    /// <summary>When Outlook raised Quit, on the clock of the test; null when it did not.</summary>
    public long? QuitEventAtMs => Interlocked.Read(ref _quitAtMs) < 0 ? null : Interlocked.Read(ref _quitAtMs);

    public bool QuitSinkActive { get; private set; }

    /// <summary>
    /// Creates <c>Outlook.Application</c>, which starts OUTLOOK.EXE with -Embedding when none runs, and logs on to the
    /// default profile. With <paramref name="allowStart"/> false it throws when none runs.
    /// </summary>
    public static Q149OutlookClient Connect(Stopwatch clock, bool allowStart)
    {
        if (!allowStart && LiveOutlookRestart.OutlookProcessCount() == 0)
        {
            throw new InvalidOperationException("Outlook is not running and this step may not start it.");
        }

        Q149OutlookClient client = new(clock);
        try
        {
            LiveComposeProbe.Bounded<object?>("connect", LiveComposeProbe.StepBudget, () =>
            {
                client._runner.Run(() =>
                {
                    Type type = Type.GetTypeFromProgID("Outlook.Application")
                        ?? throw new InvalidOperationException("Outlook.Application ProgID is not registered.");
                    client._app = Activator.CreateInstance(type) ?? throw new InvalidOperationException("Outlook.Application did not create.");
                    dynamic ns = ((dynamic)client._app).GetNamespace("MAPI");
                    client._ns = (object)ns;
                    try
                    {
                        ns.Logon(Type.Missing, Type.Missing, false, false);
                    }
                    catch (COMException)
                    {
                    }

                    try
                    {
                        OutlookQuitSink sink = new(() => Interlocked.CompareExchange(ref client._quitAtMs, client._clock.ElapsedMilliseconds, -1));
                        client._registration = OutlookQuitSink.TryAdvise(client._app, sink);
                        client.QuitSinkActive = client._registration != null;
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        client.QuitSinkActive = false;
                    }
                });
                return null;
            });
            return client;
        }
        catch
        {
            client.Dispose();
            throw;
        }
    }

    /// <summary>Runs <paramref name="work"/> on this client's thread with its Application and NameSpace, within a time limit.</summary>
    public T Run<T>(Func<dynamic, dynamic, T> work, TimeSpan? budget = null)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        return LiveComposeProbe.Bounded("probe step", budget ?? LiveComposeProbe.StepBudget, () => _runner.Run(() => work((dynamic)_app!, (dynamic)_ns!)));
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        try
        {
            LiveComposeProbe.Bounded<object?>("release the probe client", TimeSpan.FromSeconds(60), () =>
            {
                _runner.Run(() =>
                {
                    _registration?.Unadvise();
                    _registration = null;
                    Q149Com.Release(_ns);
                    Q149Com.Release(_app);
                    _ns = null;
                    _app = null;
                });
                return null;
            });
        }
        catch (Exception ex) when (ex is TimeoutException or ObjectDisposedException or InvalidOperationException)
        {
        }

        _runner.Dispose();
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }
}

/// <summary>Watches one OUTLOOK.EXE: its start, its command line, when it ended and with what exit code.</summary>
internal sealed class Q149ProcessWatch : IDisposable
{
    private readonly Process _process;
    private long _exitedAtMs = -1;

    private Q149ProcessWatch(Process process, Stopwatch clock)
    {
        _process = process;
        Pid = process.Id;
        try
        {
            StartTimeUtc = process.StartTime.ToUniversalTime();
        }
        catch (Exception ex) when (ex is Win32Exception or InvalidOperationException or NotSupportedException)
        {
            StartTimeUtc = DateTime.UtcNow;
        }

        CommandLine = Q149Native.TryReadCommandLine(process.Id);
        process.EnableRaisingEvents = true;
        process.Exited += (_, _) => Interlocked.CompareExchange(ref _exitedAtMs, clock.ElapsedMilliseconds, -1);
        if (process.HasExited)
        {
            Interlocked.CompareExchange(ref _exitedAtMs, clock.ElapsedMilliseconds, -1);
        }
    }

    public int Pid { get; }

    public DateTime StartTimeUtc { get; }

    public string? CommandLine { get; }

    /// <summary>True when COM started OUTLOOK.EXE, which -Embedding says.</summary>
    public bool Embedding => CommandLine?.Contains("-Embedding", StringComparison.OrdinalIgnoreCase) == true
        || CommandLine?.Contains("/Embedding", StringComparison.OrdinalIgnoreCase) == true;

    public long? ExitedAtMs => Interlocked.Read(ref _exitedAtMs) < 0 ? null : Interlocked.Read(ref _exitedAtMs);

    public bool HasExited
    {
        get
        {
            try
            {
                return _process.HasExited;
            }
            catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
            {
                return true;
            }
        }
    }

    public int? ExitCode
    {
        get
        {
            try
            {
                return _process.HasExited ? _process.ExitCode : null;
            }
            catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
            {
                return null;
            }
        }
    }

    public double MsSinceStart => (DateTime.UtcNow - StartTimeUtc).TotalMilliseconds;

    /// <summary>The one OUTLOOK.EXE that runs; null when there is not exactly one.</summary>
    public static Q149ProcessWatch? AttachToTheOnlyOutlook(Stopwatch clock)
    {
        Process[] processes = Process.GetProcessesByName("OUTLOOK");
        if (processes.Length != 1)
        {
            foreach (Process p in processes)
            {
                p.Dispose();
            }

            return null;
        }

        return new Q149ProcessWatch(processes[0], clock);
    }

    public bool WaitForExit(int milliseconds)
    {
        try
        {
            return _process.WaitForExit(milliseconds);
        }
        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
        {
            return true;
        }
    }

    public void Dispose()
    {
        _process.Dispose();
    }
}

/// <summary>
/// Every top-level window of one OUTLOOK.EXE that Windows shows while this watches, whether a person could see it there, and
/// every time the foreground went to one. It hears Windows' own events (EVENT_OBJECT_SHOW), so that a window shown for one
/// frame counts too; asking now and then would miss it.
/// </summary>
internal sealed class Q149WindowWatch : IDisposable
{
    private readonly uint _pid;
    private readonly object _gate = new();
    private readonly List<string> _shown = new();
    private readonly Thread _thread;
    private readonly ManualResetEventSlim _ready = new(false);
    private Q149Native.WinEventProc? _callback;
    private uint _threadId;
    private readonly List<string> _events = new();
    private readonly List<string> _onNoMonitor = new();
    private readonly System.Diagnostics.Stopwatch _since = System.Diagnostics.Stopwatch.StartNew();
    private int _shows;
    private int _onScreenShows;
    private int _foregroundToOutlook;

    public Q149WindowWatch(int pid)
    {
        _pid = (uint)pid;
        _thread = new Thread(Loop) { IsBackground = true, Name = "Q149.WindowWatch" };
        _thread.Start();
        _ready.Wait(TimeSpan.FromSeconds(10));
    }

    public int Shows
    {
        get
        {
            lock (_gate)
            {
                return _shows;
            }
        }
    }

    /// <summary>Shows of a window where a person could see it: visible, of real size and not moved off the screen.</summary>
    public int OnScreenShows
    {
        get
        {
            lock (_gate)
            {
                return _onScreenShows;
            }
        }
    }

    public int ForegroundToOutlook
    {
        get
        {
            lock (_gate)
            {
                return _foregroundToOutlook;
            }
        }
    }

    /// <summary>
    /// Every show, hide and move of a top-level window of Outlook, at most 400, as "+120 show rctrl_renwnd32 on 140,90
    /// 1200x800": the milliseconds since the watch began, the event, the class and the place. It says how long a person
    /// could see a window, and nothing of what it showed.
    /// </summary>
    public IReadOnlyList<string> Events
    {
        get
        {
            lock (_gate)
            {
                return _events.ToList();
            }
        }
    }

    /// <summary>
    /// As <see cref="Events"/>, at most 60: each show or move that left a frame of Outlook shown on no monitor
    /// (<see cref="OutlookWindowReadings.ShownOnNoMonitor"/>). Such a window stands in the taskbar and nowhere else, and the
    /// product may not leave one there, not even for a moment.
    /// </summary>
    public IReadOnlyList<string> ShownOnNoMonitor
    {
        get
        {
            lock (_gate)
            {
                return _onNoMonitor.ToList();
            }
        }
    }

    public IReadOnlyList<string> ShownClasses
    {
        get
        {
            lock (_gate)
            {
                return _shown.ToList();
            }
        }
    }

    private void Loop()
    {
        _threadId = Q149Native.GetCurrentThreadId();
        _callback = OnEvent;
        IntPtr show = Q149Native.SetWinEventHook(Q149Native.EventObjectShow, Q149Native.EventObjectHide, IntPtr.Zero, _callback, _pid, 0, Q149Native.WinEventOutOfContext);
        IntPtr moved = Q149Native.SetWinEventHook(Q149Native.EventObjectLocationChange, Q149Native.EventObjectLocationChange, IntPtr.Zero, _callback, _pid, 0, Q149Native.WinEventOutOfContext);
        IntPtr foreground = Q149Native.SetWinEventHook(Q149Native.EventSystemForeground, Q149Native.EventSystemForeground, IntPtr.Zero, _callback, _pid, 0, Q149Native.WinEventOutOfContext);
        _ready.Set();
        while (Q149Native.GetMessage(out Q149Native.MSG msg, IntPtr.Zero, 0, 0) > 0)
        {
            Q149Native.TranslateMessage(ref msg);
            Q149Native.DispatchMessage(ref msg);
        }

        if (show != IntPtr.Zero)
        {
            Q149Native.UnhookWinEvent(show);
        }

        if (moved != IntPtr.Zero)
        {
            Q149Native.UnhookWinEvent(moved);
        }

        if (foreground != IntPtr.Zero)
        {
            Q149Native.UnhookWinEvent(foreground);
        }
    }

    private void OnEvent(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time)
    {
        if (hwnd == IntPtr.Zero || idObject != 0 || idChild != 0)
        {
            return;
        }

        if (Q149Native.GetAncestor(hwnd, Q149Native.GaRoot) != hwnd)
        {
            return;
        }

        lock (_gate)
        {
            string what = eventType switch
            {
                Q149Native.EventSystemForeground => "foreground",
                Q149Native.EventObjectShow => "show",
                Q149Native.EventObjectHide => "hide",
                Q149Native.EventObjectLocationChange => "move",
                _ => "other",
            };

            if (what == "move" && !NativeWindows.IsWindowVisible(hwnd))
            {
                // Nobody can see a hidden window move.
                return;
            }

            string line = "+" + _since.ElapsedMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " + what + " "
                + Q149Native.ClassOf(hwnd) + " " + Q149Native.DescribePlace(hwnd);
            if (_events.Count < 400)
            {
                _events.Add(line);
            }

            if ((eventType == Q149Native.EventObjectShow || eventType == Q149Native.EventObjectLocationChange)
                && _onNoMonitor.Count < 60
                && OutlookWindowReadings.ShownOnNoMonitor(hwnd))
            {
                _onNoMonitor.Add(line);
            }

            if (eventType == Q149Native.EventSystemForeground)
            {
                _foregroundToOutlook++;
                return;
            }

            if (eventType != Q149Native.EventObjectShow)
            {
                return;
            }

            _shows++;
            _shown.Add(Q149Native.ClassOf(hwnd));
            if (Q149Native.IsOnScreen(hwnd))
            {
                _onScreenShows++;
            }
        }
    }

    public void Dispose()
    {
        if (_threadId != 0)
        {
            _ = Q149Native.PostThreadMessage(_threadId, Q149Native.WmQuit, IntPtr.Zero, IntPtr.Zero);
        }

        _ = _thread.Join(TimeSpan.FromSeconds(5));
        _ready.Dispose();
    }
}

/// <summary>
/// Gives Windows its default foreground lock time-out, 200 s, for one test; the test machines have one that never runs out
/// (2147483647 ms). It is set for this session only (<see cref="Q149Native.SetForegroundLockTimeoutMs"/>), read back, and
/// put back when the test ends or on <see cref="Restore"/>. Windows takes the call only from the process that has the
/// foreground, so the window of the test takes it first. The values go on one line of the output.
/// </summary>
internal sealed class Q149ForegroundLock : IDisposable
{
    private readonly Q149ForegroundHolder _holder;
    private readonly Q149Attempt _record;
    private readonly Action<Q149Attempt> _write;
    private readonly long? _original;
    private bool _restored;
    private bool _written;

    private Q149ForegroundLock(Q149ForegroundHolder holder, Q149Attempt record, Action<Q149Attempt> write, long? original)
    {
        _holder = holder;
        _record = record;
        _write = write;
        _original = original;
    }

    /// <summary>
    /// Sets the time-out. When Windows does not read it back, the old value is put back and this throws, because the test
    /// would otherwise measure the test machine's own lock.
    /// </summary>
    public static Q149ForegroundLock Set(Q149ForegroundHolder holder, uint milliseconds, Q149Attempt record, Action<Q149Attempt> write)
    {
        bool holderHad = holder.TakeForeground();
        long? before = Q149Native.ForegroundLockTimeoutMs();
        bool set = Q149Native.SetForegroundLockTimeoutMs(milliseconds, out int error);
        long? readBack = Q149Native.ForegroundLockTimeoutMs();
        record.Set("lockInTheProfile", Q149Native.ForegroundLockTimeoutInTheProfile()?.ToString())
            .Set("lockBeforeMs", before)
            .Set("lockAskedMs", (long)milliseconds)
            .Set("lockSet", set)
            .Set("lockSetError", set ? null : error)
            .Set("lockReadBackMs", readBack)
            .Set("holderHadForegroundWhenSet", holderHad);
        Q149ForegroundLock scope = new(holder, record, write, before);
        if (readBack != milliseconds)
        {
            scope.Dispose();
            throw new InvalidOperationException(string.Format(
                CultureInfo.InvariantCulture,
                "Windows did not take a foreground lock time-out of {0} ms (read back {1}, error {2}), so the test would measure the test machine's own lock.",
                milliseconds,
                readBack?.ToString(CultureInfo.InvariantCulture) ?? "nothing",
                error));
        }

        return scope;
    }

    /// <summary>Puts the test machine's own time-out back; the line is written when the test ends.</summary>
    public void Restore()
    {
        if (_restored)
        {
            return;
        }

        _restored = true;
        bool holderHad = _holder.TakeForeground();
        bool restored = _original != null && Q149Native.SetForegroundLockTimeoutMs((uint)_original.Value, out _);
        _record.Set("lockRestored", restored)
            .Set("lockRestoredMs", Q149Native.ForegroundLockTimeoutMs())
            .Set("holderHadForegroundWhenRestored", holderHad);
    }

    public void Dispose()
    {
        Restore();
        if (!_written)
        {
            _written = true;
            _write(_record);
        }
    }
}

/// <summary>
/// The check that the foreground watch works: another program, Windows PowerShell with a small window, asks Windows for the
/// foreground (<c>SetForegroundWindow</c>) when it is told to, and says what Windows answered and whether it got it. It has
/// to start before the window that holds the foreground exists, because a program that the foreground one starts may take
/// it. It sends no input and touches no mail. Its files are in a folder of their own in the guest's temporary folder.
/// </summary>
internal sealed class Q149ForegroundRequester : IDisposable
{
    private const string Script = @"param([string]$Dir)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class Q223Foreground { [DllImport(""user32.dll"")] public static extern bool SetForegroundWindow(IntPtr window); [DllImport(""user32.dll"")] public static extern IntPtr GetForegroundWindow(); }'
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Q223 requester'
$form.StartPosition = 'Manual'
$form.Left = 420
$form.Top = 40
$form.Width = 320
$form.Height = 120
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 50
$script:deactivated = 0
$script:activated = 0
$form.Add_Deactivate({ $script:deactivated++ })
$form.Add_Activated({ $script:activated++ })
$timer.Add_Tick({
    $request = Join-Path $Dir 'request.txt'
    if (Test-Path -LiteralPath $request) {
        $kind, $id = (Get-Content -LiteralPath $request -Raw).Trim().Split(' ')
        Remove-Item -LiteralPath $request
        if ($kind -eq 'stats') {
            $mine = [Q223Foreground]::GetForegroundWindow() -eq $form.Handle
            Set-Content -LiteralPath (Join-Path $Dir ('answer-' + $id + '.txt')) -Value ('' + $script:deactivated + ' ' + $script:activated + ' ' + $mine)
        }
        else {
            $returned = [Q223Foreground]::SetForegroundWindow($form.Handle)
            Start-Sleep -Milliseconds 300
            $got = [Q223Foreground]::GetForegroundWindow() -eq $form.Handle
            Set-Content -LiteralPath (Join-Path $Dir ('answer-' + $id + '.txt')) -Value ('' + $returned + ' ' + $got)
        }
    }
    if (Test-Path -LiteralPath (Join-Path $Dir 'quit.txt')) {
        $timer.Stop()
        $form.Close()
    }
})
$form.Add_Shown({
    Set-Content -LiteralPath (Join-Path $Dir 'shown.txt') -Value $form.Handle.ToInt64()
    $timer.Start()
})
[System.Windows.Forms.Application]::Run($form)
";

    private readonly string _dir;
    private readonly Process _process;

    private Q149ForegroundRequester(string dir, Process process, IntPtr window)
    {
        _dir = dir;
        _process = process;
        Window = window;
    }

    /// <summary>The window of this program.</summary>
    public IntPtr Window { get; }

    /// <summary>The process of this program, to which the test host hands the foreground (<c>AllowSetForegroundWindow</c>).</summary>
    public int ProcessId => _process.Id;

    /// <summary>Starts the program and waits for its window; throws when none comes within <paramref name="timeout"/>.</summary>
    public static Q149ForegroundRequester Start(TimeSpan timeout)
    {
        string dir = Path.Combine(Path.GetTempPath(), "OutlookAI-Q223-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        string script = Path.Combine(dir, "requester.ps1");
        File.WriteAllText(script, Script, new UTF8Encoding(true));
        ProcessStartInfo start = new("powershell.exe") { UseShellExecute = false, CreateNoWindow = true };
        foreach (string argument in new[] { "-NoProfile", "-ExecutionPolicy", "Bypass", "-Sta", "-File", script, "-Dir", dir })
        {
            start.ArgumentList.Add(argument);
        }

        Process process = Process.Start(start) ?? throw new InvalidOperationException("The program that asks for the foreground did not start.");
        string shown = Path.Combine(dir, "shown.txt");
        Stopwatch waited = Stopwatch.StartNew();
        while (!File.Exists(shown))
        {
            if (waited.Elapsed > timeout || process.HasExited)
            {
                string why = process.HasExited ? "it ended with exit code " + process.ExitCode.ToString(CultureInfo.InvariantCulture) : "no window within " + timeout.TotalSeconds.ToString(CultureInfo.InvariantCulture) + " s";
                process.Dispose();
                throw new InvalidOperationException("The program that asks for the foreground showed no window: " + why + ".");
            }

            Thread.Sleep(100);
        }

        Thread.Sleep(200);
        long handle = long.Parse(File.ReadAllText(shown).Trim(), CultureInfo.InvariantCulture);
        return new Q149ForegroundRequester(dir, process, new IntPtr(handle));
    }

    /// <summary>
    /// Has the program ask for the foreground: what SetForegroundWindow returned, and whether its window had the foreground
    /// 300 ms later. Null and a failure when no answer came in time.
    /// </summary>
    public (bool? Returned, bool? Got, string? Failure) Request(int id, TimeSpan timeout)
    {
        string[]? parts = Ask("take", id, timeout);
        return parts == null
            ? (null, null, "no answer within " + timeout.TotalSeconds.ToString(CultureInfo.InvariantCulture) + " s")
            : parts.Length == 2
                ? (bool.Parse(parts[0]), bool.Parse(parts[1]), null)
                : (null, null, "an answer of another shape: " + string.Join(" ", parts));
    }

    /// <summary>
    /// How often the program's window was deactivated and activated since it started, and whether it has the foreground now;
    /// it changes nothing. Null when no answer came in time.
    /// </summary>
    public (int Deactivated, int Activated, bool Mine)? Stats(int id, TimeSpan timeout)
    {
        string[]? parts = Ask("stats", id, timeout);
        return parts is { Length: 3 }
            ? (int.Parse(parts[0], CultureInfo.InvariantCulture), int.Parse(parts[1], CultureInfo.InvariantCulture), bool.Parse(parts[2]))
            : null;
    }

    private string[]? Ask(string kind, int id, TimeSpan timeout)
    {
        string temporary = Path.Combine(_dir, "request.tmp");
        File.WriteAllText(temporary, kind + " " + id.ToString(CultureInfo.InvariantCulture));
        File.Move(temporary, Path.Combine(_dir, "request.txt"));
        string answer = Path.Combine(_dir, "answer-" + id.ToString(CultureInfo.InvariantCulture) + ".txt");
        Stopwatch waited = Stopwatch.StartNew();
        while (waited.Elapsed < timeout)
        {
            if (File.Exists(answer))
            {
                Thread.Sleep(50);
                return File.ReadAllText(answer).Trim().Split(' ');
            }

            Thread.Sleep(50);
        }

        return null;
    }

    public void Dispose()
    {
        try
        {
            File.WriteAllText(Path.Combine(_dir, "quit.txt"), "quit");
            if (!_process.WaitForExit(10_000))
            {
                // The test's own helper, never Outlook.
                _process.Kill();
            }
        }
        catch (Exception ex) when (ex is IOException || ex is InvalidOperationException || ex is System.ComponentModel.Win32Exception)
        {
        }
        finally
        {
            _process.Dispose();
        }
    }
}

/// <summary>The Windows calls of these tests.</summary>
internal static class Q149Native
{
    internal const uint EventObjectShow = 0x8002;
    internal const uint EventObjectHide = 0x8003;
    internal const uint EventObjectLocationChange = 0x800B;
    internal const uint EventObjectNameChange = 0x800C;
    internal const uint EventObjectFocus = 0x8005;
    internal const uint EventSystemForeground = 0x0003;
    internal const uint EventSystemCaptureStart = 0x0008;
    internal const uint EventSystemCaptureEnd = 0x0009;
    internal const uint WinEventOutOfContext = 0x0000;
    internal const uint GaRoot = 2;
    internal const uint WmQuit = 0x0012;
    internal const int SwShowNoActivate = 4;
    internal delegate void WinEventProc(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time);

    /// <summary>One top-level window of OUTLOOK.EXE.</summary>
    internal sealed record TopWindow(IntPtr Handle, string ClassName, bool Visible, bool OnScreen);

    [StructLayout(LayoutKind.Sequential)]
    internal struct MSG
    {
        public IntPtr Hwnd;
        public uint Message;
        public IntPtr WParam;
        public IntPtr LParam;
        public uint Time;
        public int X;
        public int Y;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct UnicodeString
    {
        public ushort Length;
        public ushort MaximumLength;
        public IntPtr Buffer;
    }

    /// <summary>Every top-level window of every OUTLOOK.EXE.</summary>
    internal static IReadOnlyList<TopWindow> OutlookTopWindows()
    {
        HashSet<uint> pids = new();
        foreach (Process p in Process.GetProcessesByName("OUTLOOK"))
        {
            using (p)
            {
                pids.Add((uint)p.Id);
            }
        }

        List<TopWindow> windows = new();
        if (pids.Count == 0)
        {
            return windows;
        }

        _ = NativeWindows.EnumWindows((hwnd, lParam) =>
        {
            _ = NativeWindows.GetWindowThreadProcessId(hwnd, out uint pid);
            if (pids.Contains(pid))
            {
                windows.Add(new TopWindow(hwnd, ClassOf(hwnd), NativeWindows.IsWindowVisible(hwnd), IsOnScreen(hwnd)));
            }

            return true;
        }, IntPtr.Zero);
        return windows;
    }

    internal static string ClassOf(IntPtr hwnd)
    {
        StringBuilder name = new(64);
        _ = NativeWindows.GetClassNameW(hwnd, name, name.Capacity);
        return name.ToString();
    }

    /// <summary>
    /// Every visible top-level window of Outlook, one line each: its class and place, and of a dialog the labels of its
    /// buttons, which name it without giving its text. For a step that hangs.
    /// </summary>
    internal static string[] DescribeVisibleOutlookWindows()
    {
        return OutlookTopWindows()
            .Where(w => w.Visible)
            .Select(w => w.ClassName + " " + DescribePlace(w.Handle)
                + (IsDialogClass(w.ClassName) ? " buttons " + string.Join("|", ButtonLabels(w.Handle)) : string.Empty))
            .ToArray();
    }

    /// <summary>
    /// Asks every visible dialog of Outlook to close, and gives how many it asked. WM_CLOSE is a dialog's Cancel, never its
    /// OK. For a step on a test guest that waits for a dialog meant for a person.
    /// </summary>
    internal static int CloseVisibleOutlookDialogs()
    {
        int asked = 0;
        foreach (TopWindow w in OutlookTopWindows())
        {
            if (w.Visible && IsDialogClass(w.ClassName))
            {
                WindowProbe.PostClose(w.Handle);
                asked++;
            }
        }

        return asked;
    }

    /// <summary>The dialog classes of Windows, of Office (NUIDialog) and of Word (bosa_sdm_...).</summary>
    internal static bool IsDialogClass(string className)
    {
        return className == "#32770" || className == "NUIDialog" || className.StartsWith("bosa_sdm_", StringComparison.Ordinal);
    }

    private static List<string> ButtonLabels(IntPtr dialog)
    {
        const uint WmGetText = 0x000D;
        const uint SmtoAbortIfHung = 0x0002;
        List<string> labels = new();
        _ = TestWin32.EnumChildWindows(dialog, (child, _) =>
        {
            if (labels.Count < 8 && string.Equals(ClassOf(child), "Button", StringComparison.Ordinal))
            {
                StringBuilder text = new(64);
                if (SendMessageTimeout(child, WmGetText, (IntPtr)text.Capacity, text, SmtoAbortIfHung, 500, out _) != IntPtr.Zero)
                {
                    labels.Add(text.ToString().Replace("&", string.Empty, StringComparison.Ordinal));
                }
            }

            return true;
        }, IntPtr.Zero);
        return labels;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr SendMessageTimeout(IntPtr hwnd, uint message, IntPtr wParam, StringBuilder lParam, uint flags, uint timeoutMs, out IntPtr result);

    /// <summary>Whether a person could see the window: visible, of real size and not moved far off the screen.</summary>
    internal static bool IsOnScreen(IntPtr hwnd)
    {
        if (!NativeWindows.IsWindowVisible(hwnd) || !NativeWindows.GetWindowRect(hwnd, out NativeWindows.RECT r))
        {
            return false;
        }

        if (r.Right <= r.Left || r.Bottom <= r.Top)
        {
            return false;
        }

        return !(r.Left <= ParkX / 2 && r.Top <= ParkY / 2);
    }

    /// <summary>Where a window is, and whether a person could see it there: "on|off|hidden left,top widthxheight".</summary>
    internal static string DescribePlace(IntPtr hwnd)
    {
        if (!NativeWindows.GetWindowRect(hwnd, out NativeWindows.RECT r))
        {
            return "unknown";
        }

        string state = !NativeWindows.IsWindowVisible(hwnd) ? "hidden" : IsOnScreen(hwnd) ? "on" : "off";
        return string.Format(System.Globalization.CultureInfo.InvariantCulture, "{0} {1},{2} {3}x{4}", state, r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top);
    }

    /// <summary>The foreground window as one line: the process that owns it, its class and its place, never its title.</summary>
    internal static string DescribeForeground()
    {
        IntPtr foreground = TestWin32.GetForegroundWindow();
        return foreground == IntPtr.Zero ? "none" : Describe(foreground);
    }

    /// <summary><paramref name="window"/> as one line, as <see cref="DescribeForeground"/> gives it.</summary>
    internal static string Describe(IntPtr window)
    {
        _ = NativeWindows.GetWindowThreadProcessId(window, out uint pid);
        string owner;
        try
        {
            using Process process = Process.GetProcessById((int)pid);
            owner = process.ProcessName;
        }
        catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException)
        {
            // That process has ended.
            owner = "?";
        }

        return owner + " " + ClassOf(window) + " " + DescribePlace(window);
    }

    /// <summary>The class of the foreground window when it is one of Outlook's; null when it is not.</summary>
    internal static string? ForegroundOutlookClass()
    {
        IntPtr foreground = TestWin32.GetForegroundWindow();
        return foreground == IntPtr.Zero ? null : OutlookClassOf(foreground);
    }

    /// <summary>The class of <paramref name="window"/> when it is one of Outlook's; null when it is not.</summary>
    internal static string? OutlookClassOf(IntPtr window)
    {
        _ = NativeWindows.GetWindowThreadProcessId(window, out uint pid);
        try
        {
            using Process owner = Process.GetProcessById((int)pid);
            return string.Equals(owner.ProcessName, "OUTLOOK", StringComparison.OrdinalIgnoreCase) ? ClassOf(window) : null;
        }
        catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>
    /// How long after a person's input Windows keeps other programs from taking the foreground, in milliseconds
    /// (SPI_GETFOREGROUNDLOCKTIMEOUT); null when it cannot be read.
    /// </summary>
    internal static long? ForegroundLockTimeoutMs()
    {
        const uint GetForegroundLockTimeout = 0x2000;
        uint timeout = 0;
        return SystemParametersInfo(GetForegroundLockTimeout, 0, ref timeout, 0) ? timeout : null;
    }

    /// <summary>
    /// Sets the foreground lock time-out for this session only; nothing goes to the user's profile. Windows refuses it to a
    /// process that may not set the foreground window. <paramref name="error"/> is Windows' error when it refused.
    /// </summary>
    internal static bool SetForegroundLockTimeoutMs(uint milliseconds, out int error)
    {
        const uint SetForegroundLockTimeout = 0x2001;
        bool ok = SystemParametersInfoValue(SetForegroundLockTimeout, 0, new IntPtr(milliseconds), 0);
        error = ok ? 0 : Marshal.GetLastWin32Error();
        return ok;
    }

    /// <summary>The foreground lock time-out in the user's profile (HKCU\Control Panel\Desktop), which need not be the one in effect.</summary>
    internal static object? ForegroundLockTimeoutInTheProfile()
    {
        using Microsoft.Win32.RegistryKey? desktop = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Control Panel\Desktop");
        return desktop?.GetValue("ForegroundLockTimeout");
    }

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SystemParametersInfo(uint action, uint param, ref uint value, uint winIni);

    [DllImport("user32.dll", EntryPoint = "SystemParametersInfoW", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SystemParametersInfoValue(uint action, uint param, IntPtr value, uint winIni);

    internal const uint LsfwLock = 1;
    internal const uint LsfwUnlock = 2;

    /// <summary>Keeps every other program from taking the foreground, or lets them again; only the foreground process may ask it.</summary>
    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool LockSetForegroundWindow(uint lockCode);

    /// <summary>Lets <paramref name="processId"/> take the foreground once; only the foreground process may allow it.</summary>
    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool AllowSetForegroundWindow(int processId);

    /// <summary>
    /// Far outside any monitor. OutlookAI release 3.1.0.325 moves Outlook's hidden windows there, and Outlook opens the next
    /// mail in such a window where it stands. The product moves none there; the tests that need such a window put it there
    /// themselves.
    /// </summary>
    internal const int ParkX = -32000;

    /// <summary>See <see cref="ParkX"/>.</summary>
    internal const int ParkY = -32000;

    internal static void Park(IntPtr hwnd)
    {
        _ = NativeWindows.SetWindowPos(hwnd, IntPtr.Zero, ParkX, ParkY, 0, 0, NativeWindows.SWP_NOSIZE | NativeWindows.SWP_NOZORDER | NativeWindows.SWP_NOACTIVATE);
    }

    /// <summary>A process's command line, or null; it tells an Outlook that COM started (-Embedding) from one that a person started.</summary>
    internal static string? TryReadCommandLine(int pid)
    {
        const uint QueryLimitedInformation = 0x1000;
        const int ProcessCommandLineInformation = 60;
        IntPtr process = OpenProcess(QueryLimitedInformation, false, (uint)pid);
        if (process == IntPtr.Zero)
        {
            return null;
        }

        try
        {
            _ = NtQueryInformationProcess(process, ProcessCommandLineInformation, IntPtr.Zero, 0, out int needed);
            if (needed <= 0 || needed > 1 << 20)
            {
                return null;
            }

            IntPtr buffer = Marshal.AllocHGlobal(needed);
            try
            {
                if (NtQueryInformationProcess(process, ProcessCommandLineInformation, buffer, needed, out _) != 0)
                {
                    return null;
                }

                UnicodeString text = Marshal.PtrToStructure<UnicodeString>(buffer);
                return text.Buffer == IntPtr.Zero ? null : Marshal.PtrToStringUni(text.Buffer, text.Length / 2);
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
            }
        }
        finally
        {
            _ = CloseHandle(process);
        }
    }

    [DllImport("user32.dll")]
    internal static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc, WinEventProc callback, uint idProcess, uint idThread, uint flags);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool UnhookWinEvent(IntPtr hook);

    [DllImport("user32.dll")]
    internal static extern int GetMessage(out MSG msg, IntPtr hwnd, uint filterMin, uint filterMax);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool TranslateMessage(ref MSG msg);

    [DllImport("user32.dll")]
    internal static extern IntPtr DispatchMessage(ref MSG msg);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool PostThreadMessage(uint threadId, uint msg, IntPtr wParam, IntPtr lParam);

    [DllImport("kernel32.dll")]
    internal static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    internal static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr OpenProcess(uint access, [MarshalAs(UnmanagedType.Bool)] bool inherit, uint processId);

    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CloseHandle(IntPtr handle);

    [DllImport("ntdll.dll")]
    private static extern int NtQueryInformationProcess(IntPtr process, int informationClass, IntPtr information, int length, out int returnLength);
}
