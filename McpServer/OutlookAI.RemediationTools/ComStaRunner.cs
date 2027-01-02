// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>
/// Which half of an STA run a bound is measuring. The two are apart because they fail for opposite reasons: a
/// slow start is not a stuck run.
/// </summary>
public enum ComStaPhase
{
    /// <summary>
    /// From <c>Thread.Start</c> until the run says Outlook answered
    /// (<see cref="ComStaCheckpoint.OutlookBound"/>). Creating an <c>Outlook.Application</c> can start
    /// OUTLOOK.EXE, which is slow and not stuck, and nothing inside that one COM call can report progress.
    /// </summary>
    StartingOutlook = 0,

    /// <summary>
    /// Outlook has answered and the run does its work. Here silence is a symptom: the work loops report a step
    /// at every safe point, so a run that stopped reporting has stopped making progress.
    /// </summary>
    Working = 1,
}

/// <summary>
/// The two bounds an STA run is held to, and how long it is given to acknowledge a stop.
/// <para>
/// <b>Why two.</b> A cold start of Outlook is not a hang, so it has its own allowance, and the work bound
/// does not start until Outlook has answered. One bound over both would report a slow start as stuck work.
/// The product keeps the same rule in <c>BudgetedSessionProxy</c>: the clock starts after the session is
/// connected.
/// </para>
/// <para>
/// <b><see cref="Work"/> bounds silence, not duration.</b> Every <see cref="ComStaCheckpoint.Step"/> resets
/// it. A build that runs for hours does not trip it while it creates items, and a run wedged inside one COM
/// call does, however young the run is.
/// </para>
/// </summary>
/// <param name="Startup">
/// How long the run may take to reach <see cref="ComStaCheckpoint.OutlookBound"/>. Null is unbounded.
/// </param>
/// <param name="Work">
/// How long the run may go without reporting a step once Outlook has answered. Null is unbounded, which is
/// what the runs over a whole corpus use: a build of tens of thousands of items takes hours, and a build
/// abandoned in the middle of a write leaves a store no manifest describes.
/// </param>
/// <param name="Grace">How long the runner waits, after signalling, for the thread to acknowledge by ending.</param>
public sealed record ComStaBudget(TimeSpan? Startup, TimeSpan? Work, TimeSpan Grace)
{
    /// <summary>Widens (or, at <c>0</c>, removes) the cold-start allowance, in milliseconds.</summary>
    public const string StartupVariable = "OUTLOOKAI_CORPUS_STA_STARTUP_MS";

    /// <summary>Widens (or, at <c>0</c>, removes) the work silence bound, in milliseconds.</summary>
    public const string WorkVariable = "OUTLOOKAI_CORPUS_STA_WORK_MS";

    /// <summary>
    /// How long a cold Outlook start may take before the run is abandoned: ten minutes. With Office LTSC 2024 a
    /// cold start took 4.4 s to a full bind on a test machine, and the product's own budget for it,
    /// <c>ComOperationBudgets.ConnectDeadlineMs</c>, is 180 s, because a large OST on a slow disk is far
    /// slower. This is more generous still: nobody waits for this console, and ten minutes once is cheaper than
    /// a slow disk reported as a failure.
    /// </summary>
    public static readonly TimeSpan DefaultStartup = TimeSpan.FromMinutes(10);

    /// <summary>
    /// How long the thread is given to acknowledge a stop: sixty seconds. The checkpoints sit at loop
    /// boundaries, so acknowledging costs at most one item's worth of COM - a create, a save, a delete, a table
    /// walk - which takes far less on a store that responds at all.
    /// </summary>
    public static readonly TimeSpan DefaultGrace = TimeSpan.FromSeconds(60);

    /// <summary>
    /// The budget for a run whose work silence bound is <paramref name="work"/>, with the cold-start allowance
    /// and the overrides taken from the environment.
    /// </summary>
    public static ComStaBudget For(TimeSpan? work)
        => Resolve(
            work,
            Environment.GetEnvironmentVariable(StartupVariable),
            Environment.GetEnvironmentVariable(WorkVariable));

    /// <summary>
    /// The budget that results from a caller's work bound and two raw environment values; pure, so T1 pins it.
    /// A value is milliseconds, and <c>0</c> means unbounded, for a machine where a cold start takes longer
    /// than the default. A value that cannot be parsed or is negative is ignored, as <c>ComHostPolicy</c> does
    /// with its own.
    /// </summary>
    public static ComStaBudget Resolve(TimeSpan? work, string? startupRaw, string? workRaw)
    {
        TimeSpan? startup = TryReadBound(startupRaw, out TimeSpan? configuredStartup)
            ? configuredStartup
            : DefaultStartup;
        TimeSpan? effectiveWork = TryReadBound(workRaw, out TimeSpan? configuredWork) ? configuredWork : work;
        return new ComStaBudget(startup, effectiveWork, DefaultGrace);
    }

    /// <summary>The bounds in words, for the message an expiry prints.</summary>
    public string Describe()
        => "cold start " + Format(Startup) + ", work silence " + Format(Work) + ", grace " + Format(Grace);

    /// <summary>A bound as an operator reads it: <c>none</c>, <c>45s</c>, <c>10m</c>, <c>1m30s</c>.</summary>
    public static string Format(TimeSpan? bound)
    {
        if (bound == null)
        {
            return "none";
        }

        TimeSpan span = bound.Value;
        if (span.TotalMinutes < 1)
        {
            return span.TotalSeconds.ToString("0.#", CultureInfo.InvariantCulture) + "s";
        }

        int minutes = (int)span.TotalMinutes;
        return span.Seconds == 0
            ? minutes.ToString(CultureInfo.InvariantCulture) + "m"
            : minutes.ToString(CultureInfo.InvariantCulture) + "m"
                + span.Seconds.ToString(CultureInfo.InvariantCulture) + "s";
    }

    private static bool TryReadBound(string? raw, out TimeSpan? bound)
    {
        bound = null;
        if (!long.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out long milliseconds)
            || milliseconds < 0)
        {
            return false;
        }

        bound = milliseconds == 0 ? null : TimeSpan.FromMilliseconds(milliseconds);
        return true;
    }
}

/// <summary>
/// The cancellation signal an STA run carries, and the only sanctioned way its loops step.
/// <para>
/// <b>One call does two jobs.</b> Every safe point is both the place a run may stop and the place it shows it
/// is alive. With two calls a loop could make the one and forget the other.
/// </para>
/// <para>
/// <b>Prefer <see cref="Steps{T}"/> to <see cref="Step"/>.</b> Iterating through <see cref="Steps{T}"/> makes
/// the check part of the loop's own enumerator, so the loop cannot be written without it. <see cref="Step"/> is
/// for the <c>while</c> loops that walk a COM table.
/// </para>
/// <para>
/// <b>A stop is a break, never an abort.</b> A .NET thread cannot be safely aborted, and
/// <c>Thread.Interrupt</c> only unblocks waits. Breaking at a loop boundary also leaves the store in a state
/// the manifest describes, because every write loop records its item before the next iteration begins.
/// </para>
/// </summary>
public sealed class ComStaCheckpoint
{
    private readonly object _gate = new();
    private readonly CancellationToken _token;
    private long _lastSignOfLife = Stopwatch.GetTimestamp();
    private ComStaPhase _phase = ComStaPhase.StartingOutlook;
    private string? _label;
    private long _labelSteps;
    private long _totalSteps;
    private string? _profileName;

    internal ComStaCheckpoint(CancellationToken token) => _token = token;

    /// <summary>
    /// The run's cancellation token, for anything that takes a <see cref="CancellationToken"/>. It is the
    /// signal <see cref="Step"/> reports.
    /// </summary>
    public CancellationToken Token => _token;

    /// <summary>Whether the run has been asked to stop. <see cref="Step"/> returning false says the same thing.</summary>
    public bool Stopping => _token.IsCancellationRequested;

    /// <summary>
    /// The MAPI profile this run bound, as <c>NameSpace.CurrentProfileName</c> reported it, or
    /// null when it could not be read. Null also means the run never got that far.
    /// </summary>
    public string? ProfileName
    {
        get
        {
            lock (_gate)
            {
                return _profileName;
            }
        }
    }

    /// <summary>
    /// Records one safe point of <paramref name="what"/> and answers whether the run may continue. False means
    /// stop now, at this boundary, and unwind through the <c>finally</c> blocks that release COM references and
    /// delete throwaway items.
    /// <para>
    /// The step is counted only when the answer is yes, so the count is what the run did and not what it was
    /// about to try.
    /// </para>
    /// </summary>
    public bool Step(string what)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(what);
        lock (_gate)
        {
            // Asking is itself a sign of life: a loop that is told to stop must not look stalled while it
            // unwinds.
            _lastSignOfLife = Stopwatch.GetTimestamp();
            if (_token.IsCancellationRequested)
            {
                return false;
            }

            if (!string.Equals(_label, what, StringComparison.Ordinal))
            {
                _label = what;
                _labelSteps = 0;
            }

            _labelSteps++;
            _totalSteps++;
            return true;
        }
    }

    /// <summary>
    /// <paramref name="source"/>, one <see cref="Step"/> per element, ending the iteration as soon as the run
    /// is asked to stop. Every loop over a collection uses this.
    /// </summary>
    public IEnumerable<T> Steps<T>(IEnumerable<T> source, string what)
    {
        ArgumentNullException.ThrowIfNull(source);
        foreach (T item in source)
        {
            if (!Step(what))
            {
                yield break;
            }

            yield return item;
        }
    }

    /// <summary>
    /// Says that Outlook has answered and names the profile it is logged on to. Here the cold-start allowance
    /// ends and the work silence bound begins. One place calls it, <c>ComCorpusMailbox.BindNamespace</c>.
    /// <para>
    /// A run that never called it would stay under the cold-start allowance: it would wait longer, and not
    /// abandon a live COM session.
    /// </para>
    /// </summary>
    public void OutlookBound(string? profileName)
    {
        lock (_gate)
        {
            _profileName = profileName;
            _phase = ComStaPhase.Working;
            _lastSignOfLife = Stopwatch.GetTimestamp();
        }
    }

    internal ComStaPhase Phase
    {
        get
        {
            lock (_gate)
            {
                return _phase;
            }
        }
    }

    internal TimeSpan Silence
    {
        get
        {
            lock (_gate)
            {
                return Stopwatch.GetElapsedTime(_lastSignOfLife);
            }
        }
    }

    /// <summary>How far the run got, in a sentence, for the message an expiry prints.</summary>
    internal string DescribeProgress()
    {
        lock (_gate)
        {
            if (_label == null)
            {
                return _phase == ComStaPhase.StartingOutlook
                    ? "It never got past starting Outlook, so it had attempted nothing in the store"
                    : "Outlook answered but the run reported no work step at all";
            }

            return string.Create(
                CultureInfo.InvariantCulture,
                $"It got as far as {_labelSteps:N0} '{_label}' step(s) ({_totalSteps:N0} step(s) in all)");
        }
    }
}

/// <summary>
/// An STA run that was abandoned because a bound expired, and whether the thread stopped.
/// <see cref="Acknowledged"/> false is the dangerous state: a COM session still works on the store after the
/// caller has been told that the operation failed.
/// </summary>
public sealed class ComStaTimeoutException : TimeoutException
{
    /// <summary>Creates the exception. See the properties for what each part means.</summary>
    public ComStaTimeoutException(
        string message, bool acknowledged, ComStaPhase phase, string progress, Exception? innerException)
        : base(message, innerException)
    {
        Acknowledged = acknowledged;
        Phase = phase;
        Progress = progress;
    }

    /// <summary>Creates the exception with no detail, for the framework's exception shape.</summary>
    public ComStaTimeoutException()
        : this("The STA operation timed out.", false, ComStaPhase.Working, string.Empty, null)
    {
    }

    /// <summary>Creates the exception with a message only, for the framework's exception shape.</summary>
    public ComStaTimeoutException(string message)
        : this(message, false, ComStaPhase.Working, string.Empty, null)
    {
    }

    /// <summary>
    /// Creates the exception with a message and a cause, for the framework's exception shape.
    /// </summary>
    public ComStaTimeoutException(string message, Exception? innerException)
        : this(message, false, ComStaPhase.Working, string.Empty, innerException)
    {
    }

    /// <summary>
    /// True when the thread ended within the grace period: it unwound through its own <c>finally</c> blocks,
    /// released its Outlook references, and nothing from this run still touches the store. False when it did
    /// not - see the class summary.
    /// </summary>
    public bool Acknowledged { get; }

    /// <summary>Which bound expired.</summary>
    public ComStaPhase Phase { get; }

    /// <summary>How far the run had got, as <see cref="ComStaCheckpoint.DescribeProgress"/> describes it.</summary>
    public string Progress { get; }
}

/// <summary>
/// Runs a delegate on a dedicated STA thread under <see cref="ComStaBudget"/>, and, when a bound expires,
/// signals the thread and waits for it.
/// <para>
/// It does not walk away from the thread. An abandoned one would keep its Outlook references and go on driving
/// Outlook until the process exits; the probes create and delete mail, so the store would change after the
/// caller was told the run had stopped, and a caller that tries again would put two writers on one store.
/// </para>
/// <para>
/// So it cancels, waits <see cref="ComStaBudget.Grace"/>, and reports which of two things happened: the run
/// stopped after N steps, or it did not acknowledge, and then nobody may start another one on that store.
/// </para>
/// </summary>
public static class ComStaRunner
{
    /// <summary>
    /// How often the runner looks at the clock: short enough to report an expiry promptly, long enough to cost
    /// nothing next to a COM call.
    /// </summary>
    internal static readonly TimeSpan PollInterval = TimeSpan.FromMilliseconds(250);

    /// <summary>Runs <paramref name="work"/> on a dedicated STA thread under <paramref name="budget"/>.</summary>
    /// <typeparam name="T">What the work returns.</typeparam>
    /// <param name="operation">
    /// What this run is, in words, for the message an expiry prints - "corpus build", "corpus placement
    /// probe" - so that the message says which run it was.
    /// </param>
    /// <param name="budget">The two bounds and the grace period.</param>
    /// <param name="work">
    /// The COM work. It is handed the checkpoint and must step through its loops with it: a body that never
    /// steps cannot be stopped.
    /// </param>
    /// <returns>What the work returned, when it finished within its bounds.</returns>
    /// <exception cref="ComStaTimeoutException">A bound expired. Read <see cref="ComStaTimeoutException.Acknowledged"/>.</exception>
    /// <exception cref="InvalidOperationException">The work threw.</exception>
    public static T Run<T>(string operation, ComStaBudget budget, Func<ComStaCheckpoint, T> work)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(operation);
        ArgumentNullException.ThrowIfNull(budget);
        ArgumentNullException.ThrowIfNull(work);

        // Not a using: a thread that did not acknowledge still reads this token. It is disposed on every path
        // where the thread has finished.
        var stopping = new CancellationTokenSource();
        var checkpoint = new ComStaCheckpoint(stopping.Token);
        T result = default!;
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                result = work(checkpoint);
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        })
        {
            IsBackground = true,
            Name = "OutlookAI.Corpus.Sta",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();

        if (WaitWithinBounds(thread, checkpoint, budget, out ComStaPhase expiredIn, out TimeSpan silence))
        {
            stopping.Dispose();
            if (failure != null)
            {
                throw new InvalidOperationException(operation + " failed.", failure);
            }

            return result;
        }

        // Signal, then wait: the caller is not told that this failed until it is known whether something is
        // still writing.
        stopping.Cancel();
        var acknowledging = Stopwatch.StartNew();
        bool acknowledged = thread.Join(budget.Grace);
        acknowledging.Stop();

        // One snapshot for both the message and the property, taken after the join, so that the two agree also
        // while the thread still moves.
        string progress = checkpoint.DescribeProgress();
        if (acknowledged)
        {
            stopping.Dispose();
        }

        throw new ComStaTimeoutException(
            ExpiryMessage(operation, budget, progress, expiredIn, silence, acknowledged, acknowledging.Elapsed),
            acknowledged,
            expiredIn,
            progress,
            acknowledged ? failure : null);
    }

    /// <summary>
    /// Waits for the thread, watching the bound the run is under at that moment. True when the thread ended on
    /// its own; false when a bound expired, and then <paramref name="expiredIn"/> says which and
    /// <paramref name="silence"/> how long the run had been quiet.
    /// </summary>
    private static bool WaitWithinBounds(
        Thread thread,
        ComStaCheckpoint checkpoint,
        ComStaBudget budget,
        out ComStaPhase expiredIn,
        out TimeSpan silence)
    {
        while (true)
        {
            if (thread.Join(PollInterval))
            {
                expiredIn = checkpoint.Phase;
                silence = TimeSpan.Zero;
                return true;
            }

            // Read the phase again every tick: a cold start that finishes hands the run over to the work bound,
            // and a run that is still starting is never judged by it.
            ComStaPhase phase = checkpoint.Phase;
            TimeSpan? bound = phase == ComStaPhase.StartingOutlook ? budget.Startup : budget.Work;
            TimeSpan quiet = checkpoint.Silence;
            if (bound != null && quiet >= bound.Value)
            {
                expiredIn = phase;
                silence = quiet;
                return false;
            }
        }
    }

    private static string ExpiryMessage(
        string operation,
        ComStaBudget budget,
        string progress,
        ComStaPhase expiredIn,
        TimeSpan silence,
        bool acknowledged,
        TimeSpan acknowledgingTook)
    {
        string what = expiredIn == ComStaPhase.StartingOutlook
            ? "was still starting Outlook after " + ComStaBudget.Format(silence)
                + " (the cold-start allowance; a cold start is slow, not stuck, so this bound is separate "
                + "from the work one)"
            : "reported no progress for " + ComStaBudget.Format(silence)
                + " (the work silence bound, which every safe point in the run resets)";

        string outcome = acknowledged
            ? "It ACKNOWLEDGED the stop after " + ComStaBudget.Format(acknowledgingTook)
                + ", unwound through its own finally blocks and released Outlook: nothing from this run is still "
                + "writing to the store."
            : "IT DID NOT ACKNOWLEDGE THE STOP within " + ComStaBudget.Format(budget.Grace)
                + ". THE STA THREAD IS STILL RUNNING AND STILL HOLDS OUTLOOK REFERENCES - an abandoned COM session "
                + "that may go on creating, moving or deleting items in this store until this process exits. Do NOT "
                + "re-run this command against the same store while this process lives: two writers against one "
                + "store is the outcome this bound exists to prevent. Let the process exit first.";

        return operation + " timed out: it " + what + ". " + progress + ". " + outcome
            + " Bounds: " + budget.Describe() + " - set " + ComStaBudget.StartupVariable + " or "
            + ComStaBudget.WorkVariable + " (milliseconds; 0 removes the bound) to widen them.";
    }
}
