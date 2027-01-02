// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Threading;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>A look at one folder beside the searches, under way or waiting for its turn.</summary>
    internal sealed class LookUnderWay
    {
        internal LookUnderWay(string folder, int number, int seconds, int? heldAtStep = null)
        {
            Folder = folder;
            Number = number;
            Seconds = seconds;
            HeldAtStep = heldAtStep;
        }

        internal string Folder { get; }

        /// <summary>Which look it is, of all this server took.</summary>
        internal int Number { get; }

        /// <summary>In how many seconds it is done, as far as is known.</summary>
        internal int Seconds { get; }

        /// <summary>See <see cref="FolderLooker.HeldAtStep"/>.</summary>
        internal int? HeldAtStep { get; }
    }

    /// <summary>
    /// Looks beside the searches at the folders a search needs mail by mail and that are too large to look at while somebody waits:
    /// 88,037 mails took 9 to 38 seconds. One folder at a time, on a thread of its own below normal priority, and in steps: while a caller
    /// of this server waits for an answer no step begins, so that it waits for one step at most.
    /// </summary>
    internal sealed class FolderLooker : IDisposable
    {
        /// <summary>How many mails a look is taken to cover in a second, well below the 2,300 to 10,000 that were measured.</summary>
        internal const int MailsASecond = 1_000;

        /// <summary>The shortest and the longest time a look is said to take, and so the longest a search waits before it looks whether it goes on.</summary>
        internal const int FewestSeconds = 10;

        /// <summary>See <see cref="FewestSeconds"/>.</summary>
        internal const int MostSeconds = 300;

        private readonly object _lock = new object();
        private readonly List<Job> _waiting = new List<Job>();
        private readonly Dictionary<string, Exception> _failed = new Dictionary<string, Exception>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<Caller> _callers = new HashSet<Caller>();
        private readonly AsyncLocal<Caller?> _caller = new AsyncLocal<Caller?>();
        private Job? _running;
        private bool _working;
        private bool _disposed;
        private bool _standsAside;
        private int _steps;
        private int _begun;
        private int _done;

        /// <summary>Runs the work beside the caller, which a test replaces.</summary>
        internal Action<Action> Start { get; set; } = StartThread;

        private static void StartThread(Action work)
        {
            // Without this the thread would keep the time limit and the cancellation of the request that asked for the look.
            using (ExecutionContext.SuppressFlow())
            {
                new Thread(() => work()) { IsBackground = true, Priority = ThreadPriority.BelowNormal, Name = "OutlookAI looks at folders" }.Start();
            }
        }

        /// <summary>For as long as somebody waits for an answer of this server: no step of a look begins until this is disposed.</summary>
        internal IDisposable StandAside()
        {
            Caller caller = new Caller(this);
            lock (_lock)
            {
                _callers.Add(caller);
            }

            return _caller.Value = caller;
        }

        /// <summary>How many looks have ended.</summary>
        internal int Done
        {
            get
            {
                lock (_lock)
                {
                    return _done;
                }
            }
        }

        /// <summary>
        /// How many steps were taken when the look under way began to stand aside for a caller; null while none does. The same number twice says
        /// that no look got on between the two.
        /// </summary>
        internal int? HeldAtStep
        {
            get
            {
                lock (_lock)
                {
                    return _standsAside ? _steps : (int?)null;
                }
            }
        }

        /// <summary>
        /// Has the caller wait for up to <paramref name="most"/>, and no longer than until more looks have ended than <paramref name="done"/>.
        /// Meanwhile it does not count as one that waits for an answer, so that a look can go on. False when the mail server is closing.
        /// </summary>
        /// <exception cref="OperationCanceledException">The caller went away.</exception>
        internal bool Wait(TimeSpan most, int done, CancellationToken cancelled)
        {
            using (cancelled.Register(WakeAll))
            {
                lock (_lock)
                {
                    Caller? caller = _caller.Value;
                    bool counted = caller != null && _callers.Remove(caller);
                    Monitor.PulseAll(_lock);
                    try
                    {
                        DateTime until = MonotonicClock.UtcNow + most;
                        for (TimeSpan left = most; left > TimeSpan.Zero && done == _done && !_disposed && !cancelled.IsCancellationRequested; left = until - MonotonicClock.UtcNow)
                        {
                            Monitor.Wait(_lock, TimeSpan.FromMilliseconds(Math.Ceiling(left.TotalMilliseconds)));
                        }

                        cancelled.ThrowIfCancellationRequested();
                        return !_disposed;
                    }
                    finally
                    {
                        if (counted && !caller!.Gone)
                        {
                            _callers.Add(caller);
                        }
                    }
                }
            }
        }

        private void WakeAll()
        {
            lock (_lock)
            {
                Monitor.PulseAll(_lock);
            }
        }

        /// <summary>
        /// Looks at a folder, and says which look that is and in how many seconds it is done. The look is started once however often
        /// it is asked for. When the last one failed, its failure is thrown, and the next call starts another. One that ended because Outlook
        /// was closed, was closing or did not answer did not fail: the next call starts it anew.
        /// </summary>
        /// <param name="folder">The folder's key.</param>
        /// <param name="mails">How many mails it holds.</param>
        /// <param name="look">The look itself. It calls what it is given before each step, and ends when that throws.</param>
        internal LookUnderWay Ask(string folder, long mails, Action<Action> look)
        {
            lock (_lock)
            {
                if (_failed.TryGetValue(folder, out Exception? failure))
                {
                    _failed.Remove(folder);
                    ExceptionDispatchInfo.Capture(failure).Throw();
                }

                Job? job = IsAbout(_running, folder) ? _running : _waiting.FirstOrDefault(j => IsAbout(j, folder));
                if (job == null)
                {
                    _waiting.Add(job = new Job(folder, ++_begun, mails, look));
                }

                Go();
                double before = _waiting.TakeWhile(j => job != _running && j != job).Sum(j => SecondsFor(j.Mails));
                double running = _running == null ? 0 : Math.Max(0, SecondsFor(_running.Mails) - (MonotonicClock.UtcNow - _running.StartedUtc).TotalSeconds);
                double seconds = Math.Min(MostSeconds, Math.Max(FewestSeconds, before + running + (job == _running ? 0 : SecondsFor(job.Mails))));
                return new LookUnderWay(folder, job.Number, (int)Math.Ceiling(seconds), HeldAtStep);
            }
        }

        /// <summary>Stops: what waits is not begun, and a look that runs ends at its next step.</summary>
        public void Dispose()
        {
            lock (_lock)
            {
                _disposed = true;
                _waiting.Clear();
                Monitor.PulseAll(_lock);
            }
        }

        private static bool IsAbout(Job? job, string folder) => job != null && string.Equals(job.Folder, folder, StringComparison.OrdinalIgnoreCase);

        private static double SecondsFor(long mails) => mails / (double)MailsASecond;

        private void Go()
        {
            if (!_working && !_disposed)
            {
                _working = true;
                Start(Work);
            }
        }

        private void Work()
        {
            while (Next() is Job job)
            {
                Exception? failure = null;
                try
                {
                    job.Look(BeforeAStep);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    failure = ex;
                }

                lock (_lock)
                {
                    _running = null;
                    _done++;
                    Monitor.PulseAll(_lock);
                    if (failure != null && !(failure is IOutlookAway) && !ComGateway.IsDisconnectException(failure))
                    {
                        _failed[job.Folder] = failure;
                    }
                }
            }
        }

        private Job? Next()
        {
            lock (_lock)
            {
                _running = _waiting.FirstOrDefault();
                if (_running == null)
                {
                    _working = false;
                    return null;
                }

                _waiting.RemoveAt(0);
                _running.StartedUtc = MonotonicClock.UtcNow;
                return _running;
            }
        }

        private void BeforeAStep()
        {
            lock (_lock)
            {
                while (_callers.Count > 0 && !_disposed)
                {
                    _standsAside = true;
                    Monitor.Wait(_lock);
                }

                _standsAside = false;
                if (_disposed)
                {
                    throw new OperationCanceledException("The mail server is closing.");
                }

                _steps++;
            }
        }

        private sealed class Caller : IDisposable
        {
            private readonly FolderLooker _looker;

            internal Caller(FolderLooker looker)
            {
                _looker = looker;
            }

            /// <summary>Whether it has its answer, which a caller that is cancelled can have before its search has ended.</summary>
            internal bool Gone { get; private set; }

            public void Dispose()
            {
                lock (_looker._lock)
                {
                    Gone = true;
                    _looker._callers.Remove(this);
                    Monitor.PulseAll(_looker._lock);
                }
            }
        }

        private sealed class Job
        {
            internal Job(string folder, int number, long mails, Action<Action> look)
            {
                Folder = folder;
                Number = number;
                Mails = mails;
                Look = look;
            }

            internal string Folder { get; }

            internal int Number { get; }

            internal long Mails { get; }

            internal Action<Action> Look { get; }

            internal DateTime StartedUtc { get; set; }
        }
    }
}
