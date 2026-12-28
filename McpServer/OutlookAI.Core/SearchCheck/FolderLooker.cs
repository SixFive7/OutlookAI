using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Looks beside the searches at the folders a search needs mail by mail and that are too large to look at while somebody waits:
    /// 88,037 mails took 67 seconds (measured 2026-12-28). One folder at a time, on a thread of its own below normal priority, and in
    /// steps: while a caller of this server waits for an answer no step begins, so that it waits for one step at most.
    /// </summary>
    internal sealed class FolderLooker : IDisposable
    {
        /// <summary>The mails one second of looking covers. It was 1,300 when it was measured.</summary>
        internal const int MailsASecond = 1_000;

        /// <summary>The shortest and the longest a caller is told to wait before it asks again.</summary>
        internal const int FewestSeconds = 10;

        /// <summary>See <see cref="FewestSeconds"/>.</summary>
        internal const int MostSeconds = 300;

        private readonly object _lock = new object();
        private readonly List<Job> _waiting = new List<Job>();
        private readonly Dictionary<string, Exception> _failed = new Dictionary<string, Exception>(StringComparer.OrdinalIgnoreCase);
        private Job? _running;
        private bool _working;
        private bool _disposed;
        private int _callers;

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
            lock (_lock)
            {
                _callers++;
            }

            return new Caller(this);
        }

        /// <summary>
        /// Looks at a folder, and says in how many seconds that is done as far as is known. The look is started once however often
        /// it is asked for. When the last one failed, its failure is thrown, and the next call starts another. One that ended because Outlook was closed, was closing or did not answer did not fail:
        /// the next call starts it anew.
        /// </summary>
        /// <param name="folder">The folder's key.</param>
        /// <param name="mails">How many mails it holds.</param>
        /// <param name="look">The look itself. It calls what it is given before each step, and ends when that throws.</param>
        internal int Ask(string folder, long mails, Action<Action> look)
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
                    _waiting.Add(job = new Job(folder, mails, look));
                }

                Go();
                double before = _waiting.TakeWhile(j => job != _running && j != job).Sum(j => SecondsFor(j.Mails));
                double running = _running == null ? 0 : Math.Max(0, SecondsFor(_running.Mails) - (MonotonicClock.UtcNow - _running.StartedUtc).TotalSeconds);
                return (int)Math.Ceiling(Math.Min(MostSeconds, Math.Max(FewestSeconds, before + running + (job == _running ? 0 : SecondsFor(job.Mails)))));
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
                while (_callers > 0 && !_disposed)
                {
                    Monitor.Wait(_lock);
                }

                if (_disposed)
                {
                    throw new OperationCanceledException("The mail server is closing.");
                }
            }
        }

        private sealed class Caller : IDisposable
        {
            private FolderLooker? _looker;

            internal Caller(FolderLooker looker)
            {
                _looker = looker;
            }

            public void Dispose()
            {
                if (Interlocked.Exchange(ref _looker, null) is FolderLooker looker)
                {
                    lock (looker._lock)
                    {
                        looker._callers--;
                        Monitor.PulseAll(looker._lock);
                    }
                }
            }
        }

        private sealed class Job
        {
            internal Job(string folder, long mails, Action<Action> look)
            {
                Folder = folder;
                Mails = mails;
                Look = look;
            }

            internal string Folder { get; }

            internal long Mails { get; }

            internal Action<Action> Look { get; }

            internal DateTime StartedUtc { get; set; }
        }
    }
}
