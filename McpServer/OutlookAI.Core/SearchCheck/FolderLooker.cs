using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Looks at folders mail by mail beside the searches, one folder at a time on a thread of its own below normal priority. Two
    /// kinds: a folder a search needs and is too large to look at while somebody waits - 88,037 mails took 67 seconds (measured
    /// 2026-12-28) - and after an answer the folders that were never looked at. Those give Outlook three times as long to itself
    /// as each step took, and only one mail server on this PC does them at a time.
    /// </summary>
    internal sealed class FolderLooker : IDisposable
    {
        /// <summary>The mails one second of looking covers. It was 1,300 when it was measured.</summary>
        internal const int MailsASecond = 1_000;

        /// <summary>The shortest and the longest a caller is told to wait before it asks again.</summary>
        internal const int FewestSeconds = 10;

        /// <summary>See <see cref="FewestSeconds"/>.</summary>
        internal const int MostSeconds = 300;

        internal const string ClaimName = @"Local\OutlookAI.FolderLooks";

        private readonly object _lock = new object();
        private readonly List<Job> _waiting = new List<Job>();
        private readonly HashSet<string> _offered = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, Exception> _failed = new Dictionary<string, Exception>(StringComparer.OrdinalIgnoreCase);
        private Job? _running;
        private bool _working;
        private bool _disposed;

        /// <summary>Runs the work beside the caller, which a test replaces.</summary>
        internal Action<Action> Start { get; set; } = work =>
            new Thread(() => work()) { IsBackground = true, Priority = ThreadPriority.BelowNormal, Name = "OutlookAI looks at folders" }.Start();

        /// <summary>
        /// Looks at a folder a search needs, before all others, and says in how many seconds it is done as far as is known. The
        /// look is started once however often it is asked for. When the last one failed, its failure is thrown, and the next call
        /// starts another.
        /// </summary>
        internal int Ask(string folder, long mails, Action<Action<TimeSpan>> look)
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

                job.Asked = true;
                Monitor.PulseAll(_lock);
                Go();
                double before = job == _running ? 0 : _waiting.TakeWhile(j => j != job).Where(j => j.Asked).Sum(j => SecondsFor(j.Mails));
                double running = _running == null ? 0 : Math.Max(0, SecondsFor(_running.Mails) - (MonotonicClock.UtcNow - _running.StartedUtc).TotalSeconds);
                return (int)Math.Ceiling(Math.Min(MostSeconds, Math.Max(FewestSeconds, before + running + (job == _running ? 0 : SecondsFor(job.Mails)))));
            }
        }

        /// <summary>Looks at a folder when nothing else is to be done. Each folder is taken on once in the life of this process.</summary>
        internal void Offer(string folder, long mails, Action<Action<TimeSpan>> look)
        {
            lock (_lock)
            {
                if (IsAbout(_running, folder) || _waiting.Any(j => IsAbout(j, folder)) || !_offered.Add(folder))
                {
                    return;
                }

                _waiting.Add(new Job(folder, mails, look));
                Go();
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
            IDisposable? claim = null;
            try
            {
                while (Next(ref claim) is Job job)
                {
                    Exception? failure = null;
                    try
                    {
                        job.Look(Rest);
                    }
                    catch (Exception ex) when (ex is not OutOfMemoryException)
                    {
                        failure = ex;
                    }

                    lock (_lock)
                    {
                        _running = null;
                        if (failure != null && job.Asked)
                        {
                            _failed[job.Folder] = failure;
                        }
                    }
                }
            }
            finally
            {
                claim?.Dispose();
            }
        }

        private Job? Next(ref IDisposable? claim)
        {
            lock (_lock)
            {
                Job? job = _waiting.FirstOrDefault(j => j.Asked);
                if (job == null && _waiting.Count > 0)
                {
                    claim ??= ProcessClaim.Take(ClaimName, TimeSpan.Zero);
                    if (claim == null)
                    {
                        // Another mail server is at it. These are offered again with the next answer, when it may be done.
                        _offered.ExceptWith(_waiting.Select(j => j.Folder));
                        _waiting.Clear();
                    }

                    job = _waiting.FirstOrDefault();
                }

                if (job == null)
                {
                    _working = false;
                    return null;
                }

                _waiting.Remove(job);
                job.StartedUtc = MonotonicClock.UtcNow;
                return _running = job;
            }
        }

        /// <summary>Between two steps of a look: leaves Outlook alone for a while, unless a search waits for this look or the next.</summary>
        private void Rest(TimeSpan took)
        {
            lock (_lock)
            {
                DateTime until = MonotonicClock.UtcNow + TimeSpan.FromTicks(took.Ticks * 3);
                while (!_disposed && _running?.Asked == false && !_waiting.Any(j => j.Asked) && until - MonotonicClock.UtcNow is TimeSpan left && left > TimeSpan.Zero)
                {
                    Monitor.Wait(_lock, left);
                }

                if (_disposed)
                {
                    throw new OperationCanceledException("The mail server is closing.");
                }
            }
        }

        private sealed class Job
        {
            internal Job(string folder, long mails, Action<Action<TimeSpan>> look)
            {
                Folder = folder;
                Mails = mails;
                Look = look;
            }

            internal string Folder { get; }

            internal long Mails { get; }

            /// <summary>The look itself. It calls what it is given after each step, with the time that took.</summary>
            internal Action<Action<TimeSpan>> Look { get; }

            /// <summary>Whether a search waits for it.</summary>
            internal bool Asked { get; set; }

            internal DateTime StartedUtc { get; set; }
        }
    }
}
