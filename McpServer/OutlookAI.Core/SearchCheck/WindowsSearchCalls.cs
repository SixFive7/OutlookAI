// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// The questions to Windows Search that got no answer in time, kept for the whole server. A question cannot be taken back: it holds a thread
    /// until Windows Search answers or its service ends. So while any of them is open no other is asked: a service that hangs holds the threads
    /// of the searches that were at it together, mostly one, and not one for every look.
    /// </summary>
    internal sealed class LateWindowsSearchQuestions
    {
        private readonly object _lock = new object();
        private readonly List<(Task Asked, Stopwatch Since)> _late = new List<(Task Asked, Stopwatch Since)>();

        /// <summary>How long the first of those that are open now has been open; null when none is.</summary>
        internal TimeSpan? OpenFor
        {
            get
            {
                lock (_lock)
                {
                    _late.RemoveAll(q => q.Asked.IsCompleted);
                    return _late.Count == 0 ? (TimeSpan?)null : _late.Max(q => q.Since.Elapsed);
                }
            }
        }

        internal void Keep(Task asked, Stopwatch since)
        {
            lock (_lock)
            {
                _late.Add((asked, since));
            }
        }
    }

    /// <summary>
    /// One check's questions to the Windows Search service, each given up on after the time an index query has: health's
    /// four seconds, or a search's own. After the first that is late no other is asked. With ten mailboxes and a hung
    /// service that is one wait instead of eleven, and the check as a whole then says that Windows Search did not answer.
    /// </summary>
    internal sealed class WindowsSearchCalls
    {
        private readonly IWindowsSearch _windowsSearch;
        private readonly LateWindowsSearchQuestions _open;
        private readonly int _seconds;
        private TimeSpan? _late;

        internal WindowsSearchCalls(IWindowsSearch windowsSearch, LateWindowsSearchQuestions open, int seconds)
        {
            _windowsSearch = windowsSearch;
            _open = open;
            _seconds = seconds;
        }

        /// <summary>What it is doing; when it was late with this or an earlier answer, a reading that says so.</summary>
        internal WindowsSearchReading Read()
        {
            return Ask(_windowsSearch.Read, null, null)
                ?? new WindowsSearchReading { Error = "no answer within " + ((long)_late!.Value.TotalSeconds).ToString(CultureInfo.InvariantCulture) + " seconds" };
        }

        /// <summary>
        /// Whether it is told to index this; null when it does not say. A late answer is no reason against one mailbox: it
        /// counts as a yes here, and <see cref="Read"/> says it of all of them.
        /// </summary>
        internal bool? Indexes(string url)
        {
            bool? included = Ask(() => _windowsSearch.Indexes(url), null, null);
            return _late == null ? included : true;
        }

        /// <summary>
        /// <see cref="IWindowsSearch.ReadAgain"/>. When it is late the questions still go on, so then it counts as having taken them all. Null when
        /// it was not asked, because an earlier question is open.
        /// </summary>
        internal IReadOnlyList<bool>? ReadAgain(IReadOnlyList<string> urls)
        {
            return Ask<IReadOnlyList<bool>?>(() => _windowsSearch.ReadAgain(urls), urls.Select(url => true).ToList(), null);
        }

        private T Ask<T>(Func<T> ask, T whenLate, T notAsked)
        {
            _late ??= _open.OpenFor;
            if (_late != null)
            {
                return notAsked;
            }

            Stopwatch clock = Stopwatch.StartNew();
            Task<T> asked = Task.Run(ask);
            if (asked.Wait(TimeSpan.FromSeconds(_seconds)))
            {
                return asked.Result;
            }

            _open.Keep(asked, clock);
            _late = TimeSpan.FromSeconds(_seconds);
            return whenLate;
        }
    }
}
