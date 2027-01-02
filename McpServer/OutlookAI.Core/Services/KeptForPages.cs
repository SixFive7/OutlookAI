// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The lists that first pages were cut from, kept for the pages after them: those ask Outlook nothing, and go on where the page
    /// before ended, also when something was added or removed since. A first page is always read anew. A later page whose list is
    /// not kept any more is cut from a new one, and then the answer says so (<see cref="MailService.ReadAnewAdvice"/>).
    /// </summary>
    /// <typeparam name="TAsked">What was asked. Each question has a list of its own.</typeparam>
    /// <typeparam name="TList">The list.</typeparam>
    internal sealed class KeptForPages<TAsked, TList>
        where TAsked : notnull
    {
        /// <summary>How long a list waits for the next page.</summary>
        private static readonly TimeSpan KeptFor = TimeSpan.FromMinutes(5);

        /// <summary>The lists kept at once. Past these the one that was used longest ago goes.</summary>
        internal const int ListsKept = 4;

        private readonly Func<DateTime> _utcNow;
        private readonly object _lock = new object();

        /// <summary>The one used last stands last.</summary>
        private readonly List<(TAsked Asked, TList List, DateTime UsedUtc)> _kept = new List<(TAsked Asked, TList List, DateTime UsedUtc)>();
        private int _forgotten;

        /// <param name="utcNow">A clock of its own, for the tests.</param>
        internal KeptForPages(Func<DateTime>? utcNow = null)
        {
            _utcNow = utcNow ?? (() => MonotonicClock.UtcNow);
        }

        /// <summary>The list for the page that starts at <paramref name="offset"/>.</summary>
        /// <param name="readAnew">Whether it is another list than the one the page before was cut from.</param>
        internal TList For(TAsked asked, int offset, Func<TList> read, out bool readAnew)
        {
            int forgotten;
            lock (_lock)
            {
                DateTime now = _utcNow();
                _kept.RemoveAll(k => now - k.UsedUtc > KeptFor);
                int at = offset > 0 ? _kept.FindIndex(k => k.Asked.Equals(asked)) : -1;
                if (at >= 0)
                {
                    TList kept = _kept[at].List;
                    _kept.RemoveAt(at);
                    _kept.Add((asked, kept, now));
                    readAnew = false;
                    return kept;
                }

                forgotten = _forgotten;
            }

            readAnew = offset > 0;
            TList list = read();
            lock (_lock)
            {
                // Something can have changed while it was read, or Outlook can have ended.
                if (forgotten == _forgotten)
                {
                    _kept.RemoveAll(k => k.Asked.Equals(asked));
                    if (_kept.Count == ListsKept)
                    {
                        _kept.RemoveAt(0);
                    }

                    _kept.Add((asked, list, _utcNow()));
                }
            }

            return list;
        }

        /// <summary>After the last page of a list.</summary>
        internal void Forget(TAsked asked)
        {
            lock (_lock)
            {
                _kept.RemoveAll(k => k.Asked.Equals(asked));
            }
        }

        /// <summary>Before a change to what is listed, and when Outlook has gone.</summary>
        internal void Forget()
        {
            lock (_lock)
            {
                _forgotten++;
                _kept.Clear();
            }
        }
    }
}
