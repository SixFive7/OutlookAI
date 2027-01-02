// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The list that the first page of an answer was cut from, kept for the pages after it: they ask Outlook nothing, and they go on
    /// where the page before ended, also when something was added since. The first page is always read anew.
    /// </summary>
    /// <typeparam name="TAsked">What was asked. Another question has another list.</typeparam>
    /// <typeparam name="TList">The list.</typeparam>
    internal sealed class KeptForPages<TAsked, TList>
        where TAsked : notnull
    {
        private static readonly TimeSpan KeptFor = TimeSpan.FromMinutes(5);

        private readonly object _lock = new object();
        private (TAsked Asked, TList List, DateTime ReadUtc)? _last;
        private int _forgotten;

        /// <summary>The list for the page that starts at <paramref name="offset"/>.</summary>
        internal TList For(TAsked asked, int offset, Func<TList> read)
        {
            DateTime began = MonotonicClock.UtcNow;
            int forgotten;
            lock (_lock)
            {
                if (offset > 0 && _last is { } last && last.Asked.Equals(asked) && began - last.ReadUtc <= KeptFor)
                {
                    return last.List;
                }

                forgotten = _forgotten;
            }

            TList list = read();
            lock (_lock)
            {
                // Something can have changed while it was read, or Outlook can have ended.
                if (forgotten == _forgotten)
                {
                    _last = (asked, list, began);
                }
            }

            return list;
        }

        /// <summary>After the last page, before a change to what is listed, and when Outlook has gone.</summary>
        internal void Forget()
        {
            lock (_lock)
            {
                _forgotten++;
                _last = null;
            }
        }
    }
}
