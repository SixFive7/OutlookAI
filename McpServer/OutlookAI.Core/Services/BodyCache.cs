// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The whole plain-text bodies of the last mails read, by EntryID. Reading a long mail in parts takes the body
    /// through COM once: a read from the start always takes it from Outlook again and stores it here, and the reads of
    /// the later parts are answered from that copy, so that all parts are of one text. A preview of <c>send</c> that shows
    /// only the start of a mail stores it too, for the read of the rest. Thread-safe.
    /// </summary>
    public sealed class BodyCache
    {
        /// <summary>The oldest goes first.</summary>
        public const int MaxEntries = 8;

        /// <summary>Over all entries together. The newest entry always fits.</summary>
        public const int MaxTotalChars = 8_000_000;

        /// <summary>The longest time after the read from the start that a later part is served from the copy.</summary>
        public static readonly TimeSpan TimeToLive = TimeSpan.FromMinutes(15);

        private readonly object _lock = new object();
        private readonly Dictionary<string, Entry> _entries = new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);
        private readonly Func<DateTime> _utcNow;
        private long _changes;

        public BodyCache()
            : this(null)
        {
        }

        /// <summary>
        /// A cache with a clock of its own, for the tests. The default is <see cref="MonotonicClock"/> and not
        /// <see cref="DateTime.UtcNow"/>: when the system clock is set back, an entry would otherwise stay valid for
        /// that much longer.
        /// </summary>
        public BodyCache(Func<DateTime>? utcNow)
        {
            _utcNow = utcNow ?? (() => MonotonicClock.UtcNow);
        }

        public int Count
        {
            get
            {
                lock (_lock)
                {
                    return _entries.Count;
                }
            }
        }

        /// <summary>How many times a body changed: read before Outlook is asked for one, and given to <see cref="Put"/> with it.</summary>
        public long Changes
        {
            get
            {
                lock (_lock)
                {
                    return _changes;
                }
            }
        }

        /// <summary>
        /// The whole body of a mail; false when there is none, or it is older than <see cref="TimeToLive"/>.
        /// </summary>
        public bool TryGet(string entryId, out string body, out string origin)
        {
            body = string.Empty;
            origin = "none";
            if (string.IsNullOrEmpty(entryId))
            {
                return false;
            }

            lock (_lock)
            {
                if (!_entries.TryGetValue(entryId, out Entry? entry))
                {
                    return false;
                }

                if (_utcNow() - entry.InsertedUtc > TimeToLive)
                {
                    _entries.Remove(entryId);
                    return false;
                }

                body = entry.Body;
                origin = entry.Origin;
                return true;
            }
        }

        /// <summary>
        /// Stores the whole body of a mail, and drops the oldest others while the cache is over its limits. With
        /// <paramref name="changesBefore"/>, the <see cref="Changes"/> from before it was read, only when none came since: it
        /// may be the text that the change replaced.
        /// </summary>
        public void Put(string entryId, string body, string origin, long? changesBefore = null)
        {
            if (string.IsNullOrEmpty(entryId) || body == null)
            {
                return;
            }

            lock (_lock)
            {
                if (changesBefore != null && changesBefore != _changes)
                {
                    return;
                }

                _entries[entryId] = new Entry(body, origin ?? "none", _utcNow());

                // The newest stays also when it alone is over the limit: such mails are what the cache is for.
                while (_entries.Count > 1 && (_entries.Count > MaxEntries || _entries.Values.Sum(e => (long)e.Body.Length) > MaxTotalChars))
                {
                    _entries.Remove(_entries
                        .Where(e => !string.Equals(e.Key, entryId, StringComparison.OrdinalIgnoreCase))
                        .MinBy(e => e.Value.InsertedUtc).Key);
                }
            }
        }

        /// <summary>Drops one entry, for a mail whose body changed.</summary>
        public void Invalidate(string entryId)
        {
            if (string.IsNullOrEmpty(entryId))
            {
                return;
            }

            lock (_lock)
            {
                _changes++;
                _entries.Remove(entryId);
            }
        }

        private sealed class Entry
        {
            public Entry(string body, string origin, DateTime insertedUtc)
            {
                Body = body;
                Origin = origin;
                InsertedUtc = insertedUtc;
            }

            public string Body { get; }

            public string Origin { get; }

            public DateTime InsertedUtc { get; }
        }
    }
}
