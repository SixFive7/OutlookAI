using System;
using System.Globalization;

using OutlookAI.Testbed.SearchScope;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What Windows Search is doing, for the search check.</summary>
    public enum WindowsSearchCondition
    {
        /// <summary>It does not answer: the service is off, disabled or hung.</summary>
        NoAnswer = 0,

        /// <summary>It answers and is paused until somebody or something else lets it go on, or it is shutting down.</summary>
        Stopped = 1,

        /// <summary>It has work, and nothing has moved for longer than it waits for a mailbox itself.</summary>
        Stuck = 2,

        /// <summary>It is working, or has work waiting.</summary>
        Working = 3,

        /// <summary>It is done: idle, with nothing waiting.</summary>
        Done = 4,
    }

    /// <summary>One look at Windows Search: what its catalog says of itself (ISearchCatalogManager).</summary>
    public sealed class WindowsSearchReading
    {
        /// <summary>CatalogStatus (SearchAPI.h); null when Windows Search did not answer.</summary>
        public int? Status { get; set; }

        /// <summary>CatalogPausedReason (SearchAPI.h).</summary>
        public int PausedReason { get; set; }

        /// <summary>Items in the whole index, files included.</summary>
        public long ItemsInIndex { get; set; }

        /// <summary>Items waiting: found by a crawl, announced by a program such as Outlook, and announced as urgent.</summary>
        public long Waiting { get; set; }

        /// <summary>
        /// How long the indexer itself waits for a mailbox: its connect timeout and its data timeout together. Null
        /// when it does not say.
        /// </summary>
        public TimeSpan? Patience { get; set; }

        /// <summary>Why it did not answer; null when it did.</summary>
        public string? Error { get; set; }

        /// <summary>The status by its SearchAPI.h name, in lower case.</summary>
        public string StatusName => Status switch
        {
            null => "noAnswer",
            0 => "idle",
            1 => "paused",
            2 => "recovering",
            3 => "fullCrawl",
            4 => "incrementalCrawl",
            5 => "processingNotifications",
            6 => "shuttingDown",
            _ => "other(" + Status.Value.ToString(CultureInfo.InvariantCulture) + ")",
        };

        /// <summary>Why it is paused, in words; null when it is not.</summary>
        public string? PausedBecause => Status != 1 ? null : PausedReason switch
        {
            0 => "no reason given",
            1 => "the disk is busy",
            2 => "the processor is busy",
            3 => "too many changes at once",
            4 => "the battery is low",
            5 => "memory is low",
            6 => "the disk is almost full",
            7 => "its recovery is delayed",
            8 => "somebody is using the PC",
            9 => "a person or a program paused it",
            10 => "it is upgrading",
            _ => "reason " + PausedReason.ToString(CultureInfo.InvariantCulture),
        };

        /// <summary>
        /// Whether a pause ends by itself: a busy disk or processor, a burst of changes, a delayed recovery, somebody
        /// at the PC, an upgrade. A low battery, low memory, a full disk, a pause from outside and one without a reason
        /// need somebody.
        /// </summary>
        public bool PauseEndsByItself => PausedReason == 1 || PausedReason == 2 || PausedReason == 3
            || PausedReason == 7 || PausedReason == 8 || PausedReason == 10;
    }

    /// <summary>Windows Search as the check asks it. Read-only and without administrator rights.</summary>
    public interface IWindowsSearch
    {
        /// <summary>One look at its catalog. Never throws: a failure is the reading's <see cref="WindowsSearchReading.Error"/>.</summary>
        WindowsSearchReading Read();

        /// <summary>Whether Windows Search is told to index what stands under this URL; null when it does not say.</summary>
        bool? Indexes(string url);
    }

    /// <summary>The Windows Search service of this PC, through its documented API.</summary>
    public sealed class LiveWindowsSearch : IWindowsSearch
    {
        /// <inheritdoc />
        public WindowsSearchReading Read()
        {
            CatalogCounters counters;
            try
            {
                counters = CrawlScope.ReadCounters();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return new WindowsSearchReading { Error = ex.Message };
            }

            TimeSpan? patience = null;
            try
            {
                uint[] timeouts = CrawlScope.ReadTimeouts();
                patience = TimeSpan.FromSeconds((double)timeouts[0] + timeouts[1]);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // Without it nothing is called stuck; the rest of the reading stands.
            }

            return new WindowsSearchReading
            {
                Status = counters.Status,
                PausedReason = counters.PausedReason,
                ItemsInIndex = counters.NumberOfItems,
                Waiting = (long)counters.IncrementalCount + counters.NotificationQueue + counters.HighPriorityQueue,
                Patience = patience,
            };
        }

        /// <inheritdoc />
        public bool? Indexes(string url)
        {
            try
            {
                return CrawlScope.IncludedInCrawlScope(url)[0] != 0;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return null;
            }
        }
    }

    /// <summary>
    /// Remembers when Windows Search last got anywhere, over the looks this server takes. Two looks are the least that
    /// can tell a slow index from a stuck one: on 2026-12-23 a stuck index said it was working, was not paused, and
    /// only its queue grew. It counts as moving when the number waiting falls, or the number of items or of mails in
    /// the index changes.
    /// </summary>
    public sealed class WindowsSearchWatch
    {
        private readonly object _lock = new object();
        private WindowsSearchReading? _last;
        private long _lastMails;
        private DateTime _movedAtUtc;

        /// <summary>
        /// Takes one look into account and says what Windows Search is doing. <paramref name="mailsInIndex"/> is the
        /// check's own count; <paramref name="nowUtc"/> comes from a clock that never goes back.
        /// </summary>
        public WindowsSearchCondition Observe(WindowsSearchReading reading, long mailsInIndex, DateTime nowUtc, out TimeSpan withoutProgress)
        {
            if (reading == null)
            {
                throw new ArgumentNullException(nameof(reading));
            }

            lock (_lock)
            {
                if (_last?.Status == null || reading.Status == null || reading.Waiting < _last.Waiting
                    || reading.ItemsInIndex != _last.ItemsInIndex || mailsInIndex != _lastMails)
                {
                    _movedAtUtc = nowUtc;
                }

                _last = reading;
                _lastMails = mailsInIndex;
                withoutProgress = nowUtc - _movedAtUtc;
                WindowsSearchCondition condition = ConditionOf(reading, withoutProgress);
                if (condition == WindowsSearchCondition.Done)
                {
                    // Idle is not waiting: the clock starts when work does.
                    _movedAtUtc = nowUtc;
                    withoutProgress = TimeSpan.Zero;
                }

                return condition;
            }
        }

        /// <summary>
        /// What one reading says, given how long nothing has moved. Stuck needs the indexer's own patience to have
        /// passed: it gives up on a mailbox that does not answer after that long, so a longer standstill is not a wait.
        /// Pure.
        /// </summary>
        public static WindowsSearchCondition ConditionOf(WindowsSearchReading reading, TimeSpan withoutProgress)
        {
            if (reading == null)
            {
                throw new ArgumentNullException(nameof(reading));
            }

            if (reading.Status == null)
            {
                return WindowsSearchCondition.NoAnswer;
            }

            if (reading.Status == 6 || (reading.Status == 1 && !reading.PauseEndsByItself))
            {
                return WindowsSearchCondition.Stopped;
            }

            if (reading.Status == 0 && reading.Waiting == 0)
            {
                return WindowsSearchCondition.Done;
            }

            return reading.Status != 1 && reading.Patience.HasValue && withoutProgress > reading.Patience.Value
                ? WindowsSearchCondition.Stuck
                : WindowsSearchCondition.Working;
        }
    }
}
