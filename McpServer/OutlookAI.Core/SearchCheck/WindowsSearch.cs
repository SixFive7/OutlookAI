// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Services;
using OutlookAI.Testbed.SearchScope;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>What Windows Search is doing, for the search check.</summary>
    public enum WindowsSearchCondition
    {
        /// <summary>It runs, and did not say in time what it is doing: a busy PC is late, and so is a hung service.</summary>
        NoAnswer = 0,

        /// <summary>Its service does not run, or it is paused until somebody or something else lets it go on, or it is shutting down.</summary>
        Stopped = 1,

        /// <summary>It has work, and nothing has moved for longer than <see cref="WindowsSearchWatch.StuckAfter"/>.</summary>
        Stuck = 2,

        /// <summary>It is working, or has work waiting.</summary>
        Working = 3,

        /// <summary>It is done: idle, with nothing waiting.</summary>
        Done = 4,
    }

    /// <summary>One look at Windows Search: what its catalog says of itself (ISearchCatalogManager).</summary>
    public sealed class WindowsSearchReading
    {
        /// <summary>False when the service does not run. Then nothing else was asked.</summary>
        public bool Running { get; set; } = true;

        /// <summary>
        /// Whether somebody has disabled its service, so that nothing starts it. Looked up only where that matters: when it does not
        /// run or is stuck.
        /// </summary>
        public bool Disabled { get; set; }

        /// <summary>The indexer's process, by which a service that was started anew is known; null when it does not read.</summary>
        public int? ProcessId { get; set; }

        /// <summary>CatalogStatus (SearchAPI.h); null when Windows Search did not answer.</summary>
        public int? Status { get; set; }

        /// <summary>CatalogPausedReason (SearchAPI.h).</summary>
        public int PausedReason { get; set; }

        /// <summary>Items in the whole index, files included.</summary>
        public long ItemsInIndex { get; set; }

        /// <summary>Items waiting: found by a crawl, announced by a program such as Outlook, and announced as urgent.</summary>
        public long Waiting { get; set; }

        /// <summary>Why it did not answer; null when it did.</summary>
        public string? Error { get; set; }

        /// <summary>The status by its name in SearchAPI.h, beginning with a small letter.</summary>
        public string StatusName => Status switch
        {
            null => Running ? "noAnswer" : "notRunning",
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
        /// Whether what a program announces to it is what it takes in now, or has waiting. One that recovers or goes through everything does the
        /// announced beside that or after it, and has many mails to come for hours; and a paused one takes in nothing.
        /// </summary>
        public bool TakesInWhatIsAnnounced => Status == 0 || Status == 5;

        /// <summary>
        /// Whether a pause ends by itself: a busy disk or processor, a burst of changes, a delayed recovery, somebody
        /// at the PC, an upgrade. A low battery, low memory, a full disk, a pause from outside and one without a reason
        /// need somebody.
        /// </summary>
        public bool PauseEndsByItself => PausedReason == 1 || PausedReason == 2 || PausedReason == 3
            || PausedReason == 7 || PausedReason == 8 || PausedReason == 10;
    }

    /// <summary>
    /// Windows Search as the check asks it, without administrator rights. All of it only reads, but for <see cref="ReadAgain"/>, which
    /// makes Windows Search read a mail once more and changes no mail.
    /// </summary>
    public interface IWindowsSearch
    {
        /// <summary>
        /// Whether its service runs; null when that does not read. Asked before anything else, because asking the catalog
        /// starts a stopped service within a second.
        /// </summary>
        bool? IsRunning();

        /// <summary>Whether somebody has disabled its service; null when that does not read.</summary>
        bool? IsDisabled();

        /// <summary>One look at its catalog. Never throws: a failure is the reading's <see cref="WindowsSearchReading.Error"/>.</summary>
        WindowsSearchReading Read();

        /// <summary>Whether Windows Search is told to index what stands under this URL; null when it does not say.</summary>
        bool? Indexes(string url);

        /// <summary>
        /// Asks Windows Search to read the mails at these addresses again, with their attachments, whether or not it has an entry for
        /// them. Says of each whether it took that; none when it could not be asked. Never throws.
        /// </summary>
        IReadOnlyList<bool> ReadAgain(IReadOnlyList<string> urls);
    }

    /// <summary>The Windows Search service of this PC, through its documented API.</summary>
    public sealed class LiveWindowsSearch : IWindowsSearch
    {
        /// <summary>The one program the service consists of.</summary>
        internal const string IndexerProcessName = "SearchIndexer";

        /// <inheritdoc />
        public bool? IsRunning()
        {
            // The service is this program and nothing else. outlook_health's own problem goes by it too.
            return HealthReporting.TryIsProcessRunning(IndexerProcessName);
        }

        /// <inheritdoc />
        public bool? IsDisabled()
        {
            int? start = HealthReporting.TryReadWSearchStartValue();
            return start == null ? (bool?)null : start == 4;
        }

        /// <inheritdoc />
        public WindowsSearchReading Read()
        {
            if (IsRunning() == false)
            {
                return new WindowsSearchReading { Running = false };
            }

            // Read first: a restart between the two gives the numbers of the new process under the old one, and the next look tells.
            int? process = HealthReporting.TryProcessId(IndexerProcessName);
            CatalogCounters counters;
            try
            {
                counters = CrawlScope.ReadCounters();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return new WindowsSearchReading { ProcessId = process, Error = ex.Message };
            }

            return new WindowsSearchReading
            {
                ProcessId = process,
                Status = counters.Status,
                PausedReason = counters.PausedReason,
                ItemsInIndex = counters.NumberOfItems,
                Waiting = (long)counters.IncrementalCount + counters.NotificationQueue + counters.HighPriorityQueue,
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

        /// <inheritdoc />
        public IReadOnlyList<bool> ReadAgain(IReadOnlyList<string> urls)
        {
            try
            {
                // The star takes in the attachments, whose addresses begin with that of their mail.
                return CrawlScope.ReindexMatchingUrls(urls.Select(url => url + "*").ToArray()).Select(hr => hr >= 0).ToList();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return urls.Select(url => false).ToList();
            }
        }
    }

    /// <summary>
    /// Remembers when Windows Search last got anywhere, over the looks this server takes. Two looks are the least that
    /// can tell a slow index from a stuck one: a stuck index says that it is working and is not paused, and
    /// only its queue grows. It counts as moving when the number waiting falls, or the number of items or of mails in
    /// the index changes; and an indexer that was started anew, by whomever, has not been standing still. Two looks far apart say
    /// nothing of the time between them, so after such a time more looks have to see it stand (<see cref="SeenStanding"/>). One that was
    /// stuck stays so until something moves, so that a yes to the restart counts an hour later too.
    /// <para>
    /// When the index last took something in does not tell the two apart either: that was 514 seconds ago in one that was done and healthy,
    /// because no mail had come in, and 82 seconds ago in one that was frozen.
    /// </para>
    /// </summary>
    public sealed class WindowsSearchWatch
    {
        /// <summary>
        /// Without any movement for longer than this while it has work, Windows Search is stuck. It ends or replaces a frozen program that reads
        /// mail for it by itself and goes on, and with every one of them frozen, one after another, nothing moved for 6.5 minutes at the longest
        /// (Docs/magic-numbers.md).
        /// </summary>
        public static readonly TimeSpan StuckAfter = TimeSpan.FromMinutes(8);

        /// <summary>
        /// For how long looks that follow each other have to see nothing move, when nobody looked for a while before them. The same numbers as
        /// then can be those of an index that was done in between and is busy again, or of a PC that slept. While it builds an index, Windows
        /// Search never stood still for more than 13.8 s (Docs/magic-numbers.md); this is twice that, rounded up, and less than a search waits.
        /// </summary>
        internal static readonly TimeSpan SeenStanding = TimeSpan.FromSeconds(30);

        private readonly object _lock = new object();
        private WindowsSearchReading? _last;
        private int? _process;
        private long? _lastMails;
        private DateTime _movedAtUtc;
        private DateTime _lookedAtUtc;
        private bool _stuck;

        /// <summary>The first of the looks up to now that followed each other and saw nothing move.</summary>
        private DateTime _followedSinceUtc;

        /// <summary>
        /// Takes one look into account and says what Windows Search is doing. <paramref name="mailsInIndex"/> is the
        /// check's own count, null when there is none; <paramref name="nowUtc"/> comes from a clock that never goes back.
        /// </summary>
        public WindowsSearchCondition Observe(WindowsSearchReading reading, long? mailsInIndex, DateTime nowUtc, out TimeSpan withoutProgress)
        {
            if (reading == null)
            {
                throw new ArgumentNullException(nameof(reading));
            }

            lock (_lock)
            {
                // A pause is no standstill: the clock starts when it ends.
                if (_last?.Status == null || reading.Status == null || reading.Status == 1 || reading.Waiting < _last.Waiting
                    || reading.ItemsInIndex != _last.ItemsInIndex || Differ(mailsInIndex, _lastMails) || Differ(reading.ProcessId, _process))
                {
                    _movedAtUtc = _followedSinceUtc = nowUtc;
                }
                else if (!_stuck && nowUtc - _lookedAtUtc > DifferenceWatch.NobodyLooked)
                {
                    _followedSinceUtc = nowUtc;
                }

                _last = reading;
                _lookedAtUtc = nowUtc;
                _process = reading.ProcessId ?? _process;
                _lastMails = mailsInIndex ?? _lastMails;
                withoutProgress = nowUtc - (nowUtc - _followedSinceUtc >= SeenStanding ? _movedAtUtc : _followedSinceUtc);
                WindowsSearchCondition condition = ConditionOf(reading, withoutProgress);
                _stuck = condition == WindowsSearchCondition.Stuck;
                if (condition == WindowsSearchCondition.Done)
                {
                    // Idle is not waiting: the clock starts when work does.
                    _movedAtUtc = _followedSinceUtc = nowUtc;
                    withoutProgress = TimeSpan.Zero;
                }

                return condition;
            }
        }

        /// <summary>What did not read this time or the time before says nothing.</summary>
        private static bool Differ(long? now, long? before) => now != null && before != null && now != before;

        /// <summary>What one reading says, given how long nothing has moved.</summary>
        public static WindowsSearchCondition ConditionOf(WindowsSearchReading reading, TimeSpan withoutProgress)
        {
            if (reading == null)
            {
                throw new ArgumentNullException(nameof(reading));
            }

            if (!reading.Running)
            {
                return WindowsSearchCondition.Stopped;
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

            return reading.Status != 1 && withoutProgress > StuckAfter
                ? WindowsSearchCondition.Stuck
                : WindowsSearchCondition.Working;
        }
    }
}
