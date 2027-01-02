// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How much of a store the tripwire's census lists item by item.
/// <para>
/// Only a list says which items left, and only it can tell a mail that was filed in another folder from one that was
/// deleted. It costs time and memory, though: a real mailbox can hold an Archive of 100,000 items. So every folder is
/// counted, and the folders that fit in the budget are listed too.
/// </para>
/// <para>
/// There are two budgets. The number of items bounds how much is read and held in memory;
/// <see cref="DefaultIdentityTimeBudgetMs"/> bounds how long the listing may take, so that a slow mailbox makes the census
/// stop listing and go on counting, and not run into the time limit of the thread it runs on.
/// </para>
/// <para>
/// There are two plans. The one before the run spends its budget and records which folders it listed. The one after the run
/// lists those same folders without looking at the store's budget, because a folder that is listed at one end and counted at
/// the other cannot be compared item by item. Only a folder that grew past <see cref="RepeatGrowthHeadroom"/> times the
/// limit is counted then.
/// </para>
/// <para>
/// One census uses a plan at a time, so its state needs no lock. Its counters also say how far a census came when its thread
/// ran out of time. They are then read from another thread, so they may be a moment old; nothing is decided from them.
/// </para>
/// </summary>
public sealed class CensusIdentityPlan
{
    /// <summary>
    /// The largest folder that is listed: large enough for most working folders and for a Sent Items of some thousands,
    /// while an Archive of 100,000 items is counted. A count guards such a folder too, but it cannot say which items left,
    /// cannot tell a filed mail from a deleted one, and misses a deletion that an arrival hides.
    /// </summary>
    public const int DefaultPerFolderLimit = 5_000;

    /// <summary>
    /// How many items of one store are listed per census: about 125 table reads of
    /// <c>LiveOutlookTestMailer.CensusTableRowBatch</c> rows. Times the number of stores, this is what the guard costs.
    /// </summary>
    public const int DefaultPerStoreItemBudget = 25_000;

    /// <summary>
    /// How much a folder may grow during the run and still be listed after it: to four times the limit, 20,000 items. That
    /// is far past what normally arrives. Above it the folder is counted, which is a weaker reading and not a wrong one.
    /// </summary>
    public const int RepeatGrowthHeadroom = 4;

    /// <summary>
    /// How long the census of one store may go on listing items before it only counts the rest.
    /// <para>
    /// It bounds the listing alone. Every folder is still counted, so the count rule still guards the whole store, and
    /// <see cref="Describe"/> says that the time ran out. It is no limit on the census: a mailbox that was not counted
    /// cannot be proven untouched, so a census that cannot count refuses the run.
    /// </para>
    /// <para>
    /// 120 s is about seven times the longest census seen: 16.9 s for 5 stores with about 160 folders and 2,000 items. On
    /// the test machines a store takes under a second. Too low a limit would stop a listing that works; too high a one costs
    /// nothing when the listing ends early.
    /// </para>
    /// <para>
    /// The time limit of the thread the census runs on (<c>LiveOutlookTestMailer.CensusStaBudget</c>) has to stay larger, or
    /// it ends the census before this budget can run out. <c>T1/CensusIdentityBudgetTests</c> holds that.
    /// </para>
    /// </summary>
    public const int DefaultIdentityTimeBudgetMs = 120_000;

    private readonly HashSet<string>? _repeatFolders;
    private readonly int _perFolderLimit;
    private readonly TimeSpan _identityTimeBudget;
    private readonly Func<TimeSpan> _elapsed;
    private int _remaining;

    private CensusIdentityPlan(
        HashSet<string>? repeatFolders,
        int perFolderLimit,
        int budget,
        int identityTimeBudgetMs,
        Func<TimeSpan>? elapsed)
    {
        _repeatFolders = repeatFolders;
        _perFolderLimit = perFolderLimit;
        _remaining = budget;
        _identityTimeBudget = TimeSpan.FromMilliseconds(identityTimeBudgetMs);

        // A Stopwatch, because the wall clock can jump.
        Stopwatch clock = Stopwatch.StartNew();
        _elapsed = elapsed ?? (() => clock.Elapsed);
    }

    /// <summary>Folders listed so far.</summary>
    public int IdentifiedFolders { get; private set; }

    /// <summary>Items listed so far.</summary>
    public int IdentifiedItems { get; private set; }

    /// <summary>
    /// Folders reached at all, listed or only counted. When a census runs out of time, this tells a slow folder tree from a
    /// slow listing.
    /// </summary>
    public int MeasuredFolders { get; private set; }

    /// <summary>Contacts folders and calendars listed item by item; no budget bounds these.</summary>
    public int ListedFolders { get; private set; }

    /// <summary>Contacts and appointments listed in them.</summary>
    public int ListedItems { get; private set; }

    /// <summary>True for the plan that counts and lists nothing, the hub's (<see cref="CountOnly"/>).</summary>
    public bool CountsOnly => _repeatFolders == null && _perFolderLimit <= 0;

    /// <summary>
    /// Folders this plan chose to list and could not, so they were counted. It shows how much of the listing a run really
    /// got: with a column missing on every folder's table, that half of the guard would be off.
    /// </summary>
    public int FoldersDegradedToCount { get; private set; }

    /// <summary>
    /// Folders this plan would have listed if <see cref="DefaultIdentityTimeBudgetMs"/> had not run out. Apart from
    /// <see cref="FoldersDegradedToCount"/>, because a folder that could not be read needs another remedy than a census that
    /// took too long.
    /// </summary>
    public int FoldersDeniedByClock { get; private set; }

    /// <summary>True when the time for listing ran out during this census.</summary>
    public bool IdentityClockExpired => FoldersDeniedByClock > 0;

    /// <summary>
    /// Counts only. For the test mailbox: the tripwire lets its items change, the sweep of test items guards it, and it is
    /// the busiest store of the run.
    /// </summary>
    public static CensusIdentityPlan CountOnly()
    {
        return new CensusIdentityPlan(null, 0, 0, DefaultIdentityTimeBudgetMs, null);
    }

    /// <summary>The census before the run: list what fits, in the order of the folder tree, until the budget is spent.</summary>
    public static CensusIdentityPlan Baseline(
        int perFolderLimit = DefaultPerFolderLimit,
        int perStoreItemBudget = DefaultPerStoreItemBudget,
        int identityTimeBudgetMs = DefaultIdentityTimeBudgetMs)
    {
        return new CensusIdentityPlan(null, perFolderLimit, perStoreItemBudget, identityTimeBudgetMs, null);
    }

    /// <summary>The census after the run: list exactly the folders that <paramref name="baseline"/> listed.</summary>
    public static CensusIdentityPlan Repeating(
        IReadOnlyDictionary<string, FolderCensus> baseline,
        int perFolderLimit = DefaultPerFolderLimit,
        int identityTimeBudgetMs = DefaultIdentityTimeBudgetMs)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        HashSet<string> folders = new(StringComparer.OrdinalIgnoreCase);
        foreach (KeyValuePair<string, FolderCensus> entry in baseline)
        {
            if (entry.Value.HasIdentities)
            {
                folders.Add(entry.Key);
            }
        }

        return new CensusIdentityPlan(folders, perFolderLimit, 0, identityTimeBudgetMs, null);
    }

    /// <summary>A plan with a clock handed in, so that a test can let the time run out without waiting.</summary>
    internal static CensusIdentityPlan WithClock(
        Func<TimeSpan> elapsed,
        int perFolderLimit = DefaultPerFolderLimit,
        int perStoreItemBudget = DefaultPerStoreItemBudget,
        int identityTimeBudgetMs = DefaultIdentityTimeBudgetMs)
    {
        ArgumentNullException.ThrowIfNull(elapsed);
        return new CensusIdentityPlan(null, perFolderLimit, perStoreItemBudget, identityTimeBudgetMs, elapsed);
    }

    /// <summary>The plan for after the run, with a clock handed in.</summary>
    internal static CensusIdentityPlan RepeatingWithClock(
        IReadOnlyDictionary<string, FolderCensus> baseline,
        Func<TimeSpan> elapsed,
        int perFolderLimit = DefaultPerFolderLimit,
        int identityTimeBudgetMs = DefaultIdentityTimeBudgetMs)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        ArgumentNullException.ThrowIfNull(elapsed);
        HashSet<string> folders = new(StringComparer.OrdinalIgnoreCase);
        foreach (KeyValuePair<string, FolderCensus> entry in baseline)
        {
            if (entry.Value.HasIdentities)
            {
                folders.Add(entry.Key);
            }
        }

        return new CensusIdentityPlan(folders, perFolderLimit, 0, identityTimeBudgetMs, elapsed);
    }

    /// <summary>Whether this folder is listed as well as counted.</summary>
    /// <param name="folderKey">The folder's key in the census, with its prefix for a folder that empties by itself.</param>
    /// <param name="isVolatile">True for a folder that Outlook empties by itself.</param>
    /// <param name="itemCount">What the folder holds now.</param>
    public bool ShouldIdentify(string folderKey, bool isVolatile, int itemCount)
    {
        return TryIdentify(folderKey, isVolatile, itemCount, out _);
    }

    /// <summary>
    /// Whether this folder is listed, and if not, why. The census keeps the reason with the folder, and the tripwire's
    /// message names it, so that a reader looks for the right remedy (<see cref="CensusReadingStrength"/>).
    /// </summary>
    /// <param name="folderKey">The folder's key in the census, with its prefix for a folder that empties by itself.</param>
    /// <param name="isVolatile">True for a folder that Outlook empties by itself.</param>
    /// <param name="itemCount">What the folder holds now.</param>
    /// <param name="reason">Why it is not listed, or <see cref="CensusCountReason.Walked"/> when it is.</param>
    public bool TryIdentify(string folderKey, bool isVolatile, int itemCount, out CensusCountReason reason)
    {
        if (!WantsToIdentify(folderKey, isVolatile, itemCount, out reason))
        {
            return false;
        }

        // The clock is asked last, so that the counter holds only folders this plan would have listed.
        if (_elapsed() >= _identityTimeBudget)
        {
            FoldersDeniedByClock++;
            reason = CensusCountReason.IdentityClockExpired;
            return false;
        }

        reason = CensusCountReason.Walked;
        return true;
    }

    /// <summary>The rules of size and of comparison, without the clock.</summary>
    private bool WantsToIdentify(string folderKey, bool isVolatile, int itemCount, out CensusCountReason reason)
    {
        if (_repeatFolders != null)
        {
            if (!_repeatFolders.Contains(folderKey))
            {
                reason = CensusCountReason.NotIdentifiedAtBaseline;
                return false;
            }

            if (itemCount > _perFolderLimit * RepeatGrowthHeadroom)
            {
                reason = CensusCountReason.AbovePerFolderLimit;
                return false;
            }

            reason = CensusCountReason.Walked;
            return true;
        }

        // Without this, a plan that only counts would still claim the empty folders as listed.
        if (_perFolderLimit <= 0)
        {
            reason = CensusCountReason.PlanIsCountOnly;
            return false;
        }

        // Such a folder gets smaller by itself, so an item that leaves it is never a failure and the list would be wasted.
        // Deleted Items is also the largest folder of most stores.
        if (isVolatile)
        {
            reason = CensusCountReason.SelfPruningFolder;
            return false;
        }

        if (itemCount > _perFolderLimit)
        {
            reason = CensusCountReason.AbovePerFolderLimit;
            return false;
        }

        // After the limit per folder: for a folder that is too large by itself, the store's budget would be the wrong
        // reason.
        if (itemCount > _remaining)
        {
            reason = CensusCountReason.StoreItemBudgetSpent;
            return false;
        }

        reason = CensusCountReason.Walked;
        return true;
    }

    /// <summary>Records a folder that was listed to the end.</summary>
    public void Spend(int items)
    {
        IdentifiedFolders++;
        IdentifiedItems += items;
        _remaining -= items;
        if (_remaining < 0)
        {
            _remaining = 0;
        }
    }

    /// <summary>Records one contacts folder or calendar that was listed; it takes nothing from the budget for mail.</summary>
    public void NoteListed(int items)
    {
        ListedFolders++;
        ListedItems += items;
    }

    /// <summary>Records that one more folder was reached, before it is decided whether to list it.</summary>
    public void NoteFolderMeasured()
    {
        MeasuredFolders++;
    }

    /// <summary>Records a folder this plan chose to list and had to count.</summary>
    public void NoteDegradedToCount()
    {
        FoldersDegradedToCount++;
    }

    /// <summary>One line for the run's log: what the census read.</summary>
    public string Describe()
    {
        string line = MeasuredFolders.ToString(CultureInfo.InvariantCulture) + " folder(s) measured, "
            + IdentifiedFolders.ToString(CultureInfo.InvariantCulture) + " folder(s), "
            + IdentifiedItems.ToString(CultureInfo.InvariantCulture) + " item(s) identified";
        if (ListedFolders > 0)
        {
            line += ", " + ListedFolders.ToString(CultureInfo.InvariantCulture) + " contacts folder(s) and calendar(s) listed with "
                + ListedItems.ToString(CultureInfo.InvariantCulture) + " item(s)";
        }

        if (FoldersDegradedToCount > 0)
        {
            line += ", " + FoldersDegradedToCount.ToString(CultureInfo.InvariantCulture)
                + " folder(s) fell back to counting";
        }

        // In capitals, because the guard is then weaker than the log would otherwise suggest.
        if (FoldersDeniedByClock > 0)
        {
            line += ", IDENTITY TIME BUDGET EXPIRED ("
                + _identityTimeBudget.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s) - "
                + FoldersDeniedByClock.ToString(CultureInfo.InvariantCulture)
                + " folder(s) counted instead of walked";
        }

        return line;
    }
}
