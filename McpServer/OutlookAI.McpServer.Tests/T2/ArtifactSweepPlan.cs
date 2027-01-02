// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What the sweep of test items may do to one store.</summary>
public enum ArtifactSweepAction
{
    /// <summary>Count, delete what is found, count again and require zero: a store the tests may write to.</summary>
    Sweep = 0,

    /// <summary>Count only: a store the write allowlist refuses. A tagged item in it is reported, never deleted.</summary>
    CountOnly = 1,
}

/// <summary>
/// Why the sweep may not delete from a store. Each reason reads differently in a refusal: somebody declared the store off
/// limits, it is somebody else's mailbox, or nothing grants it.
/// </summary>
public enum ArtifactSweepWithheld
{
    /// <summary>Nothing is withheld: the sweep may delete here.</summary>
    NotWithheld = 0,

    /// <summary>Named in <c>bystanderStoreDisplayNames</c>: the count tripwire watches it because nothing may write to it.</summary>
    DeclaredBystander = 1,

    /// <summary>
    /// Named in <c>expectedDelegateStoreDisplayNames</c>: a delegate or shared mailbox, somebody else's mail, read-only for
    /// tests (mailbox-safety rule 3).
    /// </summary>
    ReadOnlyDelegate = 2,

    /// <summary>Not declared at all: the allowlist grants no delete on it. A gap in the settings, not a decision.</summary>
    NoGrant = 3,
}

/// <summary>
/// Decides, store by store and before any COM call, what the sweep of test items does. Every live run must end with no item
/// that carries the live-tier subject tag (mailbox-safety rule 4).
/// <para>
/// It visits every store the count tripwire watches (<see cref="LiveStoreCountTripwire.WatchedStores"/>): the primary
/// stores, the delegate and shared mailboxes and the bystanders. The tripwire fails only when a count goes down, so a test
/// item that turned up in one of those stores would pass it in silence. That is why the sweep counts the stores it may not
/// touch as well, and fails on one that holds something.
/// </para>
/// <para>
/// It deletes only where the write allowlist grants a delete. A bystander can hold the measurement corpus or a real mailbox,
/// and a delete aimed there must be impossible whatever the items' subjects say. The allowlist is asked, not the list of
/// bystanders, because it answers for every kind of store.
/// </para>
/// <para>
/// In a store the tests write to, the copies of a mail sent to itself can arrive late, so one purge goes before the count
/// that decides.
/// </para>
/// <para>
/// Names in, text out: no COM and no settings file, so T1 holds every branch without a mailbox.
/// </para>
/// </summary>
public static class ArtifactSweepPolicy
{
    /// <summary>The words a refusal starts with when a store that nothing may write to holds a tagged item. T1 looks for them.</summary>
    public const string Residue = "TAGGED ARTIFACT IN A STORE NO TEST MAY WRITE TO";

    /// <summary>The words of the refusal when the sweep has no store to visit.</summary>
    public const string NothingToVisit = "THE ARTIFACT SWEEP WAS GIVEN NO STORE TO VISIT";

    /// <summary>
    /// Plans the sweep over the stores the count tripwire watches. It asks the tripwire's own list, because a list made here
    /// could leave a store watched for loss and not for arrival.
    /// </summary>
    public static ArtifactSweepPlan Assess(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return Assess(LiveStoreCountTripwire.WatchedStores(settings), LiveStoreWriteGuard.Build(settings));
    }

    /// <summary>
    /// Plans the sweep over <paramref name="watchedStores"/> under <paramref name="allowlist"/>: one step per distinct
    /// store, in the order given, with whether the sweep may delete from it and why not.
    /// </summary>
    public static ArtifactSweepPlan Assess(
        IEnumerable<string>? watchedStores, StoreWriteAllowlist allowlist)
    {
        ArgumentNullException.ThrowIfNull(allowlist);

        List<ArtifactSweepStep> steps = new();
        HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
        foreach (string store in watchedStores ?? [])
        {
            if (string.IsNullOrWhiteSpace(store) || !seen.Add(store))
            {
                continue;
            }

            bool mayDelete = allowlist.IsAllowed(store, StoreWriteKind.Delete);
            steps.Add(new ArtifactSweepStep(
                store,
                mayDelete ? ArtifactSweepAction.Sweep : ArtifactSweepAction.CountOnly,
                Withheld(store, mayDelete, allowlist),
                allowlist.IsAllowed(store, StoreWriteKind.Folder)));
        }

        return new ArtifactSweepPlan(steps);
    }

    /// <summary>Why a store is off limits: a declared bystander first, then a declared delegate or shared mailbox, then no grant.</summary>
    private static ArtifactSweepWithheld Withheld(string store, bool mayDelete, StoreWriteAllowlist allowlist)
    {
        if (mayDelete)
        {
            return ArtifactSweepWithheld.NotWithheld;
        }

        if (allowlist.IsBystander(store))
        {
            return ArtifactSweepWithheld.DeclaredBystander;
        }

        return allowlist.IsKnownReadOnly(store)
            ? ArtifactSweepWithheld.ReadOnlyDelegate
            : ArtifactSweepWithheld.NoGrant;
    }

    /// <summary>
    /// Counts every store of <paramref name="plan"/>, purges and recounts the ones that may be purged, reports one line per
    /// store, and throws once at the end with every refusal: a live run takes minutes, so one run has to show every problem.
    /// <para>
    /// <paramref name="purgeUntilStableZero"/> is never called for a <see cref="ArtifactSweepAction.CountOnly"/> store. The
    /// COM calls come in as delegates, so T1 can hold that with stand-ins.
    /// </para>
    /// </summary>
    /// <param name="plan">The decision per store, from <see cref="Assess(LiveTestSettings)"/>.</param>
    /// <param name="countTagged">Counts tagged items in one store. Read-only.</param>
    /// <param name="purgeUntilStableZero">Deletes tagged items from one store until the count holds at zero.</param>
    /// <param name="report">Where the lines go.</param>
    /// <param name="preExisting">
    /// The tagged items that a store the plan may not purge held before the run, by store
    /// (<see cref="LiveArtifactBaseline"/>). Such a store passes when it still holds exactly that many: they are reported
    /// and left alone. With more, something arrived; with fewer, something left a store that nothing may delete from.
    /// Without an entry the store must hold none. A store the plan may purge ignores it.
    /// </param>
    /// <param name="countOfThisRun">
    /// Counts the items with this run's marker in one store. Read-only. Asked of a store the plan may not purge, which fails
    /// on any, because the number before the run does not tell one mail from another.
    /// </param>
    /// <returns>The plan that was walked, so a caller may assert on its shape.</returns>
    public static ArtifactSweepPlan Run(
        ArtifactSweepPlan plan,
        Func<string, int> countTagged,
        Action<string> purgeUntilStableZero,
        Action<string> report,
        IReadOnlyDictionary<string, int>? preExisting = null,
        Func<string, int>? countOfThisRun = null)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(countTagged);
        ArgumentNullException.ThrowIfNull(purgeUntilStableZero);
        ArgumentNullException.ThrowIfNull(report);

        report(plan.Describe());

        // A sweep over no store counts nothing and finds nothing, which would read as a clean run.
        string? vacuous = plan.Refusal();
        if (vacuous != null)
        {
            throw new InvalidOperationException(vacuous);
        }

        List<string> refusals = new();
        foreach (ArtifactSweepStep step in plan.Steps)
        {
            int count = countTagged(step.Store);
            if (count > 0 && step.MayDelete)
            {
                report(step.Purging(count));
                purgeUntilStableZero(step.Store);
                count = countTagged(step.Store);
            }

            int before = 0;
            if (!step.MayDelete && preExisting != null && preExisting.TryGetValue(step.Store, out int known) && known > 0)
            {
                before = known;
            }

            // With as many as before the run, one of this run can stand in the place of one that went.
            int ofThisRun = !step.MayDelete && count > 0 ? countOfThisRun?.Invoke(step.Store) ?? 0 : 0;
            report(step.Announce(count, before, ofThisRun));
            string? refusal = step.Refusal(count, before, ofThisRun);
            if (refusal != null)
            {
                refusals.Add(refusal);
            }
        }

        if (refusals.Count > 0)
        {
            throw new InvalidOperationException(string.Join(Environment.NewLine, refusals));
        }

        return plan;
    }

    /// <summary>
    /// Removes the test folders of every store the plan may remove a folder from, also when no tagged item was found: an
    /// empty test folder would otherwise stay for good. A store in which a test may make no folder is not visited; the count
    /// tripwire fails on a folder added there. Returns the refusals: a test folder that still stands, and a place that would
    /// not open, where one may stand unseen.
    /// </summary>
    /// <param name="plan">The per-store decision.</param>
    /// <param name="read">Reads one store's test folders. Read-only.</param>
    /// <param name="remove">Removes one store's test folders, deepest first, with the tagged items in them.</param>
    /// <param name="report">Where the per-store lines go.</param>
    public static IReadOnlyList<string> SweepTestFolders(
        ArtifactSweepPlan plan, Func<string, TestFolderReading> read, Action<string> remove, Action<string> report)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(read);
        ArgumentNullException.ThrowIfNull(remove);
        ArgumentNullException.ThrowIfNull(report);
        List<string> refusals = new();
        foreach (string store in plan.Steps.Where(s => s.MayRemoveFolders).Select(s => s.Store))
        {
            TestFolderReading found = read(store);
            TestFolderReading left = found;
            if (found.Any)
            {
                remove(store);
            }

            if (found.Any || found.NotOpened > 0)
            {
                left = read(store);
            }

            report("test folders[" + store + "]: " + found.Describe() + (found.Any ? "; after their removal " + left.Describe() : string.Empty));
            if (left.Standing > 0 || left.NotOpened > 0)
            {
                refusals.Add("test folders[" + store + "]: " + left.Describe() + " after the sweep - no test folder left is not proven.");
            }
        }

        return refusals;
    }
}

/// <summary>A store's test folders, by what they ask for (<see cref="LiveOutlookTestMailer.ReadTestFolders"/>).</summary>
/// <param name="Standing">Test folders outside Deleted Items, or with something in them: a cleanup that did not work.</param>
/// <param name="EmptyInDeletedItems">
/// Empty ones in Deleted Items, which a run may end with: a folder made and deleted in one Outlook session can stay there
/// until Outlook restarts (<see cref="LiveOutlookTestMailer.DeleteTestFolders"/>). The next run's sweep removes them.
/// </param>
/// <param name="NotOpened">Places in the folder tree that would not open, where a test folder may stand unseen.</param>
public sealed record TestFolderReading(int Standing, int EmptyInDeletedItems, int NotOpened)
{
    /// <summary>Whether there is a test folder at all.</summary>
    public bool Any => Standing + EmptyInDeletedItems > 0;

    /// <summary>The counts in words, for the run's log.</summary>
    public string Describe() => Any || NotOpened > 0
        ? Standing + " standing, " + EmptyInDeletedItems + " empty in Deleted Items until Outlook restarts, "
            + NotOpened + " place(s) in the folder tree would not open"
        : "none";
}

/// <summary>One store's place in the sweep: whether it is swept or only counted, and why.</summary>
public sealed class ArtifactSweepStep
{
    internal ArtifactSweepStep(string store, ArtifactSweepAction action, ArtifactSweepWithheld withheld, bool mayRemoveFolders)
    {
        MayRemoveFolders = mayRemoveFolders;
        Store = store;
        Action = action;
        Withheld = withheld;
    }

    /// <summary>The store's display name, as the settings spell it.</summary>
    public string Store { get; }

    /// <summary>What the sweep may do here.</summary>
    public ArtifactSweepAction Action { get; }

    /// <summary>Why no delete is allowed here, for the words of a refusal.</summary>
    public ArtifactSweepWithheld Withheld { get; }

    /// <summary>True when the store is named in <c>bystanderStoreDisplayNames</c>.</summary>
    public bool DeclaredBystander => Withheld == ArtifactSweepWithheld.DeclaredBystander;

    /// <summary>True when the store is named in <c>expectedDelegateStoreDisplayNames</c>: read-only for tests (mailbox-safety rule 3).</summary>
    public bool ReadOnlyDelegate => Withheld == ArtifactSweepWithheld.ReadOnlyDelegate;

    /// <summary>True when the sweep may delete from this store.</summary>
    public bool MayDelete => Action == ArtifactSweepAction.Sweep;

    /// <summary>True when the sweep may remove a test folder from this store.</summary>
    public bool MayRemoveFolders { get; }

    /// <summary>The line printed before a purge.</summary>
    /// <param name="found">The count that triggered the purge.</param>
    public string Purging(int found)
    {
        return "sweep[" + Store + "]: " + found + " late-materialized tagged artifact(s) found - "
            + "purging (documented sent-copy lag)";
    }

    /// <summary>
    /// The line of a store after its last count, printed for every store. One that is only counted says so, so a zero there
    /// does not read as swept clean.
    /// </summary>
    /// <param name="count">The final count for this store.</param>
    /// <param name="preExisting">
    /// For a store that is only counted: the tagged items it held before the run. The line then gives what the run left, and
    /// names the earlier ones apart.
    /// </param>
    /// <param name="ofThisRun">For such a store: how many of them carry this run's marker.</param>
    public string Announce(int count, int preExisting = 0, int ofThisRun = 0)
    {
        if (MayDelete || preExisting <= 0)
        {
            string line = "sweep[" + Store + "]: taggedArtifacts=" + count;
            return MayDelete ? line : line + " - COUNTED, NOT SWEPT (" + Because() + ")";
        }

        return "sweep[" + Store + "]: taggedArtifacts=" + Math.Max(ofThisRun, count - preExisting) + " - COUNTED, NOT SWEPT ("
            + Because() + "); preExisting=" + preExisting + " tagged item(s) this store held before the run, read "
            + count + " now - left alone, not this run's";
    }

    /// <summary>
    /// The refusal for a store's last count, or null when nothing is wrong. A swept store that still holds test items was
    /// not cleaned. A store that is only counted and holds one got it from a write that should not have been possible, and
    /// no other guard reports that.
    /// </summary>
    /// <param name="count">The final count for this store.</param>
    /// <param name="preExisting">For a store counted and not swept: the tagged items it held before the run.</param>
    /// <param name="ofThisRun">For such a store: how many of them carry this run's marker. Any is this run's, whatever the count was before.</param>
    public string? Refusal(int count, int preExisting = 0, int ofThisRun = 0)
    {
        if (!MayDelete && preExisting > 0)
        {
            if (ofThisRun > 0)
            {
                return Residue(Math.Max(ofThisRun, count - preExisting));
            }

            if (count < preExisting)
            {
                return "sweep[" + Store + "]: " + (preExisting - count) + " of the " + preExisting + " tagged item(s) this store held "
                    + "before the run are gone, and " + Because() + " - nothing in the run may delete from it. Find out what "
                    + "removed them before running again.";
            }

            return count > preExisting ? Residue(count - preExisting) : null;
        }

        if (count <= 0)
        {
            return null;
        }

        if (MayDelete)
        {
            return "sweep[" + Store + "]: " + count + " tagged artifact(s) still present after a "
                + "stable-zero purge. The live tier must end with none anywhere (mailbox-safety "
                + "rule 4) - check the store by hand before running again.";
        }

        return Residue(count);
    }

    /// <summary>The refusal text for a count the sweep is not allowed to act on.</summary>
    private string Residue(int count)
    {
        return ArtifactSweepPolicy.Residue + ": store '" + Store + "' holds " + count
            + " item(s) carrying the live-tier subject tag, and " + Because() + "." + Environment.NewLine
            + "  NOTHING HERE WILL DELETE THEM: no test may write to this store, and it can "
            + "hold a real mailbox or the measurement corpus, so the sweep "
            + "counts it and stops." + Environment.NewLine
            + "  Nor would any other guard have told you: the per-store count tripwire fires on "
            + "an item-count DECREASE, and this is an increase." + Environment.NewLine
            + "  Either a test wrote where the allowlist says it cannot - in which case find it "
            + "before running the tier again - or a real item's subject contains the live-tier "
            + "tag, in which case it is a person's mail and must be left alone. Inspect it by "
            + "hand. Do not widen the guard and do not sweep this store.";
    }

    /// <summary>Why this store is only counted, as words in a sentence.</summary>
    private string Because()
    {
        switch (Withheld)
        {
            case ArtifactSweepWithheld.DeclaredBystander:
                return "declared BYSTANDER - the count tripwire watches it precisely because "
                    + "nothing writes to it, so no test may write to it";

            case ArtifactSweepWithheld.ReadOnlyDelegate:
                return "a declared DELEGATE/SHARED mailbox - somebody else's mail, READ-ONLY for "
                    + "tests under mailbox-safety rule 3";

            default:
                return "the write allowlist grants no delete on it";
        }
    }
}

/// <summary>One run's sweep, store by store (<see cref="ArtifactSweepPolicy"/>).</summary>
public sealed class ArtifactSweepPlan
{
    internal ArtifactSweepPlan(IReadOnlyList<ArtifactSweepStep> steps)
    {
        Steps = steps;
        Swept = steps.Where(s => s.MayDelete).Select(s => s.Store).ToList();
        CountedOnly = steps.Where(s => !s.MayDelete).Select(s => s.Store).ToList();
    }

    /// <summary>Every store to visit, once each, in the order the settings name them.</summary>
    public IReadOnlyList<ArtifactSweepStep> Steps { get; }

    /// <summary>The stores this sweep may delete from.</summary>
    public IReadOnlyList<string> Swept { get; }

    /// <summary>The stores it counts and leaves alone.</summary>
    public IReadOnlyList<string> CountedOnly { get; }

    /// <summary>True when the sweep would visit no store: a green result would then mean nothing, so it is a refusal.</summary>
    public bool ProvesNothing => Steps.Count == 0;

    /// <summary>The one-line summary printed before the sweep.</summary>
    public string Describe()
    {
        string line = "artifact sweep: " + Steps.Count + " store(s) - " + Swept.Count
            + " swept, " + CountedOnly.Count + " counted and left alone";
        if (CountedOnly.Count == 0)
        {
            return line;
        }

        return line + " (" + string.Join(", ", CountedOnly.Select(s => "'" + s + "'")) + ")";
    }

    /// <summary>The refusal when there is no store to visit, or null.</summary>
    public string? Refusal()
    {
        if (!ProvesNothing)
        {
            return null;
        }

        return "REFUSING to report a clean sweep: " + ArtifactSweepPolicy.NothingToVisit
            + ". It would count nothing, find nothing and report zero tagged artifacts, which is "
            + "the same output a genuinely clean run produces - so it cannot tell a swept profile "
            + "from an unswept one." + Environment.NewLine
            + "  What this walks is the count tripwire's watched set - "
            + "'expectedStoreDisplayNames' plus 'expectedDelegateStoreDisplayNames' plus "
            + "'bystanderStoreDisplayNames' in the live-test settings. All three are empty, or "
            + "every entry in them is blank.";
    }
}
