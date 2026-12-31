// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One item as the census sees it. Deliberately content-free (S3): an opaque
/// <see cref="Id"/>, a move-stable <see cref="Fingerprint"/> built from metadata, and a
/// flag saying whether the SUBJECT carried the live-tier tag. The subject itself is read
/// in-process to compute that flag and is never stored, never logged and never printed -
/// only the boolean leaves the census.
/// </summary>
public readonly struct CensusItem
{
    /// <summary>Builds one census entry.</summary>
    /// <param name="id">The item's EntryID at census time. Opaque, and unique within a folder.</param>
    /// <param name="fingerprint">
    /// A key that survives a move between folders, or null when the item had no usable one.
    /// EntryIDs do NOT survive a move - Outlook reissues them - so a moved item can only be
    /// recognised at its destination by something derived from the message itself.
    /// </param>
    /// <param name="tagged">True when the subject carried <see cref="LiveOutlookTestMailer.SubjectTag"/>.</param>
    /// <param name="state">A contact's last change and size, which move when it changes; null for everything else.</param>
    public CensusItem(string id, string? fingerprint, bool tagged, string? state = null)
    {
        Id = id;
        Fingerprint = fingerprint;
        Tagged = tagged;
        State = state;
    }

    /// <summary>The item's EntryID when the census ran. Opaque; safe to print.</summary>
    public string Id { get; }

    /// <summary>Move-stable key, or null when none could be read.</summary>
    public string? Fingerprint { get; }

    /// <summary>True when this item was created by the live tier.</summary>
    public bool Tagged { get; }

    /// <summary>A contact's last change and size, or null for mail and appointments.</summary>
    public string? State { get; }
}

/// <summary>What a counted folder holds, which decides what the guard asks of it.</summary>
public enum CensusFolderKind
{
    /// <summary>Mail: an item may be filed elsewhere, never removed.</summary>
    Mail = 0,

    /// <summary>Contacts: none may be gone and none may be changed.</summary>
    Contacts,

    /// <summary>A calendar: no appointment may be gone; one that arrives is noted.</summary>
    Calendar,
}

/// <summary>
/// One folder's census: how many items it held, and - when the identity budget stretched
/// that far - WHICH items. A count alone is blind in both directions: it cannot tell a
/// deletion from a move, and it cannot see one item removed while another arrives. The
/// item list is what removes both blind spots, and it is optional because capturing it
/// over a real profile's Archive and Deleted Items would cost more than the run.
/// </summary>
public sealed class FolderCensus
{
    private FolderCensus(int count, IReadOnlyList<CensusItem>? items, CensusCountReason countReason, CensusFolderKind kind)
    {
        Count = count;
        Items = items;
        CountReason = countReason;
        Kind = kind;
    }

    /// <summary>What the folder holds.</summary>
    public CensusFolderKind Kind { get; }

    /// <summary>Items the folder held. Equals <c>Items.Count</c> whenever identities were captured.</summary>
    public int Count { get; }

    /// <summary>The items, or null when only the count was affordable.</summary>
    public IReadOnlyList<CensusItem>? Items { get; }

    /// <summary>
    /// Why this folder was counted rather than walked, or <see cref="CensusCountReason.Walked"/>
    /// when it was walked. Recorded rather than inferred: the verdict text used to name ONE of the
    /// six possible causes unconditionally, and named the wrong one whenever the cause was the
    /// clock, an unusable table or a repeat pass with no baseline reading to match. See
    /// <see cref="CensusReadingStrength"/>.
    /// </summary>
    public CensusCountReason CountReason { get; }

    /// <summary>True when this folder can be compared item by item rather than by count.</summary>
    public bool HasIdentities => Items != null;

    /// <summary>
    /// A folder measured by <c>Folder.Items.Count</c> alone, with the reason it was not walked.
    /// </summary>
    /// <param name="count">What the folder held.</param>
    /// <param name="reason">
    /// Why the walk did not happen. <see cref="CensusCountReason.Walked"/> is refused: a count-only
    /// reading whose reason says it was walked is a contradiction, and leaving it constructible is
    /// how "reason not recorded" would quietly become the commonest answer.
    /// </param>
    /// <param name="kind">What the folder holds.</param>
    public static FolderCensus CountOnly(int count, CensusCountReason reason, CensusFolderKind kind = CensusFolderKind.Mail)
    {
        if (reason == CensusCountReason.Walked)
        {
            throw new ArgumentOutOfRangeException(
                nameof(reason), reason,
                "a folder recorded as counted must say why it was not walked.");
        }

        return new FolderCensus(count, null, reason, kind);
    }

    /// <summary>A folder walked item by item. The count IS the walk, so the two cannot disagree.</summary>
    public static FolderCensus WithItems(IReadOnlyList<CensusItem> items, CensusFolderKind kind = CensusFolderKind.Mail)
    {
        ArgumentNullException.ThrowIfNull(items);
        return new FolderCensus(items.Count, items, CensusCountReason.Walked, kind);
    }
}

/// <summary>
/// One failure, as a stable SUBJECT and a human message about it.
/// <para>
/// The two are separate because they are compared for different purposes. The message
/// carries the tallies a reader needs - what the folder held before, what it holds now, how
/// many items arrived - and every one of those moves when a mail lands. The key names only
/// the thing that failed: this kind of failure, in this store, in this folder. Confirming a
/// suspected loss means asking whether the SAME thing failed twice, and asking that of the
/// rendered message instead would mean one arriving mail could dismiss a real deletion as
/// enumeration noise.
/// </para>
/// </summary>
public readonly struct TripwireFailure
{
    /// <summary>Builds one failure.</summary>
    /// <param name="key">Stable subject: kind, store and folder. Never a count.</param>
    /// <param name="message">The reportable line, tallies included.</param>
    public TripwireFailure(string key, string message)
    {
        Key = key;
        Message = message;
    }

    /// <summary>What failed, in terms that do not move between two censuses seconds apart.</summary>
    public string Key { get; }

    /// <summary>The line a human reads.</summary>
    public string Message { get; }
}

/// <summary>Verdict of one before/after comparison. Failures fail the suite; notes are informational.</summary>
public sealed class TripwireVerdict
{
    internal TripwireVerdict(
        IReadOnlyList<TripwireFailure> failures, IReadOnlyList<string> notes, string? attribution = null)
    {
        FailureRecords = failures;
        Failures = failures.Select(f => f.Message).ToList();
        Notes = notes;
        Attribution = attribution;
    }

    /// <summary>Losses: items or folders that left a mailbox the suite may not write to.</summary>
    public IReadOnlyList<string> Failures { get; }

    /// <summary>
    /// The same failures with their stable keys attached, for the confirmation census.
    /// Materialised once alongside <see cref="Failures"/> so the two can never disagree.
    /// </summary>
    public IReadOnlyList<TripwireFailure> FailureRecords { get; }

    /// <summary>Benign observations (mail arriving elsewhere during the run, filing, hub churn).</summary>
    public IReadOnlyList<string> Notes { get; }

    /// <summary>
    /// What the evidence says about WHO did it, or null when nothing failed. Never guesses:
    /// it says "the suite" only when a departed item carried the live-tier tag, and otherwise
    /// says the question is undecidable from a before/after census - which it is.
    /// </summary>
    public string? Attribution { get; }

    /// <summary>True when anything must fail the suite.</summary>
    public bool Failed => Failures.Count > 0;

    /// <summary>One multi-line message naming every store/folder/item, ending in the attribution.</summary>
    public string Describe()
    {
        string body = "STORE COUNT TRIPWIRE: the live tier changed mailboxes it may not touch."
            + Environment.NewLine + string.Join(Environment.NewLine, Failures);
        return Attribution == null ? body : body + Environment.NewLine + Attribution;
    }
}

/// <summary>
/// What the census is entitled to conclude from the stores it watches, worked out before it
/// reads a single folder.
/// <para>
/// Three populations, because the tripwire treats them differently and only one of them can
/// actually make it fire:
/// <list type="bullet">
/// <item><b>bystanders</b> - declared watched-and-never-written. Every change in one is
/// evidence of a fault, because no test may produce one.</item>
/// <item><b>writable</b> - watched, not the hub, and the write allowlist lets something
/// through. The census still polices these, but "nothing but the suite changes a mailbox
/// here" is not true of them, so a firing there could be the suite's own doing.</item>
/// <item><b>policed</b> - watched, not the hub, and denied every kind of write. The stores
/// the guard can speak about, whether or not anybody declared them.</item>
/// </list>
/// </para>
/// <para>
/// <b>An empty <see cref="Policed"/> set refuses the tier.</b> It used to warn and proceed, on
/// the argument that a run over one PST that is also the hub is a legitimate smoke test. The
/// argument fails on what such a run then REPORTS: the census visits every folder, identifies
/// nothing, and prints <c>0 failure(s)</c> - a sentence that reads as coverage and is produced
/// by arithmetic that could not have reached any other answer. A guard that cannot fail is
/// worse than no guard, because no guard at least leaves a hole somebody can see.
/// </para>
/// </summary>
public sealed class TripwireWatchReport
{
    internal TripwireWatchReport(
        string hub,
        IReadOnlyList<string> bystanders,
        IReadOnlyList<string> policed,
        IReadOnlyList<string> writable,
        IReadOnlyList<string> violations)
    {
        Hub = hub;
        Bystanders = bystanders;
        Policed = policed;
        Writable = writable;
        Violations = violations;
    }

    /// <summary>The designated test hub, which the census exempts. Named by the refusals.</summary>
    public string Hub { get; }

    /// <summary>The declared bystanders, in the order declared.</summary>
    public IReadOnlyList<string> Bystanders { get; }

    /// <summary>Watched non-hub stores the allowlist denies outright - what a firing can be about.</summary>
    public IReadOnlyList<string> Policed { get; }

    /// <summary>Watched non-hub stores the allowlist still lets something through on.</summary>
    public IReadOnlyList<string> Writable { get; }

    /// <summary>Declarations the rest of the configuration contradicts. Empty is the only acceptable value.</summary>
    public IReadOnlyList<string> Violations { get; }

    /// <summary>True when nothing declared a bystander is writable, and every one of them is watched.</summary>
    public bool Sound => Violations.Count == 0;

    /// <summary>
    /// True when the census could not fail on any store whatever happened: nothing it watches
    /// is both non-hub and unwritable. <b>A refusal</b> - see the class remarks for why it stopped
    /// being a warning.
    /// </summary>
    public bool ProvesNothing => Policed.Count == 0;

    /// <summary>
    /// True when the live tier may run: every declaration holds, AND the census has at least one
    /// store it could fail on. Exactly the condition <see cref="Refusal"/> returns null for, and
    /// the reason both halves are asked in one place - a caller that checked only one of them
    /// would let the other configuration through.
    /// </summary>
    public bool Usable => Sound && !ProvesNothing;

    /// <summary>The one-line summary printed at the top of a live run.</summary>
    public string Describe()
    {
        string line = "watch soundness: " + Bystanders.Count + " declared bystander(s), "
            + Policed.Count + " store(s) this census can fail on, "
            + Writable.Count + " watched store(s) the suite may still write to";
        return ProvesNothing
            ? line + " - REFUSED: " + NoFailableStore
            : line;
    }

    /// <summary>
    /// The refusal text, or null when the configuration holds together. Every reason is reported
    /// in one message rather than one per run: a machine being configured has both faults at once
    /// often enough, and finding the second one only after fixing the first costs another live run.
    /// </summary>
    public string? Refusal()
    {
        List<string> reasons = new();
        if (!Sound)
        {
            reasons.Add(ContradictedDeclaration());
        }

        if (ProvesNothing)
        {
            reasons.Add(NothingToFailOn());
        }

        return reasons.Count == 0 ? null : string.Join(Environment.NewLine, reasons);
    }

    /// <summary>The phrase to grep a run log for. Kept in one place because the docs quote it.</summary>
    internal const string NoFailableStore = "NO STORE THIS CENSUS WATCHES CAN PRODUCE A FAILURE";

    private string ContradictedDeclaration()
    {
        return "REFUSING to run the live tier: the count tripwire watches "
            + Violations.Count + " store(s) whose declaration the rest of the live-test "
            + "settings contradicts." + Environment.NewLine
            + string.Join(Environment.NewLine, Violations) + Environment.NewLine
            + "  A bystander is the store the tripwire exists to watch; a bystander the suite "
            + "may write to, or one the census never visits, makes every 'nothing changed' it "
            + "reports about that store meaningless. Fix the settings - never the guard.";
    }

    /// <summary>
    /// The refusal for a census that cannot fail. Written for whoever hits it, who is configuring
    /// a machine and has not read this file: it says which stores were considered, why none of them
    /// counts, and the exact settings keys that fix it.
    /// </summary>
    private string NothingToFailOn()
    {
        string head = "REFUSING to run the live tier: " + NoFailableStore + ". This census would "
            + "visit every folder, identify nothing and report '0 failure(s)' whatever had "
            + "happened to the mail, so it cannot tell an untouched mailbox from a ransacked one."
            + Environment.NewLine
            + "  The hub '" + Hub + "' is exempt - it is the one store the suite is allowed to "
            + "write in, so nothing it does there is evidence of anything." + Environment.NewLine;

        string body = Writable.Count > 0
            ? "  The other " + Writable.Count + " watched store(s) are ones the suite may still "
                + "write to: " + string.Join(", ", Writable.Select(s => "'" + s + "'")) + "."
                + Environment.NewLine
                + "  TO FIX - one line of settings: add one of those names to "
                + "'bystanderStoreDisplayNames' in the live-test settings file. That denies every "
                + "test a write to it and leaves it censused, which is the whole of what the "
                + "tripwire needs. Pick a store no test needs to write in."
            : "  Nothing else is watched at all: the hub is the only store in "
                + "'expectedStoreDisplayNames' and 'expectedDelegateStoreDisplayNames', and "
                + "'bystanderStoreDisplayNames' adds none." + Environment.NewLine
                + "  TO FIX - give this machine one store no test may touch:" + Environment.NewLine
                + "    1. add a store to the Outlook profile. An empty PST is enough to lift this "
                + "refusal, but a few hundred ordinary items is better, because then the census "
                + "compares that store item by item instead of only counting it;" + Environment.NewLine
                + "    2. add its display name to 'expectedStoreDisplayNames', which is what gets "
                + "it censused;" + Environment.NewLine
                + "    3. add the same name to 'bystanderStoreDisplayNames', which is what denies "
                + "every test a write to it.";

        return head + body + Environment.NewLine
            + "  Docs/live-tier-on-the-vm.md section 1.3 is the same thing in prose and "
            + "Testbed/live-test-settings.example.json is a filled-in example. There is "
            + "deliberately no setting that turns this refusal off: the state it refuses is one "
            + "that reads as coverage in every report it appears in, which is the failure it "
            + "exists to prevent.";
    }
}

/// <summary>
/// Proves, before any COM call, that the stores the census watches and the stores the write
/// allowlist permits still agree with the bystander declaration.
/// <para>
/// The three answers are derived independently - <see cref="LiveStoreCountTripwire.WatchedStores"/>
/// from the settings' store lists, <see cref="StoreWriteAllowlist"/> from the same file's grant
/// and deny lists, and the declaration from <c>bystanderStoreDisplayNames</c> - so this is a
/// comparison rather than a restatement. It catches, among others, the hub named as its own
/// bystander (<see cref="StoreWriteAllowlist.IsAllowed"/> answers for the hub first and cannot
/// be told otherwise), a bystander the census stopped visiting, and any future reordering that
/// lets the identity-draft grant outrank the declaration.
/// </para>
/// <para>
/// It also refuses the configuration the census can conclude NOTHING from - no watched store that
/// is both non-hub and unwritable - which since 2026-08-24 is a refusal rather than the warning it
/// used to be. See <see cref="TripwireWatchReport"/>.
/// </para>
/// <para>
/// Pure, so CI drives every branch: the caller is behind a COM census no test on a runner can
/// execute, which is why the decision lives here and <see cref="Require"/> throws for it rather
/// than handing back a condition for the call site to get wrong.
/// </para>
/// </summary>
public static class TripwireWatchSoundness
{
    /// <summary>Classifies the watched set against the allowlist and the declaration.</summary>
    public static TripwireWatchReport Assess(
        IEnumerable<string>? watchedStores,
        StoreWriteAllowlist allowlist,
        IEnumerable<string>? declaredBystanders)
    {
        ArgumentNullException.ThrowIfNull(allowlist);

        List<string> watched = Distinct(watchedStores);
        List<string> bystanders = Distinct(declaredBystanders);
        HashSet<string> watchedSet = new(watched, StringComparer.OrdinalIgnoreCase);

        List<string> policed = new();
        List<string> writable = new();
        foreach (string store in watched)
        {
            // The hub is exempt only where the suite may write in it. On a read-only machine
            // (LiveWriteAccess.RefusesEveryWrite) nothing may be written anywhere, the hub included,
            // so the hub is a store the census can fail on like any other - which is what lets the
            // Exchange VM, whose one mailbox is also its hub, run at all (2026-10-03, Q108).
            if (allowlist.IsHub(store) && !allowlist.RefusesEveryWrite)
            {
                continue;
            }

            if (PermittedKinds(allowlist, store).Count > 0)
            {
                writable.Add(store);
            }
            else
            {
                policed.Add(store);
            }
        }

        List<string> violations = new();
        foreach (string store in bystanders)
        {
            IReadOnlyList<StoreWriteKind> permitted = PermittedKinds(allowlist, store);
            if (permitted.Count > 0)
            {
                violations.Add(
                    "  store '" + store + "' is declared a BYSTANDER and the write allowlist still permits "
                    + string.Join(", ", permitted.Select(k => k.ToString().ToLowerInvariant())) + " on it"
                    + (allowlist.IsHub(store)
                        ? " - it is also the designated test hub, and the hub is where the suite writes"
                        : string.Empty)
                    + ".");
            }
            else if (allowlist.IsHub(store))
            {
                // Asked on its own since Q74: on a read-only machine the allowlist permits nothing on
                // ANY store, so the line above can no longer catch a hub named as its own bystander -
                // and the contradiction is still there. The census exempts the hub from every
                // comparison, so a bystander that is the hub is a bystander nothing ever checks.
                violations.Add(
                    "  store '" + store + "' is declared a BYSTANDER and it is also the designated test hub, which "
                    + "the census exempts from every comparison - so nothing would ever check that it went untouched.");
            }

            if (!watchedSet.Contains(store))
            {
                violations.Add(
                    "  store '" + store + "' is declared a BYSTANDER and the census does not watch it, so "
                    + "nothing would ever check that it went untouched.");
            }
        }

        return new TripwireWatchReport(
            allowlist.HubStoreDisplayName, bystanders, policed, writable, violations);
    }

    /// <summary>
    /// Assesses and refuses the live tier when the configuration contradicts itself, or when it
    /// leaves the census no store it could fail on, returning the report so the caller has
    /// nothing left to decide.
    /// </summary>
    public static TripwireWatchReport Require(
        IEnumerable<string>? watchedStores,
        StoreWriteAllowlist allowlist,
        IEnumerable<string>? declaredBystanders)
    {
        TripwireWatchReport report = Assess(watchedStores, allowlist, declaredBystanders);
        string? refusal = report.Refusal();
        return refusal == null ? report : throw new InvalidOperationException(refusal);
    }

    private static IReadOnlyList<StoreWriteKind> PermittedKinds(StoreWriteAllowlist allowlist, string store)
    {
        return Enum.GetValues<StoreWriteKind>().Where(k => allowlist.IsAllowed(store, k)).ToList();
    }

    private static List<string> Distinct(IEnumerable<string>? stores)
    {
        List<string> ordered = new();
        HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
        foreach (string store in stores ?? [])
        {
            if (!string.IsNullOrWhiteSpace(store) && seen.Add(store))
            {
                ordered.Add(store);
            }
        }

        return ordered;
    }
}

/// <summary>
/// Pure comparison behind the per-store tripwire: a live run may add nothing and remove
/// nothing outside the designated test mailbox.
/// <para>
/// <b>What it can and cannot decide.</b> No before/after reading of a mailbox can name the
/// actor - Outlook records that an item is gone, never who removed it. So the guard stays
/// fail-closed on every removal it cannot explain, and spends its effort on making a firing
/// CHECKABLE instead: which items left, where they went, and whether any of them was the
/// suite's own. A guard nobody can check is a guard that gets waved through, and this one
/// stands between the suite and the incident that once destroyed real mail.
/// </para>
/// <para>
/// Tuned for low false positives, because a 27-minute run happens while real mail arrives
/// and a real person works:
/// <list type="bullet">
/// <item>item ARRIVALS outside the hub are normal (mail arriving, a rule filing it)
/// - noted, never failed;</item>
/// <item>an item that left one folder and turned up in ANOTHER ORDINARY FOLDER of the same
/// store was FILED, not lost - noted, never failed. This is the one exoneration the census
/// can actually prove, and it needs the identity capture: a count cannot see it;</item>
/// <item>item DEPARTURES that are not accounted for that way FAIL - including a departure
/// masked by an arrival, which a count tripwire cannot see at all;</item>
/// <item>a folder ADDED or REMOVED outside the hub FAILS - the suite creates folders only
/// in the hub, and removes only its own;</item>
/// <item>a CONTACT outside the hub that is gone or CHANGED FAILS, and so does an APPOINTMENT that
/// is gone; ones that arrive are noted. These say how many, never which;</item>
/// <item>a store besides the hub that a test may write contacts in is exempt in its contacts folders
/// and calendars, which the sweep polices there too, and in nothing else;</item>
/// <item>the hub is exempt here: its churn is tagged, and the zero-tagged-artifact sweep
/// plus the move/archive reconciliation already police it.</item>
/// </list>
/// </para>
/// </summary>
public static class StoreCountTripwire
{
    /// <summary>
    /// Marks a census entry the SYSTEM prunes on its own (Deleted Items ages out, junk mail
    /// expires, and Outlook writes and removes sync-issue reports unprompted). Shrinking
    /// there is not evidence of anything, so it is noted rather than failed - a tripwire
    /// that cries wolf gets ignored, which is the one outcome that must not happen.
    /// <para>
    /// It is NOT a benign DESTINATION, though: an item that left an ordinary folder and
    /// turned up in one of these was deleted or junked, and that still fails.
    /// </para>
    /// </summary>
    public const string VolatilePrefix = "~";

    /// <summary>
    /// How many departed items one failure line names before it summarises the rest. Five
    /// is enough to recognise an afternoon's mail and short enough that a mass deletion does
    /// not bury its own headline under a thousand EntryIDs.
    /// </summary>
    public const int MaxReportedDepartures = 5;

    /// <summary>True when a census key names a self-pruning folder.</summary>
    public static bool IsVolatile(string folderKey)
    {
        return folderKey != null && folderKey.StartsWith(VolatilePrefix, StringComparison.Ordinal);
    }

    private static string Display(string folderKey)
    {
        return IsVolatile(folderKey) ? folderKey[VolatilePrefix.Length..] + " (self-pruning)" : folderKey;
    }

    /// <summary>Compares two per-store, per-folder censuses.</summary>
    /// <param name="before">The baseline census, by store and folder.</param>
    /// <param name="after">The census after the run.</param>
    /// <param name="hubStoreDisplayName">The store exempt as the hub, or the empty string.</param>
    /// <param name="lazyHierarchyStores">Stores whose folder hierarchy syncs lazily (delegate stores).</param>
    /// <param name="confirmedRemovals">
    /// Items the run removed as the maintainer confirmed them, by EntryID (<see cref="ConfirmedRemovals"/>,
    /// Q138): such an item's departure is noted, not failed - but only from a folder identified item by item,
    /// only from the store named with it, only once, and only when the census found the item TAGGED. A folder
    /// read only as a count gets no such exoneration: its decrease fails as before. Null or empty: none.
    /// </param>
    /// <param name="testContactStores">
    /// Stores besides the hub whose contacts and calendars are exempt as the hub's are, because a test may write contacts there
    /// and the sweep takes them (<see cref="StoreWriteAllowlist.HoldsTestContacts"/>). Their mail is judged like any other store's.
    /// </param>
    public static TripwireVerdict Evaluate(
        IReadOnlyDictionary<string, IReadOnlyDictionary<string, FolderCensus>> before,
        IReadOnlyDictionary<string, IReadOnlyDictionary<string, FolderCensus>> after,
        string hubStoreDisplayName,
        IEnumerable<string>? lazyHierarchyStores = null,
        IEnumerable<ConfirmedRemoval>? confirmedRemovals = null,
        IEnumerable<string>? testContactStores = null)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        ConfirmedRemovalIndex confirmed = new(confirmedRemovals);

        // MEASURED on this profile: a delegate/shared store's folder HIERARCHY is synced
        // lazily - the same mailbox enumerated some 160 folders in one census and six fewer
        // minutes later, with a real 450-item subfolder simply absent from the second walk (and
        // present again afterwards). A folder appearing or disappearing there is therefore
        // evidence about the hierarchy cache, not about deletion. Item loss inside a folder
        // seen in BOTH censuses stays a hard failure everywhere - that is the shape mass
        // deletion actually has.
        HashSet<string> lazyStores = new(lazyHierarchyStores ?? [], StringComparer.OrdinalIgnoreCase);
        HashSet<string> contactStores = new(testContactStores ?? [], StringComparer.OrdinalIgnoreCase);

        List<TripwireFailure> failures = new();
        List<string> notes = new();
        int taggedDepartures = 0;
        bool sawDepartures = false;

        foreach (KeyValuePair<string, IReadOnlyDictionary<string, FolderCensus>> store in before)
        {
            bool isHub = string.Equals(store.Key, hubStoreDisplayName, StringComparison.OrdinalIgnoreCase);
            bool lazyHierarchy = lazyStores.Contains(store.Key);
            bool testContacts = contactStores.Contains(store.Key);
            bool Exempt(string folderKey, FolderCensus census) =>
                isHub || IsVolatile(folderKey) || (testContacts && census.Kind != CensusFolderKind.Mail);

            if (!after.TryGetValue(store.Key, out IReadOnlyDictionary<string, FolderCensus>? now))
            {
                // A store present at the start and gone at the end is never benign.
                failures.Add(new TripwireFailure(
                    "store-missing|" + store.Key,
                    "  store '" + store.Key + "' could not be re-counted after the run (store missing)."));
                continue;
            }

            // Everything that ARRIVED anywhere in this store, keyed so a departure can be
            // matched against it. Built from arrivals only - an item that was already
            // sitting in Deleted Items must never be mistaken for the one that just left
            // the Inbox.
            RelocationIndex relocations = isHub ? RelocationIndex.Empty : RelocationIndex.Build(store.Value, now);

            foreach (KeyValuePair<string, FolderCensus> folder in store.Value)
            {
                if (!now.TryGetValue(folder.Key, out FolderCensus? current))
                {
                    if (lazyHierarchy || Exempt(folder.Key, folder.Value))
                    {
                        notes.Add("  folder not enumerated after the run: store '" + store.Key + "' folder '"
                            + Display(folder.Key) + "'.");
                    }
                    else
                    {
                        failures.Add(new TripwireFailure(
                            "folder-removed|" + store.Key + "|" + folder.Key,
                            "  FOLDER REMOVED: store '" + store.Key + "' folder '" + Display(folder.Key)
                            + "' existed before the run and is gone (" + Count(folder.Value.Count) + " before)."));
                    }

                    continue;
                }

                bool exempt = Exempt(folder.Key, folder.Value);
                if (folder.Value.Kind != CensusFolderKind.Mail)
                {
                    EvaluateContactsOrCalendar(
                        store.Key, folder.Key, folder.Value, current, exempt, isHub,
                        failures, notes, ref taggedDepartures, ref sawDepartures);
                }
                else if (folder.Value.HasIdentities && current.HasIdentities)
                {
                    EvaluateByIdentity(
                        store.Key, folder.Key, folder.Value, current, exempt, relocations, confirmed,
                        failures, notes, ref taggedDepartures, ref sawDepartures);
                }
                else
                {
                    EvaluateByCount(store.Key, folder.Key, folder.Value, current, exempt, isHub, failures, notes);
                }
            }

            foreach (KeyValuePair<string, FolderCensus> folder in now)
            {
                if (store.Value.ContainsKey(folder.Key))
                {
                    continue;
                }

                if (lazyHierarchy || Exempt(folder.Key, folder.Value))
                {
                    notes.Add("  folder newly enumerated: store '" + store.Key + "' folder '"
                        + Display(folder.Key) + "'.");
                }
                else
                {
                    failures.Add(new TripwireFailure(
                        "folder-added|" + store.Key + "|" + folder.Key,
                        "  FOLDER ADDED: store '" + store.Key + "' folder '" + Display(folder.Key)
                        + "' did not exist before the run (" + Count(folder.Value.Count) + " items)."));
                }
            }
        }

        foreach (string storeName in after.Keys)
        {
            if (!before.ContainsKey(storeName))
            {
                failures.Add(new TripwireFailure(
                    "store-appeared|" + storeName,
                    "  store '" + storeName + "' appeared during the run and was never baselined."));
            }
        }

        return new TripwireVerdict(failures, notes, Attribute(failures, taggedDepartures, sawDepartures));
    }

    /// <summary>
    /// The count rule, for folders the identity budget did not reach: a DECREASE outside the
    /// hub fails, an increase is noted. It cannot see a departure masked by an arrival, which
    /// is exactly why the identity path exists and why this one says so when it fires.
    /// <para>
    /// <b>It no longer guesses why the folder was counted.</b> The text said
    /// <c>(folder above the identity budget)</c> whatever the cause, which is wrong whenever the
    /// cause was the identity clock, an unusable table, or a repeat pass with no baseline reading
    /// to match - and it said nothing at all about the case that matters most, where the baseline
    /// DID identify the folder and this pass could not. <see cref="CensusReadingStrength"/> holds
    /// that decision; this method only asks it.
    /// </para>
    /// </summary>
    private static void EvaluateByCount(
        string store, string folderKey, FolderCensus was, FolderCensus now, bool exempt, bool isHub,
        List<TripwireFailure> failures, List<string> notes)
    {
        int delta = now.Count - was.Count;
        bool degraded = CensusReadingStrength.Degraded(was, now);
        if (delta == 0)
        {
            // A degraded pair whose count did not move is the quietest way this guard gets weaker:
            // the baseline could have told a filing from a deletion here and this pass cannot, so
            // a departure masked by an arrival is now invisible in this folder. Noted, never
            // failed - nothing was observed to leave.
            if (degraded && !exempt)
            {
                notes.Add("  weaker reading: store '" + store + "' folder '" + Display(folderKey)
                    + "' was identified at the baseline and only counted after the run ("
                    + CensusReadingStrength.Describe(now.CountReason)
                    + "), so an item removed while another arrived would not be seen here.");
            }

            return;
        }

        if (delta < 0 && !exempt)
        {
            failures.Add(new TripwireFailure(
                "items-lost|" + store + "|" + folderKey,
                "  ITEMS LOST: store '" + store + "' folder '" + Display(folderKey) + "' "
                + Count(was.Count) + " -> " + Count(now.Count) + " (" + Count(delta)
                + "); counted only, so WHICH items left is not known."
                + CensusReadingStrength.Explain(was, now)));
        }
        else if (!isHub)
        {
            notes.Add("  churn: store '" + store + "' folder '" + Display(folderKey) + "' "
                + Count(was.Count) + " -> " + Count(now.Count)
                + " (" + (delta > 0 ? "+" : string.Empty) + Count(delta) + ")."
                + (degraded ? CensusReadingStrength.Explain(was, now) : string.Empty));
        }
    }

    /// <summary>
    /// The identity rule: every item that was here at the baseline must still be here, OR be
    /// somewhere else in the same store. Anything else is a removal and fails, whether or not
    /// the folder's COUNT moved - a run that deletes one item while one arrives leaves the
    /// count untouched and is invisible to the count rule.
    /// </summary>
    private static void EvaluateByIdentity(
        string store, string folderKey, FolderCensus was, FolderCensus now, bool exempt,
        RelocationIndex relocations, ConfirmedRemovalIndex confirmed, List<TripwireFailure> failures, List<string> notes,
        ref int taggedDepartures, ref bool sawDepartures)
    {
        HashSet<string> present = new(now.Items!.Select(i => i.Id), StringComparer.Ordinal);
        List<CensusItem> departed = was.Items!.Where(i => !present.Contains(i.Id)).ToList();
        int arrived = now.Count - (was.Count - departed.Count);

        if (arrived > 0 && !exempt)
        {
            notes.Add("  churn: store '" + store + "' folder '" + Display(folderKey) + "' gained "
                + Count(arrived) + " item(s) (" + Count(was.Count) + " -> " + Count(now.Count) + ").");
        }

        if (departed.Count == 0 || exempt)
        {
            return;
        }

        sawDepartures = true;
        List<string> filed = new();
        List<string> removed = new();
        List<string> confirmedHere = new();
        foreach (CensusItem item in departed)
        {
            // The one removal the maintainer confirmed by EntryID (Q138), and only when the census saw the
            // tag on it: it neither fails nor counts as the suite's tagged departure.
            if (confirmed.TryConsume(store, item))
            {
                confirmedHere.Add("[" + item.Id + "]");
                continue;
            }

            if (item.Tagged)
            {
                taggedDepartures++;
            }

            if (relocations.TryConsume(item, out string? destination) && !IsVolatile(destination!))
            {
                filed.Add(Display(destination!));
                continue;
            }

            removed.Add(DescribeDeparture(item, destination));
        }

        if (filed.Count > 0)
        {
            notes.Add("  filed (not loss): store '" + store + "' folder '" + Display(folderKey) + "' "
                + Count(filed.Count) + " item(s) moved to " + string.Join(", ", filed.Distinct(StringComparer.Ordinal))
                + " in the same store.");
        }

        if (confirmedHere.Count > 0)
        {
            notes.Add("  removed as confirmed (not loss): store '" + store + "' folder '" + Display(folderKey) + "' "
                + Count(confirmedHere.Count) + " TEST-TAGGED item(s) the maintainer confirmed by EntryID for removal, "
                + "and nothing else: " + string.Join("; ", confirmedHere) + ".");
        }

        if (removed.Count == 0)
        {
            return;
        }

        string listed = string.Join("; ", removed.Take(MaxReportedDepartures));
        string rest = removed.Count > MaxReportedDepartures
            ? " and " + Count(removed.Count - MaxReportedDepartures) + " more"
            : string.Empty;
        failures.Add(new TripwireFailure(
            "items-removed|" + store + "|" + folderKey,
            "  ITEMS REMOVED: store '" + store + "' folder '" + Display(folderKey) + "' lost "
            + Count(removed.Count) + " item(s) (" + Count(was.Count) + " -> " + Count(now.Count)
            + ", " + Count(arrived) + " arriving): " + listed + rest + "."));
    }

    /// <summary>
    /// The rule for contacts and calendars: nothing may be gone, and no contact may be changed. A contact
    /// that moved to another folder counts as gone. How many is said, never which.
    /// </summary>
    private static void EvaluateContactsOrCalendar(
        string store, string folderKey, FolderCensus was, FolderCensus now, bool exempt, bool isHub,
        List<TripwireFailure> failures, List<string> notes, ref int taggedDepartures, ref bool sawDepartures)
    {
        string where = "store '" + store + "' folder '" + Display(folderKey) + "'";
        if (exempt)
        {
            if (!isHub && was.Count != now.Count)
            {
                notes.Add("  churn: " + where + " " + Count(was.Count) + " -> " + Count(now.Count) + ".");
            }

            return;
        }

        bool contacts = was.Kind == CensusFolderKind.Contacts;
        if (!was.HasIdentities || !now.HasIdentities)
        {
            failures.Add(new TripwireFailure(
                "not-proven|" + store + "|" + folderKey,
                "  NOT PROVEN: " + where + " could not be listed before and after the run, so nothing says its "
                + (contacts ? "contacts" : "appointments") + " are untouched."));
            return;
        }

        Dictionary<string, CensusItem> present = new(StringComparer.Ordinal);
        foreach (CensusItem item in now.Items!)
        {
            present[item.Id] = item;
        }

        int gone = 0;
        int changed = 0;
        int taggedTouched = 0;
        foreach (CensusItem item in was.Items!)
        {
            bool stays = present.TryGetValue(item.Id, out CensusItem current);
            if (stays && (!contacts || string.Equals(item.State, current.State, StringComparison.Ordinal)))
            {
                continue;
            }

            gone += stays ? 0 : 1;
            changed += stays ? 1 : 0;
            taggedTouched += item.Tagged ? 1 : 0;
        }

        int arrived = now.Count - (was.Count - gone);
        if (arrived > 0)
        {
            notes.Add("  churn: " + where + " gained " + Count(arrived) + (contacts ? " contact(s) (" : " appointment(s) (")
                + Count(was.Count) + " -> " + Count(now.Count) + ").");
        }

        taggedDepartures += taggedTouched;
        sawDepartures |= gone + changed > 0;
        if (gone > 0)
        {
            failures.Add(new TripwireFailure(
                (contacts ? "contacts-removed|" : "appointments-removed|") + store + "|" + folderKey,
                "  " + (contacts ? "CONTACTS REMOVED: " : "APPOINTMENTS REMOVED: ") + where + " lost " + Count(gone)
                + " (" + Count(was.Count) + " -> " + Count(now.Count) + ", " + Count(arrived) + " arriving)."));
        }

        if (changed > 0)
        {
            failures.Add(new TripwireFailure(
                "contacts-changed|" + store + "|" + folderKey,
                "  CONTACTS CHANGED: " + where + ": " + Count(changed) + " of " + Count(was.Count)
                + " changed during the run, by their last change or size. A server or a program that keeps contacts in step "
                + "changes them by itself too, and that fails an honest run the same way."));
        }
    }

    /// <summary>
    /// One departed item, in terms nobody's mailbox leaks through: its baseline EntryID, its
    /// move-stable fingerprint (a received instant and a size, never a subject or a body),
    /// and where it ended up if the census could find it.
    /// </summary>
    private static string DescribeDeparture(CensusItem item, string? volatileDestination)
    {
        string where = volatileDestination == null
            ? "not found in any folder this census identified"
            : "now in '" + Display(volatileDestination) + "'";
        string tag = item.Tagged ? ", TEST-TAGGED" : string.Empty;
        return "[" + item.Id + (item.Fingerprint == null ? string.Empty : " " + item.Fingerprint) + "] " + where + tag;
    }

    /// <summary>
    /// Who did it, said only as far as the evidence goes. A tagged item leaving a store the
    /// suite may not write to is the suite and nothing else. Everything else is undecidable
    /// from a before/after census, and saying so plainly is the point: the maintainer
    /// deleting his own mail during a 27-minute run produces the same reading as a runaway
    /// test doing it, so the guard fails either way and hands over what it saw.
    /// </summary>
    private static string? Attribute(IReadOnlyList<TripwireFailure> failures, int taggedDepartures, bool sawDepartures)
    {
        if (failures.Count == 0)
        {
            return null;
        }

        if (taggedDepartures > 0)
        {
            return "ATTRIBUTION: THE SUITE. " + Count(taggedDepartures) + " departed or changed item(s) carried "
                + LiveOutlookTestMailer.SubjectTag + " in a mailbox the suite may not write to. "
                + "This is a real incident, not background activity - stop and investigate.";
        }

        return "ATTRIBUTION: undecidable. No departed or changed item carried " + LiveOutlookTestMailer.SubjectTag
            + ", and the write allowlist confines the suite to the hub store"
            + (sawDepartures ? ", so this reads the same as a person using the mailbox during the run" : string.Empty)
            + " - a before/after census cannot name the actor, so it fails and shows its working. "
            + "Check the EntryIDs and destinations above before dismissing it.";
    }

    private static string Count(int value)
    {
        return value.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// The confirmed removals a verdict may accept, each at most once: a departure matches one only when its
    /// store and EntryID are the removal's and the census found the item tagged.
    /// </summary>
    private sealed class ConfirmedRemovalIndex
    {
        private readonly List<ConfirmedRemoval> _open;

        internal ConfirmedRemovalIndex(IEnumerable<ConfirmedRemoval>? removals)
        {
            _open = (removals ?? Enumerable.Empty<ConfirmedRemoval>()).Where(r => r != null).ToList();
        }

        /// <summary>True, consuming the removal, when <paramref name="item"/> left <paramref name="store"/> as one.</summary>
        internal bool TryConsume(string store, CensusItem item)
        {
            if (!item.Tagged || string.IsNullOrEmpty(item.Id))
            {
                return false;
            }

            int at = _open.FindIndex(r =>
                string.Equals(r.Store, store, StringComparison.OrdinalIgnoreCase)
                && string.Equals(r.EntryId?.Trim(), item.Id.Trim(), StringComparison.OrdinalIgnoreCase));
            if (at < 0)
            {
                return false;
            }

            _open.RemoveAt(at);
            return true;
        }
    }

    /// <summary>
    /// Where an item that left one folder could have gone: everything that ARRIVED elsewhere
    /// in the same store, matched by the move-stable fingerprint first and by EntryID second.
    /// <para>
    /// Built from arrivals rather than from the whole after-census, so an item that was
    /// already sitting in Deleted Items cannot be mistaken for the one that just left the
    /// Inbox; and each arrival is CONSUMED by at most one departure, so two deletions cannot
    /// both be explained away by one unrelated move.
    /// </para>
    /// </summary>
    private sealed class RelocationIndex
    {
        private readonly Dictionary<string, List<string>> _byFingerprint = new(StringComparer.Ordinal);
        private readonly Dictionary<string, List<string>> _byId = new(StringComparer.Ordinal);

        /// <summary>An index that explains nothing - used for the hub, which this guard exempts.</summary>
        public static RelocationIndex Empty { get; } = new RelocationIndex();

        /// <summary>Indexes every item present after the run that was not in the same folder before it.</summary>
        public static RelocationIndex Build(
            IReadOnlyDictionary<string, FolderCensus> before,
            IReadOnlyDictionary<string, FolderCensus> after)
        {
            RelocationIndex index = new();
            foreach (KeyValuePair<string, FolderCensus> folder in after)
            {
                if (folder.Value.Items == null)
                {
                    continue;
                }

                HashSet<string> baseline = before.TryGetValue(folder.Key, out FolderCensus? was) && was.Items != null
                    ? new HashSet<string>(was.Items.Select(i => i.Id), StringComparer.Ordinal)
                    : new HashSet<string>(StringComparer.Ordinal);

                foreach (CensusItem item in folder.Value.Items)
                {
                    if (baseline.Contains(item.Id))
                    {
                        continue;
                    }

                    Add(index._byId, item.Id, folder.Key);
                    if (item.Fingerprint != null)
                    {
                        Add(index._byFingerprint, item.Fingerprint, folder.Key);
                    }
                }
            }

            return index;
        }

        /// <summary>
        /// Claims one arrival for <paramref name="departed"/> and returns the folder it landed
        /// in, or false when nothing in this store can account for it.
        /// </summary>
        public bool TryConsume(CensusItem departed, out string? folderKey)
        {
            if (departed.Fingerprint != null && Take(_byFingerprint, departed.Fingerprint, out folderKey))
            {
                return true;
            }

            // Second chance: some stores DO keep an EntryID across a move. Cheap to check,
            // and its unreliability is what makes the fingerprint necessary rather than optional.
            return Take(_byId, departed.Id, out folderKey);
        }

        private static void Add(Dictionary<string, List<string>> index, string key, string folderKey)
        {
            if (!index.TryGetValue(key, out List<string>? folders))
            {
                folders = new List<string>();
                index[key] = folders;
            }

            folders.Add(folderKey);
        }

        private static bool Take(Dictionary<string, List<string>> index, string key, out string? folderKey)
        {
            folderKey = null;
            if (!index.TryGetValue(key, out List<string>? folders) || folders.Count == 0)
            {
                return false;
            }

            folderKey = folders[0];
            folders.RemoveAt(0);
            return true;
        }
    }
}
