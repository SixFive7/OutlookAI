// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One item as the count sees it, without content: its <see cref="Id"/>, a <see cref="Fingerprint"/> made of metadata that stays
/// the same when it moves, and whether its subject carries the test tag. The subject is read in this process to answer that, and is
/// never kept, logged or printed.
/// </summary>
public readonly struct CensusItem
{
    /// <summary>Builds one census entry.</summary>
    /// <param name="id">The item's EntryID when it was counted. Opaque, and unique within a folder.</param>
    /// <param name="fingerprint">
    /// A key that stays the same when the item moves to another folder, or null when none could be read. Outlook gives a moved item
    /// a new EntryID, so only something taken from the message itself recognises it where it went.
    /// </param>
    /// <param name="tagged">True when the subject carried <see cref="LiveOutlookTestMailer.SubjectTag"/>.</param>
    /// <param name="state">A contact's last change and size, which differ once it changes; null for everything else.</param>
    public CensusItem(string id, string? fingerprint, bool tagged, string? state = null)
    {
        Id = id;
        Fingerprint = fingerprint;
        Tagged = tagged;
        State = state;
    }

    /// <summary>The item's EntryID when it was counted. Opaque; safe to print.</summary>
    public string Id { get; }

    /// <summary>The key that stays the same when the item moves, or null when none could be read.</summary>
    public string? Fingerprint { get; }

    /// <summary>True when a live test made this item.</summary>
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
/// What one folder held: how many items, and which ones when there was time to list them. A count alone cannot tell a deletion
/// from a move, and cannot see one item go while another arrives. The list shows both. It is optional, because listing a real
/// profile's Archive and Deleted Items would take longer than the run.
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

    /// <summary>How many items the folder held. Equals <c>Items.Count</c> when they were listed.</summary>
    public int Count { get; }

    /// <summary>The items, or null when there was only time to count them.</summary>
    public IReadOnlyList<CensusItem>? Items { get; }

    /// <summary>
    /// Why this folder was counted and not listed, or <see cref="CensusCountReason.Walked"/> when it was listed. It is
    /// recorded, because there are several causes and the message of a failure has to name the right one
    /// (<see cref="CensusReadingStrength"/>).
    /// </summary>
    public CensusCountReason CountReason { get; }

    /// <summary>True when this folder can be compared item by item, and not by its count alone.</summary>
    public bool HasIdentities => Items != null;

    /// <summary>A folder measured by <c>Folder.Items.Count</c> alone, with the reason why it was not listed.</summary>
    /// <param name="count">What the folder held.</param>
    /// <param name="reason">
    /// Why it was not listed. <see cref="CensusCountReason.Walked"/> is refused: it contradicts itself here, and the cause would go
    /// unrecorded.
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

    /// <summary>A folder listed item by item. Its count is the length of the list, so the two cannot differ.</summary>
    public static FolderCensus WithItems(IReadOnlyList<CensusItem> items, CensusFolderKind kind = CensusFolderKind.Mail)
    {
        ArgumentNullException.ThrowIfNull(items);
        return new FolderCensus(items.Count, items, CensusCountReason.Walked, kind);
    }
}

/// <summary>
/// One failure: a key that says what failed, and a message for a person.
/// <para>
/// A suspected loss is confirmed by a second count that finds the same failure again, and that compares the keys: the kind of
/// failure, the store and the folder. The message has the counts as well, and those change whenever a mail arrives. Comparing
/// messages would let one arriving mail dismiss a real deletion as a misreading.
/// </para>
/// </summary>
public readonly struct TripwireFailure
{
    /// <summary>Builds one failure.</summary>
    /// <param name="key">What failed: kind, store and folder. Never a count.</param>
    /// <param name="message">The line to report, with the counts.</param>
    public TripwireFailure(string key, string message)
    {
        Key = key;
        Message = message;
    }

    /// <summary>What failed, in words that do not change between two counts seconds apart.</summary>
    public string Key { get; }

    /// <summary>The line a person reads.</summary>
    public string Message { get; }
}

/// <summary>The verdict of one comparison of before and after. A failure fails the run; a note only informs.</summary>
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

    /// <summary>Losses: items or folders that left a mailbox the tests may not write to.</summary>
    public IReadOnlyList<string> Failures { get; }

    /// <summary>The same failures with their keys, for the count that confirms them.</summary>
    public IReadOnlyList<TripwireFailure> FailureRecords { get; }

    /// <summary>
    /// Harmless changes: mail that arrived elsewhere during the run, mail filed in another folder, changes in the hub.
    /// </summary>
    public IReadOnlyList<string> Notes { get; }

    /// <summary>
    /// What the evidence says about who did it, or null when nothing failed. It names the suite only when an item that went
    /// carried the test tag. Otherwise it says that two counts cannot tell.
    /// </summary>
    public string? Attribution { get; }

    /// <summary>True when the run must fail.</summary>
    public bool Failed => Failures.Count > 0;

    /// <summary>One message of several lines that names every store, folder and item, and ends with who did it.</summary>
    public string Describe()
    {
        string body = "STORE COUNT TRIPWIRE: the live tier changed mailboxes it may not touch."
            + Environment.NewLine + string.Join(Environment.NewLine, Failures);
        return Attribution == null ? body : body + Environment.NewLine + Attribution;
    }
}

/// <summary>
/// What the count can conclude from the stores it watches, worked out before it reads a folder.
/// <para>
/// There are three groups:
/// <list type="bullet">
/// <item><b>bystanders</b>: declared watched and never written to. Every loss in one is evidence of a fault, because no test may
/// cause one.</item>
/// <item><b>writable</b>: watched, not the hub, and the write allowlist allows some kind of write there. They are judged too, but a
/// failure there can be a test's own doing.</item>
/// <item><b>policed</b>: watched, not the hub, and refused every kind of write, declared or not. These are the stores the guard can
/// speak about.</item>
/// </list>
/// </para>
/// <para>
/// <b>Without a policed store the live tests are refused.</b> The count would then visit every folder and report
/// <c>0 failure(s)</c>, which reads as proof although it could not have said anything else.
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

    /// <summary>The test mailbox, which the count leaves out. The refusals name it.</summary>
    public string Hub { get; }

    /// <summary>The declared bystanders, in the order declared.</summary>
    public IReadOnlyList<string> Bystanders { get; }

    /// <summary>Watched stores, without the hub, that the allowlist refuses every write: what a failure can be about.</summary>
    public IReadOnlyList<string> Policed { get; }

    /// <summary>Watched stores, without the hub, that the allowlist allows some kind of write in.</summary>
    public IReadOnlyList<string> Writable { get; }

    /// <summary>Declarations that the other settings contradict. Anything in this list refuses the run.</summary>
    public IReadOnlyList<string> Violations { get; }

    /// <summary>True when no declared bystander may be written to, and every one of them is watched.</summary>
    public bool Sound => Violations.Count == 0;

    /// <summary>
    /// True when the count could not fail on any store, whatever happened: of the stores it watches, none is both another than
    /// the hub and closed to writes. The run is refused then.
    /// </summary>
    public bool ProvesNothing => Policed.Count == 0;

    /// <summary>
    /// True when the live tests may run: every declaration holds, and the count has at least one store it could fail on. That
    /// is exactly when <see cref="Refusal"/> gives null.
    /// </summary>
    public bool Usable => Sound && !ProvesNothing;

    /// <summary>The one line at the top of a live run.</summary>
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
    /// The text of the refusal, or null when the settings hold together. It gives every reason at once, because a machine that
    /// is being set up often has both faults, and finding the second one costs another live run.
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

    /// <summary>The phrase to search a run's log for. The documents quote it.</summary>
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
    /// The refusal of a count that cannot fail. It is written for somebody who is setting up a machine: which stores were
    /// looked at, why none of them counts, and which settings repair it.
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
/// Checks, before any call to Outlook, that the stores the count watches and the stores the allowlist lets tests write to agree
/// with the declared bystanders.
/// <para>
/// Each of the three is worked out on its own: <see cref="LiveStoreCountTripwire.WatchedStores"/> from the settings' lists of
/// stores, <see cref="StoreWriteAllowlist"/> from what the settings grant and refuse, and the declaration from
/// <c>bystanderStoreDisplayNames</c>. So comparing them finds, among other things, a hub that is named as its own bystander
/// (<see cref="StoreWriteAllowlist.IsAllowed"/> looks at the hub before the bystanders), a bystander that the count does not
/// visit, and a later change that lets the identity stores' permission win from the declaration.
/// </para>
/// <para>
/// Settings from which the count could conclude nothing are refused too; see <see cref="TripwireWatchReport"/>. It needs no
/// Outlook, so T1 tests every branch, and <see cref="Require"/> throws, which leaves its caller nothing to decide.
/// </para>
/// </summary>
public static class TripwireWatchSoundness
{
    /// <summary>Sorts the watched stores by what the allowlist and the declaration say of them.</summary>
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
            // The hub is left out only where tests may write in it. On a read-only machine (LiveWriteAccess.RefusesEveryWrite)
            // nothing may be written anywhere, so the hub is then a store the count can fail on like any other. That lets a machine
            // run whose only mailbox is also its hub.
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
                // A check of its own: on a read-only machine the allowlist permits nothing in any store, so the line above does not
                // catch a hub that is named as its own bystander.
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
    /// Refuses the live tests when the settings contradict each other, or when they leave the count no store it could fail on.
    /// Otherwise gives the report.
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
/// The comparison behind the count tripwire: outside the hub a live run may add no folder and remove nothing.
/// <para>
/// Two counts of a mailbox cannot say who did something: Outlook records that an item is gone, never who removed it. So every
/// removal that cannot be explained fails the run, and the message helps to check it: which items went, where to, and whether
/// one of them was a test's own.
/// </para>
/// <para>
/// Real mail arrives and a person works during a live run, so the rules leave room for that:
/// <list type="bullet">
/// <item>items that <b>arrive</b> outside the hub are normal, and noted;</item>
/// <item>an item that left one folder and is now in <b>another ordinary folder</b> of the same store was filed, and is noted. Only
/// a list of the items can show that, a count cannot;</item>
/// <item>every other item that <b>left</b> fails the run, also when another one arrived and the count stayed the same;</item>
/// <item>a folder <b>added or removed</b> outside the hub fails the run: tests make and remove folders only where the clean-up
/// looks;</item>
/// <item>a <b>contact</b> outside the hub that is gone or changed fails the run, and so does an <b>appointment</b> that is gone;
/// ones that arrive are noted. The message says how many, never which;</item>
/// <item>a store besides the hub in which a test may write contacts is left out for its contacts folders and calendars, which the
/// clean-up checks there, and for nothing else;</item>
/// <item>the hub is left out: what tests do there carries the tag, and the clean-up and the checks on moved and archived mail
/// cover it.</item>
/// </list>
/// </para>
/// </summary>
public static class StoreCountTripwire
{
    /// <summary>
    /// Marks a folder that Outlook empties by itself: Deleted Items ages out, junk mail expires, and sync-issue reports come
    /// and go. Fewer items there prove nothing, so that is noted and does not fail. An item that left an ordinary folder and is
    /// now in one of these was deleted or junked, and that does fail.
    /// </summary>
    public const string VolatilePrefix = "~";

    /// <summary>
    /// How many items that went one failure names before it counts the rest: enough to recognise them, few enough that a mass
    /// deletion does not bury its own headline.
    /// </summary>
    public const int MaxReportedDepartures = 5;

    /// <summary>True when the key names a folder that Outlook empties by itself.</summary>
    public static bool IsVolatile(string folderKey)
    {
        return folderKey != null && folderKey.StartsWith(VolatilePrefix, StringComparison.Ordinal);
    }

    private static string Display(string folderKey)
    {
        return IsVolatile(folderKey) ? folderKey[VolatilePrefix.Length..] + " (self-pruning)" : folderKey;
    }

    /// <summary>Compares two counts, by store and folder.</summary>
    /// <param name="before">The count before the run.</param>
    /// <param name="after">The count after the run.</param>
    /// <param name="hubStoreDisplayName">The hub, which is left out, or the empty string.</param>
    /// <param name="lazyHierarchyStores">Stores whose folder list Outlook fills in bit by bit (shared mailboxes).</param>
    /// <param name="confirmedRemovals">
    /// Test items of an earlier run that this run removed on purpose, by EntryID (<see cref="ConfirmedRemovals"/>). That one is
    /// gone is noted and does not fail: once, from the store named with it, from a folder whose items were listed, and only
    /// when the count found the test tag on it. Fewer items in a folder that was only counted fail all the same. Null or empty
    /// for none.
    /// </param>
    /// <param name="testContactStores">
    /// Stores besides the hub whose contacts and calendars are left out like the hub's, because a test may write contacts there
    /// and the clean-up removes them (<see cref="StoreWriteAllowlist.HoldsTestContacts"/>). Their mail is judged like any other
    /// store's.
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

        // Outlook fills in the folder list of a shared mailbox bit by bit. Measured: one count found some 160 folders, and minutes
        // later six fewer, one of them with 450 items, which were all there again afterwards. So a folder that comes or goes there
        // says something about Outlook's copy of the list, and nothing about a deletion. An item gone from a folder that both
        // counts saw still fails, in every store: that is what a mass deletion looks like.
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
                // A store that is there before the run and gone after it is never harmless.
                failures.Add(new TripwireFailure(
                    "store-missing|" + store.Key,
                    "  store '" + store.Key + "' could not be re-counted after the run (store missing)."));
                continue;
            }

            // Everything that arrived anywhere in this store, to match what left against. Only arrivals: an item that was in
            // Deleted Items before the run must not be taken for the one that just left the Inbox.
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
    /// The rule for a folder that was not listed: fewer items outside the hub fails, more is noted. It cannot see an item go
    /// while another arrives, and its message says that it only counted. <see cref="CensusReadingStrength"/> words why.
    /// </summary>
    private static void EvaluateByCount(
        string store, string folderKey, FolderCensus was, FolderCensus now, bool exempt, bool isHub,
        List<TripwireFailure> failures, List<string> notes)
    {
        int delta = now.Count - was.Count;
        bool degraded = CensusReadingStrength.Degraded(was, now);
        if (delta == 0)
        {
            // Listed before the run and only counted after it, with the same count: an item that went while another arrived is
            // invisible here. That is noted and does not fail, because nothing was seen to leave.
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
    /// The rule for a folder whose items were listed: every item that was here before the run is still here, or somewhere else
    /// in the same store. Anything else is a removal and fails, also when the count stayed the same because another item
    /// arrived.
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
            // Removed on purpose, and with the test tag on it: it does not fail, and does not count as a test's doing.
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
    /// The rule for contacts and calendars: nothing may be gone, and no contact may be changed. A contact that moved to another
    /// folder counts as gone. The message says how many, never which.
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
    /// One item that went, with nothing of its content: its EntryID before the run, its fingerprint (when it was received and
    /// its size, never a subject or a text), and where it is now if the count found it.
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
    /// Who did it, as far as the evidence goes. An item with the test tag that left a store tests may not write to is a test's
    /// doing. Anything else cannot be decided: a person who deletes their own mail during the run gives the same reading as a
    /// test gone wrong. So it fails either way and shows what it saw.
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
    /// The removals on purpose, each of which explains one departure: the store and the EntryID have to be the same, and the
    /// count has to have found the test tag on the item.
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
    /// Where an item that left a folder can have gone: everything that arrived elsewhere in the same store, matched by
    /// fingerprint and then by EntryID. Only arrivals count, so an item that was in Deleted Items before the run is not taken
    /// for the one that just left the Inbox. Each arrival explains one departure at most, so one move cannot explain two
    /// deletions.
    /// </summary>
    private sealed class RelocationIndex
    {
        private readonly Dictionary<string, List<string>> _byFingerprint = new(StringComparer.Ordinal);
        private readonly Dictionary<string, List<string>> _byId = new(StringComparer.Ordinal);

        /// <summary>An index that explains nothing, for the hub, which this guard leaves out.</summary>
        public static RelocationIndex Empty { get; } = new RelocationIndex();

        /// <summary>Indexes every item that is there after the run and was not in the same folder before it.</summary>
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
        /// Takes one arrival for <paramref name="departed"/> and gives the folder it is in, or false when nothing in this store
        /// explains the departure.
        /// </summary>
        public bool TryConsume(CensusItem departed, out string? folderKey)
        {
            if (departed.Fingerprint != null && Take(_byFingerprint, departed.Fingerprint, out folderKey))
            {
                return true;
            }

            // Some stores keep an EntryID when an item moves, so this can still find it.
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
