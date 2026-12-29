using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One item a live run recorded by its EntryID: the store it is in, every marker it was recorded with, and the helper
/// that recorded it first. Held in memory and written nowhere: no EntryID and no subject goes into a log (S4).
/// </summary>
/// <param name="Store">The store's display name, as the settings spell it.</param>
/// <param name="EntryId">The EntryID it was recorded under.</param>
/// <param name="Markers">The markers it was recorded with; the purge takes it only when its subject carries one of them.</param>
/// <param name="Via">The helper that recorded it first.</param>
public sealed record LedgerEntry(string Store, string EntryId, IReadOnlyList<string> Markers, string Via);

/// <summary>
/// THE ARTIFACT LEDGER (stream K2, question 9 (a), decided by the coordinator on 2026-12-16): every item a live test
/// made, changed, read or deleted by its EntryID, with the store and the marker it gave - so that the sweep can look each
/// one up by that EntryID after it has swept the folders' tables, and remove what they no longer list.
/// <para>
/// <b>Why the tables are not enough.</b> After Outlook crashed in the agent's pattern on 2026-12-16 the run's source mail
/// opened by its EntryID while no folder's table listed it, in three of three short legs; the census and the sweep both
/// read tables, so the sweep reported zero with a tagged item in the store, and only a new Outlook listed it again
/// (runbook 4.15). The ledger is what knows the item exists when no table does.
/// </para>
/// <para>
/// <b>What it cannot know.</b> An item nobody had an EntryID for - a self-send's copies, a draft whose create call died
/// with Outlook - is in no ledger; after a crash only the sweep in a new Outlook covers it
/// (<see cref="LiveArtifactSweep.AtCollectionEnd"/>). And on an Exchange store a move gives an item a new EntryID, so an
/// id that no longer opens is not proof the item is gone (<see cref="LedgerSweepTally"/> says so in its line).
/// </para>
/// Thread-safe; an entry is recorded once per EntryID, its markers merged.
/// </summary>
public sealed class ArtifactLedger
{
    /// <summary>The shortest marker that counts - the mailer's own floor for a delete filter (S3).</summary>
    public const int MinimumMarkerLength = 12;

    private readonly object _gate = new();
    private readonly Dictionary<string, int> _index = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<(string Store, string EntryId, List<string> Markers, string Via)> _entries = new();
    private int _skipped;

    /// <summary>How many EntryIDs are recorded.</summary>
    public int Count
    {
        get
        {
            lock (_gate)
            {
                return _entries.Count;
            }
        }
    }

    /// <summary>
    /// How many records were not taken: no store, no EntryID, or a marker shorter than <see cref="MinimumMarkerLength"/>.
    /// A blank EntryID is not counted - a helper hands one on whenever Outlook gave none back.
    /// </summary>
    public int Skipped
    {
        get
        {
            lock (_gate)
            {
                return _skipped;
            }
        }
    }

    /// <summary>
    /// Records <paramref name="entryId"/> in <paramref name="store"/> with <paramref name="marker"/>. An EntryID already
    /// recorded keeps its store and gains the marker. Never throws on what it is given: a choke point must not fail the
    /// test it serves, so a record it cannot take is counted in <see cref="Skipped"/> instead.
    /// </summary>
    public void Record(string? store, string? entryId, string? marker, string via)
    {
        if (string.IsNullOrWhiteSpace(entryId))
        {
            return;
        }

        lock (_gate)
        {
            if (string.IsNullOrWhiteSpace(store) || marker == null || marker.Trim().Length < MinimumMarkerLength)
            {
                _skipped++;
                return;
            }

            string id = entryId.Trim();
            string mark = marker.Trim();
            if (_index.TryGetValue(id, out int at))
            {
                if (!_entries[at].Markers.Contains(mark, StringComparer.Ordinal))
                {
                    _entries[at].Markers.Add(mark);
                }

                return;
            }

            _index[id] = _entries.Count;
            _entries.Add((store.Trim(), id, new List<string> { mark }, string.IsNullOrWhiteSpace(via) ? "unnamed" : via));
        }
    }

    /// <summary>Every entry, in the order first recorded.</summary>
    public IReadOnlyList<LedgerEntry> Snapshot()
    {
        lock (_gate)
        {
            return _entries.Select(e => new LedgerEntry(e.Store, e.EntryId, e.Markers.ToList(), e.Via)).ToList();
        }
    }

    /// <summary>The entries recorded in <paramref name="store"/> (its display name, any letter case), in the order first recorded.</summary>
    public IReadOnlyList<LedgerEntry> For(string store)
    {
        ArgumentNullException.ThrowIfNull(store);
        lock (_gate)
        {
            return _entries
                .Where(e => string.Equals(e.Store, store.Trim(), StringComparison.OrdinalIgnoreCase))
                .Select(e => new LedgerEntry(e.Store, e.EntryId, e.Markers.ToList(), e.Via))
                .ToList();
        }
    }
}

/// <summary>The one ledger of this test process, which every choke point records into.</summary>
public static class LiveArtifactLedger
{
    /// <summary>This process's ledger.</summary>
    public static ArtifactLedger Current { get; } = new();

    /// <summary>
    /// Records one item in <see cref="Current"/> - and notes the OUTLOOK.EXE that is running now
    /// (<see cref="LiveOutlookCrashWatch.Observe"/>), so that an Outlook a helper started is watched before it can end.
    /// </summary>
    public static void Record(string? store, string? entryId, string? marker, string via)
    {
        Current.Record(store, entryId, marker, via);
        LiveOutlookCrashWatch.Observe();
    }
}

/// <summary>Where an item the ledger looked up by its EntryID was.</summary>
public enum LedgerItemReading
{
    /// <summary>It did not open by the EntryID recorded.</summary>
    NotFound = 0,

    /// <summary>It opened, in its store's Deleted Items.</summary>
    InDeletedItems = 1,

    /// <summary>It opened, in any other folder - or one whose folder could not be read.</summary>
    Elsewhere = 2,
}

/// <summary>What the ledger's purge does with one item it looked up.</summary>
public enum LedgerAction
{
    /// <summary>Nothing: it did not open by its EntryID.</summary>
    NothingToDo = 0,

    /// <summary>Looked at and left alone: the store is one no test may delete from (<see cref="ArtifactSweepAction.CountOnly"/>).</summary>
    LookOnly = 1,

    /// <summary>Left alone: its subject does not carry the tag and a marker it was recorded with, both ordinally (S3).</summary>
    Refuse = 2,

    /// <summary>Deleted where it is: it is in Deleted Items already, so the delete takes it for good.</summary>
    Delete = 3,

    /// <summary>Moved to Deleted Items, opened again by the EntryID the move gave, judged again and deleted there.</summary>
    MoveThenDelete = 4,

    /// <summary>
    /// Left where it is and counted: it opened outside Deleted Items in a store the write allowlist grants deletes but no
    /// move - the identity tests' store - so it cannot be moved to Deleted Items and taken by the EntryID the move gives.
    /// A delete there would move it under an id nothing could follow, and the item would be called removed while it sat in
    /// Deleted Items; left, it still opens, and the sweep's refusal says so.
    /// </summary>
    LeaveForWantOfAMove = 5,
}

/// <summary>
/// The ledger purge's decision for one item, pure so that T1 pins every branch: an item is deleted only when it opened by
/// the EntryID a test recorded, in a store the sweep may delete from, AND its subject carries the live-tier tag AND one of
/// the markers it was recorded with - each matched ordinally, never as a pattern (AGENTS.md mailbox-safety rules 1 and 2).
/// </summary>
public static class LedgerPurgePlan
{
    /// <summary>The action for one item.</summary>
    /// <param name="reading">Where it opened, if it did.</param>
    /// <param name="subject">Its subject as Outlook read it.</param>
    /// <param name="markers">The markers it was recorded with.</param>
    /// <param name="mayDelete">Whether the sweep may delete from its store (<see cref="ArtifactSweepStep.MayDelete"/>).</param>
    /// <param name="mayMove">Whether the write allowlist grants moving it too (<see cref="MayMove"/>); a mail in the identity tests' store may not be moved.</param>
    public static LedgerAction Decide(LedgerItemReading reading, string? subject, IReadOnlyList<string> markers, bool mayDelete, bool mayMove = true)
    {
        ArgumentNullException.ThrowIfNull(markers);
        if (reading == LedgerItemReading.NotFound)
        {
            return LedgerAction.NothingToDo;
        }

        if (!mayDelete)
        {
            return LedgerAction.LookOnly;
        }

        if (!CarriesTagAndARecordedMarker(subject, markers))
        {
            return LedgerAction.Refuse;
        }

        if (reading == LedgerItemReading.InDeletedItems)
        {
            return LedgerAction.Delete;
        }

        return mayMove ? LedgerAction.MoveThenDelete : LedgerAction.LeaveForWantOfAMove;
    }

    /// <summary>
    /// Whether the write allowlist grants moving an item of <paramref name="messageClass"/> to its store's Deleted Items: any
    /// item where it grants moves, and a contact, a contact group or an appointment where it grants contacts.
    /// </summary>
    public static bool MayMove(StoreWriteAllowlist allowlist, string store, string? messageClass)
    {
        ArgumentNullException.ThrowIfNull(allowlist);
        return allowlist.IsAllowed(store, StoreWriteKind.Move)
            || (LiveOutlookTestMailer.IsContactOrAppointment(messageClass) && allowlist.IsAllowed(store, StoreWriteKind.Contact));
    }

    /// <summary>
    /// Whether <paramref name="subject"/> carries the live-tier tag (<see cref="LiveOutlookTestMailer.CarriesSubjectTag"/>)
    /// and one of <paramref name="markers"/> of at least <see cref="ArtifactLedger.MinimumMarkerLength"/> characters, each
    /// ordinally.
    /// </summary>
    public static bool CarriesTagAndARecordedMarker(string? subject, IReadOnlyList<string> markers)
    {
        ArgumentNullException.ThrowIfNull(markers);
        return LiveOutlookTestMailer.CarriesSubjectTag(subject)
            && markers.Any(m => m != null && m.Length >= ArtifactLedger.MinimumMarkerLength && subject.Contains(m, StringComparison.Ordinal));
    }
}

/// <summary>
/// One store's ledger sweep at one stage of the run's end: how many items it looked up by their EntryIDs, how many opened,
/// how many it removed, how many it refused to touch, and how many still open after it. Counts only - no EntryID, no
/// subject (S4). Its line is what the guest runner reads to call zero artifacts PROVEN by EntryID.
/// </summary>
public sealed class LedgerSweepTally
{
    /// <summary>The stage of a sweep that follows the folders' sweep in a run where no Outlook ended unexpectedly.</summary>
    public const string AfterTheFolders = "after the folders were swept";

    /// <summary>The stage of the sweep right after an Outlook ended other than through the suite's stop, before a restart.</summary>
    public const string AfterAnUnexpectedEnd = "after Outlook ended unexpectedly";

    /// <summary>The stage of the sweep in a new Outlook, after one ended other than through the suite's stop.</summary>
    public const string AfterRestart = "after Outlook restarted";

    /// <summary>The words a line ends in when items still open; in capitals, as every finding of the sweep is.</summary>
    public const string StillThere = "STILL IN THE STORE";

    /// <summary>A tally for <paramref name="store"/> at <paramref name="stage"/>.</summary>
    public LedgerSweepTally(string store, bool mayDelete, string stage, bool exchangeStore = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(store);
        ArgumentException.ThrowIfNullOrWhiteSpace(stage);
        Store = store;
        MayDelete = mayDelete;
        Stage = stage;
        ExchangeStore = exchangeStore;
    }

    /// <summary>The store's display name.</summary>
    public string Store { get; }

    /// <summary>Whether the sweep may delete from it.</summary>
    public bool MayDelete { get; }

    /// <summary>When it ran: <see cref="AfterTheFolders"/>, <see cref="AfterAnUnexpectedEnd"/> or <see cref="AfterRestart"/>.</summary>
    public string Stage { get; }

    /// <summary>Whether the store is an Exchange store, where a move gives an item a new EntryID.</summary>
    public bool ExchangeStore { get; set; }

    /// <summary>The items looked up by their EntryIDs.</summary>
    public int LookedUp { get; set; }

    /// <summary>The items that opened by their EntryIDs.</summary>
    public int Found { get; set; }

    /// <summary>The items found and no longer opening after the purge.</summary>
    public int Removed { get; set; }

    /// <summary>The items left alone because their subject did not carry the tag and a recorded marker.</summary>
    public int Refused { get; set; }

    /// <summary>The items still opening by their EntryIDs after the purge - refused, counted only, or not removed.</summary>
    public int Still { get; set; }

    /// <summary>The purges that failed with an error, the item left where it was.</summary>
    public int Errors { get; set; }

    /// <summary>The items left where they were because they opened outside Deleted Items in a store granted no move (<see cref="LedgerAction.LeaveForWantOfAMove"/>).</summary>
    public int NotMoved { get; set; }

    /// <summary>
    /// The line the run's log gets for this store: "ledger sweep[store] stage: N looked up by EntryID, F found, M removed,
    /// R refused, K still in the store", K in capitals when it is not 0, with why a counted store was not swept and what a
    /// missing id means on an Exchange store.
    /// </summary>
    public string Line()
    {
        string line = "ledger sweep[" + Store + "] " + Stage + ": "
            + Number(LookedUp) + " looked up by EntryID, " + Number(Found) + " found, " + Number(Removed) + " removed, "
            + Number(Refused) + " refused, " + Number(Still) + " " + (Still > 0 ? StillThere : "still in the store");
        if (Errors > 0)
        {
            line += " (" + Number(Errors) + " purge(s) failed with an error)";
        }

        if (NotMoved > 0)
        {
            line += " (" + Number(NotMoved) + " left where they were, outside Deleted Items in a store granted no move)";
        }

        if (!MayDelete)
        {
            line += " - COUNTED, NOT SWEPT (the write allowlist grants no delete on it)";
        }

        if (ExchangeStore)
        {
            line += "; on an Exchange store a move gives an item a new EntryID, so an id that no longer opens is not proof the item is gone";
        }

        return line;
    }

    /// <summary>The refusal when items still open after the purge, or null. Counts only.</summary>
    public string? Refusal()
    {
        if (Still <= 0)
        {
            return null;
        }

        return "LEDGER SWEEP: " + Number(Still) + " item(s) this run recorded still open by their EntryID in '" + Store + "' " + Stage
            + " (" + Number(Refused) + " refused for want of the tag and a marker they were recorded with, " + Number(Errors)
            + " purge(s) failed" + (NotMoved > 0 ? ", " + Number(NotMoved) + " left outside Deleted Items in a store granted no move" : string.Empty)
            + (MayDelete ? string.Empty : ", and the store is one no test may delete from") + "). The live tier "
            + "must end with none anywhere (mailbox-safety rule 4) - check the store by hand before running again.";
    }

    private static string Number(int n) => n.ToString(CultureInfo.InvariantCulture);
}

/// <summary>One OUTLOOK.EXE that ended other than through the suite's own stop (<see cref="LiveOutlookRestart.Stop"/>).</summary>
/// <param name="ProcessId">Its process id.</param>
/// <param name="ExitCode">Its exit code, or null where it could not be read.</param>
public sealed record OutlookEnd(int ProcessId, int? ExitCode)
{
    /// <summary>"pid 6068 with exit code 0xC0000005", for the run's log.</summary>
    public string Describe()
    {
        return "pid " + ProcessId.ToString(CultureInfo.InvariantCulture)
            + (ExitCode is int code ? " with exit code 0x" + code.ToString("X8", CultureInfo.InvariantCulture) : " (its exit code not read)");
    }
}

/// <summary>
/// Which watched OUTLOOK.EXE processes ended, and whether the suite's stop ended them - pure over the probes it is handed,
/// so that T1 pins it. A process is reported once. An end with exit code 0 is a clean close, and is not reported (see
/// <see cref="IsUnexpected"/>).
/// </summary>
public sealed class OutlookEndWatch
{
    /// <summary>
    /// Whether an end the suite's stop did not cause is reported: any exit code but 0, and one that could not be read. An
    /// Outlook that exits with 0 closed cleanly, and wrote what it held: an Outlook started through COM that closed when its
    /// last client let go, or a second OUTLOOK.EXE that handed its command to the running one and exited - both reported as
    /// unexpected on 2026-12-16, which failed a clean full tier on the indexed guest and the reproducer's proof. A crash
    /// ends with its exception code, or 0xFF when the hunt's debugger ends the process.
    /// </summary>
    public static bool IsUnexpected(int? exitCode) => exitCode != 0;

    private readonly object _gate = new();
    private readonly Dictionary<int, Func<(bool Exited, int? ExitCode)>> _watched = new();
    private readonly HashSet<int> _onPurpose = new();
    private readonly List<OutlookEnd> _pending = new();

    /// <summary>Whether <paramref name="processId"/> is watched and has not been seen to end.</summary>
    public bool IsWatchedAlive(int processId)
    {
        lock (_gate)
        {
            return _watched.TryGetValue(processId, out Func<(bool Exited, int? ExitCode)>? probe) && !probe().Exited;
        }
    }

    /// <summary>
    /// Watches <paramref name="processId"/> through <paramref name="probe"/>. True when it is newly watched; false when it
    /// is watched and alive already. A watched id whose process has ended is taken as a new process with the same id: the
    /// old one's end is kept for <see cref="TakeUnexpectedEnds"/>.
    /// </summary>
    public bool Watch(int processId, Func<(bool Exited, int? ExitCode)> probe)
    {
        ArgumentNullException.ThrowIfNull(probe);
        lock (_gate)
        {
            if (_watched.TryGetValue(processId, out Func<(bool Exited, int? ExitCode)>? old))
            {
                (bool exited, int? code) = old();
                if (!exited)
                {
                    return false;
                }

                if (!_onPurpose.Remove(processId) && IsUnexpected(code))
                {
                    _pending.Add(new OutlookEnd(processId, code));
                }
            }

            _watched[processId] = probe;
            return true;
        }
    }

    /// <summary>
    /// Notes that the suite's own stop ended <paramref name="processIds"/>: their end is not reported. Only a watched id is
    /// noted, so that a mark can never wait for a later, unrelated process that Windows gives the same id.
    /// </summary>
    public void EndedOnPurpose(IEnumerable<int> processIds)
    {
        ArgumentNullException.ThrowIfNull(processIds);
        lock (_gate)
        {
            foreach (int id in processIds)
            {
                if (_watched.ContainsKey(id))
                {
                    _onPurpose.Add(id);
                }
            }
        }
    }

    /// <summary>
    /// Every watched process that ended other than through the suite's stop since the last call, each once; the ended ones
    /// are no longer watched.
    /// </summary>
    public IReadOnlyList<OutlookEnd> TakeUnexpectedEnds()
    {
        lock (_gate)
        {
            List<OutlookEnd> ends = new(_pending);
            _pending.Clear();
            foreach (int id in _watched.Keys.ToList())
            {
                (bool exited, int? code) = _watched[id]();
                if (!exited)
                {
                    continue;
                }

                _watched.Remove(id);
                if (!_onPurpose.Remove(id) && IsUnexpected(code))
                {
                    ends.Add(new OutlookEnd(id, code));
                }
            }

            return ends;
        }
    }
}

/// <summary>
/// The process-wide watch on OUTLOOK.EXE (stream K2, question 9 (a)): every Outlook of this Windows session it is shown is
/// held by a process handle, so that its exit code can still be read after it ends, and any that ends other than through
/// <see cref="LiveOutlookRestart.Stop"/> with an exit code other than 0, or one that could not be read - a crash, or an
/// Outlook ended by something else (<see cref="OutlookEndWatch.IsUnexpected"/>) - is reported to the sweep at the end
/// of the collection, which restarts Outlook and sweeps again (<see cref="LiveArtifactSweep.AtCollectionEnd"/>). It is shown
/// Outlook at every fixture's start, at each start of the restart helper, at every ledger record and before each look.
/// </summary>
public static class LiveOutlookCrashWatch
{
    private static readonly OutlookEndWatch Watch = new();
    private static readonly object Gate = new();
    private static readonly List<Process> Held = new();

    /// <summary>Watches every OUTLOOK.EXE of this session not watched yet. Never throws: a process it cannot hold is left out.</summary>
    public static void Observe()
    {
        Process[] processes;
        try
        {
            processes = OutlookProcesses.InThisSession();
        }
        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception or NotSupportedException)
        {
            return;
        }

        foreach (Process p in processes)
        {
            if (Watch.IsWatchedAlive(p.Id))
            {
                p.Dispose();
                continue;
            }

            try
            {
                // Opens the process handle and keeps it in the Process object, so the exit code stays readable after it ends.
                _ = p.SafeHandle;
            }
            catch (Exception ex) when (ex is InvalidOperationException or Win32Exception or NotSupportedException)
            {
                p.Dispose();
                continue;
            }

            Process held = p;
            if (Watch.Watch(held.Id, () => Probe(held)))
            {
                lock (Gate)
                {
                    Held.Add(held);
                }
            }
            else
            {
                held.Dispose();
            }
        }
    }

    /// <summary>Notes that the suite's own stop ended <paramref name="processIds"/>.</summary>
    public static void EndedOnPurpose(IEnumerable<int> processIds)
    {
        Watch.EndedOnPurpose(processIds);
    }

    /// <summary>Every watched OUTLOOK.EXE that ended other than through the suite's stop since the last call, each once.</summary>
    public static IReadOnlyList<OutlookEnd> TakeUnexpectedEnds()
    {
        return Watch.TakeUnexpectedEnds();
    }

    private static (bool Exited, int? ExitCode) Probe(Process process)
    {
        try
        {
            if (!process.HasExited)
            {
                return (false, null);
            }
        }
        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
        {
            return (true, null);
        }

        try
        {
            return (true, process.ExitCode);
        }
        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
        {
            return (true, null);
        }
    }
}
