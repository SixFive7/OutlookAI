// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One item that a live test recorded by its EntryID. Kept in memory only: no EntryID and no subject goes into a log.</summary>
/// <param name="Store">The store's display name, as the settings spell it.</param>
/// <param name="EntryId">The EntryID it was recorded under.</param>
/// <param name="Markers">The markers it was recorded with. The purge takes it only when its subject carries one of them.</param>
/// <param name="Via">The helper that recorded it first.</param>
public sealed record LedgerEntry(string Store, string EntryId, IReadOnlyList<string> Markers, string Via);

/// <summary>
/// The items that live tests made, changed, read or deleted, by EntryID, with their store and marker. After the sweep of the
/// folders each is looked up by its EntryID, and removed when it still opens.
/// <para>
/// The folders' tables are not enough: after a crash of Outlook a mail can open by its EntryID while no folder's table lists
/// it, until a new Outlook runs. The census and the sweep both read those tables, so they would report zero with a test item
/// still in the store.
/// </para>
/// <para>
/// An item whose EntryID nobody had is not in it, such as the copies of a mail sent to itself, or a draft whose making ended
/// with Outlook. After a crash only the sweep in a new Outlook finds those
/// (<see cref="LiveArtifactSweep.AtCollectionEnd"/>). In an Exchange mailbox a move gives an item a new EntryID, so an id
/// that no longer opens does not prove that the item is gone; <see cref="LedgerSweepTally"/> says so in its line.
/// </para>
/// <para>
/// Safe to use from several threads. An EntryID is recorded once, and its markers are added up.
/// </para>
/// </summary>
public sealed class ArtifactLedger
{
    /// <summary>
    /// The shortest marker that counts, the same as the mailer's shortest filter for a delete: a short one could match a
    /// person's mail.
    /// </summary>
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
    /// How many records were not taken: no store, or a marker shorter than <see cref="MinimumMarkerLength"/>. An empty
    /// EntryID is not counted: a helper passes one on whenever Outlook gave none.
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
    /// Records <paramref name="entryId"/> in <paramref name="store"/> with <paramref name="marker"/>. One that is recorded
    /// already keeps its store and gets the marker added. Never throws, so that recording cannot fail the test it serves:
    /// <see cref="Skipped"/> says what it could not take.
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

/// <summary>The one ledger of this test process, which every helper that touches an item records into.</summary>
public static class LiveArtifactLedger
{
    /// <summary>This process's ledger.</summary>
    public static ArtifactLedger Current { get; } = new();

    /// <summary>
    /// Records one item in <see cref="Current"/>, and notes the OUTLOOK.EXE that runs now
    /// (<see cref="LiveOutlookCrashWatch.Observe"/>), so that an Outlook that a helper started is watched before it can end.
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
    /// <summary>It did not open by its EntryID.</summary>
    NotFound = 0,

    /// <summary>It opened, in its store's Deleted Items.</summary>
    InDeletedItems = 1,

    /// <summary>It opened in another folder, or in one that could not be read.</summary>
    Elsewhere = 2,
}

/// <summary>What the ledger's purge does with one item.</summary>
public enum LedgerAction
{
    /// <summary>Nothing: it did not open by its EntryID.</summary>
    NothingToDo = 0,

    /// <summary>Left alone: no test may delete from its store (<see cref="ArtifactSweepAction.CountOnly"/>).</summary>
    LookOnly = 1,

    /// <summary>Left alone: its subject does not carry both the tag and a marker it was recorded with.</summary>
    Refuse = 2,

    /// <summary>Deleted: it is in Deleted Items already, so this takes it for good.</summary>
    Delete = 3,

    /// <summary>Moved to Deleted Items, opened again by the EntryID the move gave, judged again and deleted there.</summary>
    MoveThenDelete = 4,

    /// <summary>
    /// Left where it is and counted: it opened outside Deleted Items in a store where the write allowlist grants deletes and
    /// no moves. A delete would put it in Deleted Items under a new id that nobody knows, and it would be called removed
    /// while it still is in the mailbox. Left alone it still opens, and the sweep's refusal says so.
    /// </summary>
    LeaveForWantOfAMove = 5,
}

/// <summary>
/// Decides what the purge does with one item. It is deleted only when it opened by the EntryID that a test recorded, in a
/// store the sweep may delete from, and its subject carries the live-tier tag and one of the markers it was recorded with,
/// each compared character by character and never as a pattern (mailbox-safety rules 1 and 2).
/// </summary>
public static class LedgerPurgePlan
{
    /// <summary>The action for one item.</summary>
    /// <param name="reading">Where it opened, if it did.</param>
    /// <param name="subject">Its subject as Outlook read it.</param>
    /// <param name="markers">The markers it was recorded with.</param>
    /// <param name="mayDelete">Whether the sweep may delete from its store (<see cref="ArtifactSweepStep.MayDelete"/>).</param>
    /// <param name="mayMove">
    /// Whether the write allowlist grants moving it too (<see cref="MayMove"/>). A mail in the identity tests' store may not
    /// be moved.
    /// </param>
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
    /// Whether the write allowlist grants moving an item of <paramref name="messageClass"/> to its store's Deleted Items:
    /// any item where it grants moves, and a contact, a contact group or an appointment where it grants contacts.
    /// </summary>
    public static bool MayMove(StoreWriteAllowlist allowlist, string store, string? messageClass)
    {
        ArgumentNullException.ThrowIfNull(allowlist);
        return allowlist.IsAllowed(store, StoreWriteKind.Move)
            || (LiveOutlookTestMailer.IsContactOrAppointment(messageClass) && allowlist.IsAllowed(store, StoreWriteKind.Contact));
    }

    /// <summary>
    /// Whether <paramref name="subject"/> carries the live-tier tag and one of <paramref name="markers"/> of at least
    /// <see cref="ArtifactLedger.MinimumMarkerLength"/> characters, each compared character by character.
    /// </summary>
    public static bool CarriesTagAndARecordedMarker(string? subject, IReadOnlyList<string> markers)
    {
        ArgumentNullException.ThrowIfNull(markers);
        return LiveOutlookTestMailer.CarriesSubjectTag(subject)
            && markers.Any(m => m != null && m.Length >= ArtifactLedger.MinimumMarkerLength && subject.Contains(m, StringComparison.Ordinal));
    }
}

/// <summary>
/// The counts of one store's ledger sweep at one stage. Counts only: no EntryID, no subject. The guest runner reads its line
/// to call a run clean.
/// </summary>
public sealed class LedgerSweepTally
{
    /// <summary>The stage after the folders' sweep, in a run where no Outlook ended unexpectedly.</summary>
    public const string AfterTheFolders = "after the folders were swept";

    /// <summary>The stage right after an Outlook ended unexpectedly, before the restart.</summary>
    public const string AfterAnUnexpectedEnd = "after Outlook ended unexpectedly";

    /// <summary>The stage in a new Outlook, after one ended unexpectedly.</summary>
    public const string AfterRestart = "after Outlook restarted";

    /// <summary>The words a line ends with when items still open, in capitals like every finding of the sweep.</summary>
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

    /// <summary>The items that were found and do not open any more after the purge.</summary>
    public int Removed { get; set; }

    /// <summary>The items left alone because their subject did not carry the tag and a recorded marker.</summary>
    public int Refused { get; set; }

    /// <summary>The items that still open after the purge: refused, only counted, or not removed.</summary>
    public int Still { get; set; }

    /// <summary>
    /// The items of which Outlook did not say whether they are still there. They count as neither found nor gone, and the
    /// sweep refuses.
    /// </summary>
    public int NotKnown { get; set; }

    /// <summary>What the first of those was: the number Outlook answered, or a move that gave no EntryID.</summary>
    public string? NotKnownWhy { get; set; }

    /// <summary>The purges that failed with an error; the item stays where it was.</summary>
    public int Errors { get; set; }

    /// <summary>The items left outside Deleted Items in a store that grants no move (<see cref="LedgerAction.LeaveForWantOfAMove"/>).</summary>
    public int NotMoved { get; set; }

    /// <summary>
    /// The line for the run's log: "ledger sweep[store] stage: N looked up by EntryID, F found, M removed, R refused, K
    /// still in the store", with K's words in capitals when it is not 0, why a store was only counted, and what a missing id
    /// means in an Exchange store.
    /// </summary>
    public string Line()
    {
        string line = "ledger sweep[" + Store + "] " + Stage + ": "
            + Number(LookedUp) + " looked up by EntryID, " + Number(Found) + " found, " + Number(Removed) + " removed, "
            + Number(Refused) + " refused, " + Number(Still) + " " + (Still > 0 ? StillThere : "still in the store");
        if (NotKnown > 0)
        {
            line += " (" + Number(NotKnown) + " NOT KNOWN: " + NotKnownWhy + ")";
        }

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

    /// <summary>The refusal when items still open after the purge, or when it is not known of every item that it is gone; or null.</summary>
    public string? Refusal()
    {
        if (Still <= 0)
        {
            return NotKnown <= 0
                ? null
                : "LEDGER SWEEP: of " + Number(NotKnown) + " item(s) this run recorded in '" + Store + "' Outlook did not say " + Stage
                    + " whether they are still there (" + NotKnownWhy + ") - zero artifacts is not proven.";
        }

        return "LEDGER SWEEP: " + Number(Still) + " item(s) this run recorded still open by their EntryID in '" + Store + "' " + Stage
            + " (" + Number(Refused) + " refused for want of the tag and a marker they were recorded with, " + Number(Errors)
            + " purge(s) failed" + (NotMoved > 0 ? ", " + Number(NotMoved) + " left outside Deleted Items in a store granted no move" : string.Empty)
            + (MayDelete ? string.Empty : ", and the store is one no test may delete from") + "). The live tier "
            + "must end with none anywhere (mailbox-safety rule 4) - check the store by hand before running again.";
    }

    private static string Number(int n) => n.ToString(CultureInfo.InvariantCulture);
}

/// <summary>One OUTLOOK.EXE that ended unexpectedly (<see cref="OutlookEndWatch.IsUnexpected"/>).</summary>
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
/// Keeps which of the OUTLOOK.EXE processes it is given ended unexpectedly (<see cref="IsUnexpected"/>), and reports each
/// once. It only asks the probes it is given, so T1 holds it without an Outlook.
/// </summary>
public sealed class OutlookEndWatch
{
    /// <summary>
    /// Whether an end is reported: every exit code but 0, and one that could not be read. An Outlook that exits with 0
    /// closed cleanly and wrote what it held: one the tests stopped, one started through COM whose last client let go, or a
    /// second OUTLOOK.EXE that handed its command to the first. A crash ends with another code, such as 1, 0xC0000005 or
    /// 0xE0000002. The code alone decides, whoever asked Outlook to end, because Outlook can also crash while it closes at
    /// the tests' request.
    /// </summary>
    public static bool IsUnexpected(int? exitCode) => exitCode != 0;

    private readonly object _gate = new();
    private readonly Dictionary<int, Func<(bool Exited, int? ExitCode)>> _watched = new();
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
    /// Watches <paramref name="processId"/> through <paramref name="probe"/>. True when it is newly watched, false when it
    /// is watched and alive already. Windows uses an id again: when the watched process has ended, its end is kept for
    /// <see cref="TakeUnexpectedEnds"/> and the new one takes its place.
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

                if (IsUnexpected(code))
                {
                    _pending.Add(new OutlookEnd(processId, code));
                }
            }

            _watched[processId] = probe;
            return true;
        }
    }

    /// <summary>Every watched process that ended unexpectedly after the last call, each once. The ended ones are not watched any more.</summary>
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
                if (IsUnexpected(code))
                {
                    ends.Add(new OutlookEnd(id, code));
                }
            }

            return ends;
        }
    }
}

/// <summary>
/// The watch on OUTLOOK.EXE for this whole test process. It holds a handle on every Outlook of this Windows session that it
/// has seen, so that the exit code can still be read after its end. An unexpected end is reported to the sweep at the end of
/// the collection, which restarts Outlook and sweeps again (<see cref="LiveArtifactSweep.AtCollectionEnd"/>). It looks for
/// Outlook at every fixture's start, at each start by the restart helper, and at every record in the ledger.
/// </summary>
public static class LiveOutlookCrashWatch
{
    private static readonly OutlookEndWatch Watch = new();
    private static readonly object Gate = new();
    private static readonly List<Process> Held = new();

    /// <summary>Watches every OUTLOOK.EXE of this session that is not watched yet. Never throws: a process it cannot hold is left out.</summary>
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
                // Keeps the handle open in the Process object, so that the exit code stays readable after the end.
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

    /// <summary>Every watched OUTLOOK.EXE that ended unexpectedly after the last call, each once.</summary>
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
