// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// One Outlook process as the registry knows it: whether OutlookAI has had Word loaded in it, and the hidden window
    /// that keeps it up while it has none of its own (the lifetime pin).
    /// </summary>
    public sealed class RegisteredOutlook
    {
        public RegisteredOutlook(ProcessStamp outlook)
        {
            Outlook = outlook;
        }

        /// <summary>The OUTLOOK.EXE this record is about.</summary>
        public ProcessStamp Outlook { get; }

        /// <summary>
        /// When OutlookAI first had Word loaded in this process (UTC ticks), unseen (<see cref="ComposeSurface.LoadWordUnseen"/>)
        /// or by promoting a compose window; 0 while it has not.
        /// </summary>
        public long PromotedUtcTicks { get; set; }

        /// <summary>True when a draft's editor was refused without a promotion: the next draft promotes.</summary>
        public bool DirectRefused { get; set; }

        /// <summary>The window handle of this Outlook's lifetime pin, 0 when it has none.</summary>
        public long PinWindow { get; set; }

        /// <summary>The key of the session that made the pin.</summary>
        public string? PinMadeBy { get; set; }

        /// <summary>When the pin was made (UTC ticks).</summary>
        public long PinSinceUtcTicks { get; set; }
    }

    /// <summary>One OutlookAI COM session attached to an Outlook.</summary>
    public sealed class RegisteredSession
    {
        /// <summary>
        /// Creates the record. Who started the Outlook is not in it: the start record says that, for every reader
        /// (<see cref="OutlookStartRecord.StarterOf"/>).
        /// </summary>
        public RegisteredSession(string key, ProcessStamp process, ProcessStamp outlook, long sinceUtcTicks)
        {
            Key = key ?? throw new ArgumentNullException(nameof(key));
            Process = process;
            Outlook = outlook;
            SinceUtcTicks = sinceUtcTicks;
        }

        /// <summary>
        /// "pid.processStartTicks.sequence": unique per session, also when Windows uses a process id again.
        /// </summary>
        public string Key { get; }

        /// <summary>The process the session lives in: an OutlookAI COM host, or a test process.</summary>
        public ProcessStamp Process { get; }

        /// <summary>The Outlook it is attached to.</summary>
        public ProcessStamp Outlook { get; }

        /// <summary>When it attached (UTC ticks).</summary>
        public long SinceUtcTicks { get; }
    }

    /// <summary>The whole registry: the Outlooks it knows and the sessions attached to them.</summary>
    public sealed class SessionRegistryState
    {
        /// <summary>The Outlook processes, at most one per process stamp.</summary>
        public List<RegisteredOutlook> Outlooks { get; } = new List<RegisteredOutlook>();

        /// <summary>The live sessions, at most one per key.</summary>
        public List<RegisteredSession> Sessions { get; } = new List<RegisteredSession>();

        /// <summary>
        /// Whether this is only what this process remembers, because the lock or the file was not had: a session that joined
        /// since is not in it.
        /// </summary>
        internal bool IsOwnCopy { get; set; }

        /// <summary>The record of <paramref name="outlook"/>, or null.</summary>
        public RegisteredOutlook? Find(ProcessStamp outlook)
        {
            return Outlooks.FirstOrDefault(o => o.Outlook == outlook);
        }

        /// <summary>The record of <paramref name="outlook"/>, made when there is none.</summary>
        public RegisteredOutlook FindOrAdd(ProcessStamp outlook)
        {
            RegisteredOutlook? found = Find(outlook);
            if (found != null)
            {
                return found;
            }

            RegisteredOutlook added = new RegisteredOutlook(outlook);
            Outlooks.Add(added);
            return added;
        }
    }

    /// <summary>The route by which a draft's Word editor is had.</summary>
    public enum DraftEditorRoute
    {
        /// <summary>
        /// Read straight from the inspector, never activated; the edit is kept by changing the open mail and
        /// <c>Close(olSave)</c> (<see cref="DraftEdit.MarkChanged"/>).
        /// </summary>
        Direct = 0,

        /// <summary>
        /// The promotion: the inspector is activated and its window hidden again where it showed; the edit is kept by
        /// <c>CurrentItem.Save()</c> and <c>Close(olDiscard)</c>.
        /// </summary>
        Promote = 1,
    }

    /// <summary>What a session leaving must do about its Outlook's lifetime pin.</summary>
    public sealed class LeaveVerdict
    {
        internal LeaveVerdict(long closePinWindow, string reason, int? othersAttached)
        {
            ClosePinWindow = closePinWindow;
            Reason = reason;
            OthersAttached = othersAttached;
        }

        /// <summary>The pin's window to close, 0 when the pin stays (or there is none).</summary>
        public long ClosePinWindow { get; }

        /// <summary>Why, in a few words, for the diagnostics.</summary>
        public string Reason { get; }

        /// <summary>How many other live sessions are still attached to the same Outlook; null when they could not be read.</summary>
        public int? OthersAttached { get; }
    }

    /// <summary>
    /// The rules of the per-user session registry. Every function takes the state and returns a decision, so a test can pin
    /// each rule without a file, a lock or an Outlook.
    /// <list type="bullet">
    /// <item>Every OutlookAI COM session joins when it attaches and leaves when it ends. A session whose process is gone is
    /// pruned by the next one that takes the lock.</item>
    /// <item>An Outlook with no window has one lifetime pin, shared by every session, made only when a draft first needs it
    /// and recorded by its window handle.</item>
    /// <item>The last session out closes the pin, whoever made it and whoever started Outlook. While another session lives
    /// the pin stays: a dead session's pin is adopted, never closed under the living. A session that cannot see who else
    /// is attached leaves it too.</item>
    /// <item>A session that hears Outlook's Quit closes the pin whatever else is attached: the user's exit wins for every
    /// session.</item>
    /// <item>One promotion per Outlook process: after it, and whenever Outlook shows a window, a draft's editor is read
    /// directly. A direct read that is refused sends the next draft back to the promotion.</item>
    /// </list>
    /// </summary>
    public static class SessionRegistryRules
    {
        /// <summary>The first line of the registry file.</summary>
        public const string Header = "# OutlookAI sessions attached to Outlook, and its lifetime pin. Rewritten under a lock; safe to delete while no OutlookAI runs.";

        /// <summary>
        /// Drops every session whose process is gone and every Outlook that is gone, and returns how many sessions went. A
        /// session of this process counts as gone when <paramref name="liveInThisProcess"/> does not know its key: its
        /// owner never left it.
        /// </summary>
        public static int Prune(
            SessionRegistryState state,
            Func<ProcessStamp, bool> isRunning,
            ProcessStamp thisProcess,
            Func<string, bool>? liveInThisProcess)
        {
            if (state == null)
            {
                throw new ArgumentNullException(nameof(state));
            }

            if (isRunning == null)
            {
                throw new ArgumentNullException(nameof(isRunning));
            }

            Dictionary<ProcessStamp, bool> running = new Dictionary<ProcessStamp, bool>();
            bool Running(ProcessStamp stamp)
            {
                if (!running.TryGetValue(stamp, out bool alive))
                {
                    alive = isRunning(stamp);
                    running[stamp] = alive;
                }

                return alive;
            }

            int before = state.Sessions.Count;
            state.Sessions.RemoveAll(s =>
                !Running(s.Process)
                || !Running(s.Outlook)
                || (s.Process == thisProcess && liveInThisProcess != null && !liveInThisProcess(s.Key)));
            state.Outlooks.RemoveAll(o => !Running(o.Outlook));
            return before - state.Sessions.Count;
        }

        /// <summary>Adds <paramref name="session"/> (replacing one with its key) and the record of its Outlook.</summary>
        public static void Join(SessionRegistryState state, RegisteredSession session)
        {
            if (state == null)
            {
                throw new ArgumentNullException(nameof(state));
            }

            if (session == null)
            {
                throw new ArgumentNullException(nameof(session));
            }

            state.Sessions.RemoveAll(s => string.Equals(s.Key, session.Key, StringComparison.Ordinal));
            state.Sessions.Add(session);
            _ = state.FindOrAdd(session.Outlook);
        }

        /// <summary>
        /// Takes the session with <paramref name="key"/> out and says whether its Outlook's pin goes with it: always when
        /// <paramref name="heardQuit"/>, otherwise only when no other live session is attached to the same Outlook. The
        /// pin's record stays until <see cref="PinClosed"/>, so that the next session tries again after a close that
        /// failed.
        /// </summary>
        public static LeaveVerdict Leave(SessionRegistryState state, string key, ProcessStamp outlook, bool heardQuit)
        {
            if (state == null)
            {
                throw new ArgumentNullException(nameof(state));
            }

            state.Sessions.RemoveAll(s => string.Equals(s.Key, key, StringComparison.Ordinal));
            int? others = state.IsOwnCopy ? null : state.Sessions.Count(s => s.Outlook == outlook);
            RegisteredOutlook? record = state.Find(outlook);
            if (record == null || record.PinWindow == 0)
            {
                return new LeaveVerdict(0, "no pin", others);
            }

            if (heardQuit)
            {
                return new LeaveVerdict(record.PinWindow, "Outlook was told to quit", others);
            }

            if (others == null)
            {
                return new LeaveVerdict(0, "the sessions could not be read", others);
            }

            return others == 0
                ? new LeaveVerdict(record.PinWindow, "last session out", 0)
                : new LeaveVerdict(0, "other sessions still attached", others);
        }

        /// <summary>
        /// Records that the pin with <paramref name="window"/> is gone: closed, or its window exists no more. 0 stands for
        /// any pin.
        /// </summary>
        public static void PinClosed(SessionRegistryState state, ProcessStamp outlook, long window)
        {
            RegisteredOutlook? record = state?.Find(outlook);
            if (record != null && (window == 0 || record.PinWindow == window))
            {
                record.PinWindow = 0;
                record.PinMadeBy = null;
                record.PinSinceUtcTicks = 0;
            }
        }

        public static void PinMade(SessionRegistryState state, ProcessStamp outlook, long window, string madeBy, long utcTicks)
        {
            if (state == null)
            {
                throw new ArgumentNullException(nameof(state));
            }

            RegisteredOutlook record = state.FindOrAdd(outlook);
            record.PinWindow = window;
            record.PinMadeBy = madeBy;
            record.PinSinceUtcTicks = utcTicks;
        }

        /// <summary>
        /// Adds to what the file holds what this process could not write into it: its sessions, the pin one of them made, that
        /// Word was loaded, and that the next draft has to go through its window. That last one comes back also when another
        /// session cleared it since, which costs one more draft in its window; lost, it would cost an edit.
        /// </summary>
        internal static void AddUnwritten(SessionRegistryState state, SessionRegistryState own, Func<string, bool> liveInThisProcess)
        {
            foreach (RegisteredSession session in own.Sessions.Where(s => liveInThisProcess(s.Key)))
            {
                Join(state, session);
            }

            foreach (RegisteredOutlook mine in own.Outlooks)
            {
                RegisteredOutlook record = state.FindOrAdd(mine.Outlook);
                if (record.PromotedUtcTicks == 0)
                {
                    record.PromotedUtcTicks = mine.PromotedUtcTicks;
                }

                record.DirectRefused |= mine.DirectRefused;
                if (record.PinWindow == 0 && mine.PinMadeBy is string madeBy && liveInThisProcess(madeBy))
                {
                    PinMade(state, mine.Outlook, mine.PinWindow, madeBy, mine.PinSinceUtcTicks);
                }
            }
        }

        /// <summary>
        /// The route to a draft's Word editor. Direct whenever Outlook shows a window a person could see, and in an Outlook
        /// without a window once Word was loaded in this process: unseen (<see cref="ComposeSurface.LoadWordUnseen"/>,
        /// before its first draft) or by a promotion. The promotion otherwise, and after a direct read was refused: it is
        /// what puts a window on screen.
        /// </summary>
        public static DraftEditorRoute DecideEditorRoute(bool outlookShowsAWindow, RegisteredOutlook? record)
        {
            if (record != null && record.DirectRefused)
            {
                return DraftEditorRoute.Promote;
            }

            if (outlookShowsAWindow || (record != null && record.PromotedUtcTicks != 0))
            {
                return DraftEditorRoute.Direct;
            }

            return DraftEditorRoute.Promote;
        }

        /// <summary>
        /// Records what happened to a draft's editor: Word loaded unseen or a promotion that worked, both as
        /// <see cref="DraftEditorRoute.Promote"/>, or a direct read that was refused.
        /// </summary>
        public static void EditorOutcome(SessionRegistryState state, ProcessStamp outlook, DraftEditorRoute route, bool editorObtained, long utcTicks)
        {
            if (state == null)
            {
                throw new ArgumentNullException(nameof(state));
            }

            RegisteredOutlook record = state.FindOrAdd(outlook);
            if (route == DraftEditorRoute.Promote && editorObtained)
            {
                if (record.PromotedUtcTicks == 0)
                {
                    record.PromotedUtcTicks = utcTicks;
                }

                record.DirectRefused = false;
            }
            else if (route == DraftEditorRoute.Direct && !editorObtained)
            {
                record.DirectRefused = true;
            }
        }

        /// <summary>One sentence for outlook_health: what keeps this Outlook running and what will end it.</summary>
        public static string DescribeWhatEndsOutlook(bool outlookRunning, bool outlookShowsAWindow, RegisteredOutlook? record, int sessionsAttached)
        {
            if (!outlookRunning)
            {
                return "Outlook is not running.";
            }

            if (outlookShowsAWindow)
            {
                return "Outlook has a window open: it ends when the user closes its last window or chooses Exit.";
            }

            if (record != null && record.PinWindow != 0)
            {
                return sessionsAttached > 0
                    ? "Outlook has no window; OutlookAI's hidden window keeps it running for the drafts, and the last OutlookAI session to end closes it, which ends Outlook."
                    : "Outlook has no window and an OutlookAI hidden window is left with no session attached; the next OutlookAI session to start adopts it and closes it when it ends, and File > Exit ends Outlook now.";
            }

            return sessionsAttached > 0
                ? "Outlook has no window and no OutlookAI hidden window: it keeps running while programs use it, and ends on its own some minutes after the last one lets go."
                : "Outlook has no window and no OutlookAI session is attached: it ends on its own some minutes after the last program lets go.";
        }

        /// <summary>The registry file's text.</summary>
        public static string Format(SessionRegistryState state)
        {
            if (state == null)
            {
                throw new ArgumentNullException(nameof(state));
            }

            StringBuilder text = new StringBuilder();
            text.Append(Header).Append('\n');
            foreach (RegisteredOutlook o in state.Outlooks)
            {
                text.Append("outlook stamp=").Append(o.Outlook.ToString());
                if (o.PromotedUtcTicks != 0)
                {
                    text.Append(" promoted=").Append(o.PromotedUtcTicks.ToString(CultureInfo.InvariantCulture));
                }

                if (o.DirectRefused)
                {
                    text.Append(" directRefused=1");
                }

                if (o.PinWindow != 0)
                {
                    text.Append(" pin=").Append(o.PinWindow.ToString(CultureInfo.InvariantCulture));
                    AppendIf(text, "pinBy", o.PinMadeBy);
                    text.Append(" pinSince=").Append(o.PinSinceUtcTicks.ToString(CultureInfo.InvariantCulture));
                }

                text.Append('\n');
            }

            foreach (RegisteredSession s in state.Sessions)
            {
                text.Append("session key=").Append(s.Key)
                    .Append(" process=").Append(s.Process.ToString())
                    .Append(" outlook=").Append(s.Outlook.ToString())
                    .Append(" since=").Append(s.SinceUtcTicks.ToString(CultureInfo.InvariantCulture))
                    .Append('\n');
            }

            return text.ToString();
        }

        /// <summary>
        /// Reads the registry file's text back. A line it does not understand is dropped, so a damaged file costs the
        /// records on its damaged lines and nothing else.
        /// </summary>
        public static SessionRegistryState Parse(string? text)
        {
            SessionRegistryState state = new SessionRegistryState();
            if (string.IsNullOrEmpty(text))
            {
                return state;
            }

            foreach (string raw in text!.Split('\n'))
            {
                string line = raw.Trim();
                if (line.Length == 0 || line[0] == '#')
                {
                    continue;
                }

                string[] parts = line.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                Dictionary<string, string> fields = new Dictionary<string, string>(StringComparer.Ordinal);
                for (int i = 1; i < parts.Length; i++)
                {
                    int eq = parts[i].IndexOf('=');
                    if (eq > 0)
                    {
                        fields[parts[i].Substring(0, eq)] = parts[i].Substring(eq + 1);
                    }
                }

                if (parts[0] == "outlook")
                {
                    ProcessStamp? stamp = ProcessStamp.TryParse(Field(fields, "stamp"));
                    if (stamp == null || state.Find(stamp.Value) != null)
                    {
                        continue;
                    }

                    RegisteredOutlook o = new RegisteredOutlook(stamp.Value)
                    {
                        PromotedUtcTicks = Long(fields, "promoted"),
                        DirectRefused = Field(fields, "directRefused") == "1",
                        PinWindow = Long(fields, "pin"),
                        PinSinceUtcTicks = Long(fields, "pinSince"),
                    };
                    o.PinMadeBy = o.PinWindow == 0 ? null : Field(fields, "pinBy");
                    state.Outlooks.Add(o);
                }
                else if (parts[0] == "session")
                {
                    string? key = Field(fields, "key");
                    ProcessStamp? process = ProcessStamp.TryParse(Field(fields, "process"));
                    ProcessStamp? outlook = ProcessStamp.TryParse(Field(fields, "outlook"));
                    if (string.IsNullOrEmpty(key) || process == null || outlook == null
                        || state.Sessions.Any(s => string.Equals(s.Key, key, StringComparison.Ordinal)))
                    {
                        continue;
                    }

                    state.Sessions.Add(new RegisteredSession(key!, process.Value, outlook.Value, Long(fields, "since")));
                }
            }

            return state;
        }

        private static void AppendIf(StringBuilder text, string name, string? value)
        {
            if (!string.IsNullOrEmpty(value))
            {
                text.Append(' ').Append(name).Append('=').Append(value);
            }
        }

        private static string? Field(Dictionary<string, string> fields, string name)
        {
            return fields.TryGetValue(name, out string? value) && value.Length > 0 ? value : null;
        }

        private static long Long(Dictionary<string, string> fields, string name)
        {
            return fields.TryGetValue(name, out string? value)
                && long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long parsed)
                ? parsed
                : 0;
        }
    }

    /// <summary>How an update of the registry went.</summary>
    public enum RegistryAccess
    {
        /// <summary>Read and written under the lock.</summary>
        Locked = 0,

        /// <summary>The lock was not had within its wait; the change was made to this process's copy only.</summary>
        LockTimedOut = 1,

        /// <summary>The lock or the file could not be used at all; the change was made to this process's copy only.</summary>
        Unavailable = 2,
    }

    /// <summary>
    /// The per-user session registry: a small text file under <c>%LOCALAPPDATA%\OutlookAI</c>, read and rewritten only
    /// under a named mutex. Every OutlookAI process of the user, one COM host per agent session, sees the same sessions,
    /// the same lifetime pin and the same promotion record. The rules are <see cref="SessionRegistryRules"/>; this class
    /// only locks, loads, applies and saves.
    /// <para>
    /// A registry that cannot be locked, read or written never stops a draft. The change is then in this process's own copy,
    /// the caller is told (<see cref="RegistryAccess"/>), and the next change that can be written takes it along
    /// (<see cref="SessionRegistryRules.AddUnwritten"/>).
    /// </para>
    /// </summary>
    public sealed class OutlookSessionRegistry
    {
        /// <summary>The file's name under the OutlookAI state folder.</summary>
        public const string FileName = "outlook-sessions.txt";

        /// <summary>
        /// How long a change waits for the lock: well past a promotion (under a second) and a pin in an Outlook that just
        /// started (a few seconds).
        /// </summary>
        public const int LockWaitMilliseconds = 30_000;

        private static long _sequence;
        private static readonly object LocalLock = new object();
        private static readonly HashSet<string> LiveSessionsOfThisProcess = new HashSet<string>(StringComparer.Ordinal);

        private readonly string _path;
        private readonly Func<ProcessStamp, bool> _isRunning;
        private readonly int _lockWaitMilliseconds;
        private SessionRegistryState _localCopy = new SessionRegistryState();
        private bool _unwritten;

        /// <summary>The pause before the file is tried again, which a test replaces.</summary>
        internal Action Pause { get; init; } = () => Thread.Sleep(20);

        public OutlookSessionRegistry(string path, Func<ProcessStamp, bool>? isRunning = null, int lockWaitMilliseconds = LockWaitMilliseconds)
        {
            _path = path ?? throw new ArgumentNullException(nameof(path));
            MutexName = ProcessClaim.NameFor("OutlookSessions", path);
            _isRunning = isRunning ?? ProcessStamp.IsRunning;
            _lockWaitMilliseconds = lockWaitMilliseconds;
        }

        /// <summary>The registry every product session uses.</summary>
        public static OutlookSessionRegistry Default { get; } = new OutlookSessionRegistry(
            Path.Combine(SharedState.Root, FileName));

        public string FilePath => _path;

        /// <summary>The lock on the file. A user who is signed in twice has one file, so it is for the whole PC.</summary>
        internal string MutexName { get; }

        /// <summary>A key no other session of any process will have: this process's stamp and a sequence number.</summary>
        public static string NewSessionKey(ProcessStamp thisProcess)
        {
            long sequence = Interlocked.Increment(ref _sequence);
            return thisProcess.Pid.ToString(CultureInfo.InvariantCulture) + "."
                + thisProcess.StartedUtcTicks.ToString(CultureInfo.InvariantCulture) + "."
                + sequence.ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>Marks <paramref name="key"/> as a session of this process that is open, or that has ended.</summary>
        public static void MarkLiveInThisProcess(string key, bool live)
        {
            lock (LocalLock)
            {
                if (live)
                {
                    _ = LiveSessionsOfThisProcess.Add(key);
                }
                else
                {
                    _ = LiveSessionsOfThisProcess.Remove(key);
                }
            }
        }

        private static bool IsLiveInThisProcess(string key)
        {
            lock (LocalLock)
            {
                return LiveSessionsOfThisProcess.Contains(key);
            }
        }

        /// <summary>
        /// Locks, loads, prunes, applies <paramref name="change"/>, saves and unlocks. When the lock or the file cannot be
        /// had, it changes this process's own copy. <paramref name="change"/> runs exactly once either way,
        /// on the calling thread, so it may make COM calls.
        /// </summary>
        public T Update<T>(Func<SessionRegistryState, T> change, out RegistryAccess access)
        {
            if (change == null)
            {
                throw new ArgumentNullException(nameof(change));
            }

            using ProcessClaim? claim = TryLock(out access);
            SessionRegistryState? state = claim == null ? null : TryLoad();
            lock (LocalLock)
            {
                if (state == null)
                {
                    state = _localCopy;
                    state.IsOwnCopy = true;
                }
                else if (_unwritten)
                {
                    SessionRegistryRules.AddUnwritten(state, _localCopy, IsLiveInThisProcess);
                }
            }

            SessionRegistryRules.Prune(state, _isRunning, ProcessStamp.Current(), IsLiveInThisProcess);
            T result = change(state);
            bool written = !state.IsOwnCopy && TrySave(state);
            if (claim != null && !written)
            {
                access = RegistryAccess.Unavailable;
            }

            lock (LocalLock)
            {
                _localCopy = state;
                _unwritten = !written;
            }

            return result;
        }

        private ProcessClaim? TryLock(out RegistryAccess access)
        {
            try
            {
                ProcessClaim? claim = ProcessClaim.Take(MutexName, TimeSpan.FromMilliseconds(_lockWaitMilliseconds));
                access = claim == null ? RegistryAccess.LockTimedOut : RegistryAccess.Locked;
                return claim;
            }
            catch (Exception ex) when (ProcessClaim.CannotBeMade(ex))
            {
                access = RegistryAccess.Unavailable;
                return null;
            }
        }

        /// <summary>
        /// The registry as the file holds it now, without the lock and without pruning, for outlook_health, which must
        /// never wait. Null when there is no file or it cannot be read.
        /// </summary>
        public SessionRegistryState? TryRead()
        {
            return TryLoad(missingIsEmpty: false);
        }

        private SessionRegistryState? TryLoad(bool missingIsEmpty = true)
        {
            for (int attempt = 0; attempt < 3; attempt++)
            {
                try
                {
                    if (!File.Exists(_path))
                    {
                        return missingIsEmpty ? new SessionRegistryState() : null;
                    }

                    using (FileStream stream = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        return SessionRegistryRules.Parse(reader.ReadToEnd());
                    }
                }
                catch (FileNotFoundException)
                {
                    return missingIsEmpty ? new SessionRegistryState() : null;
                }
                catch (DirectoryNotFoundException)
                {
                    return missingIsEmpty ? new SessionRegistryState() : null;
                }
                catch (IOException)
                {
                    // Being replaced this instant: once more.
                    Pause();
                }
                catch (UnauthorizedAccessException)
                {
                    return null;
                }
            }

            return null;
        }

        /// <summary>
        /// Saves <paramref name="state"/> whole: written beside the file and swapped in, so a reader never sees half of it.
        /// Only ever under the lock, because the temporary file has one fixed name. False when the file system refused three
        /// times: a scanner that holds the file for a moment would otherwise hide this session, or its window, from the others.
        /// </summary>
        private bool TrySave(SessionRegistryState state)
        {
            byte[] content = new UTF8Encoding(false).GetBytes(SessionRegistryRules.Format(state));
            for (int attempt = 0; attempt < 3; attempt++)
            {
                if (attempt > 0)
                {
                    Pause();
                }

                try
                {
                    Services.SignatureFiles.WriteFileSafely(_path, content);
                    return true;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is PlatformNotSupportedException)
                {
                }
            }

            return false;
        }
    }
}
