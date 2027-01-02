// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// Asks mailboxes something through a MAPI session of its own on the profile Outlook runs with, so that Outlook is not used.
    /// It opens a mailbox as the profile has it, which is Outlook's own copy or data file, or on its server (MDB_ONLINE), which
    /// the object model cannot ask where Outlook keeps a copy.
    /// <para>
    /// It shows no window: neither MAPI_LOGON_UI nor a dialog is asked for, so MAPI fails where it would have to ask something.
    /// </para>
    /// <para>
    /// One thread asks the user's own mailboxes on this PC. Each shared one has a thread of its own, because part of its answer
    /// comes from its server, and so has each mailbox that is asked on its server: one that does not answer costs no other its
    /// answer. Each thread switches MAPI on once and leaves it on until this program ends: to switch it off after the last
    /// question ended a program with an access violation.
    /// </para>
    /// <para>
    /// To begin a session and open the mailboxes takes many times as long as what is asked of them, and a search asks twice. So a
    /// mailbox on this PC stays open until it was not asked anything for <see cref="KeptForMs"/>, and then goes, at the latest at
    /// the end of the next question to another: an open mailbox holds its data file, which a user can want to move. A server is
    /// let go of at once, and so is all that the thread holds once a mailbox could not be read. One that only answered too late stays
    /// open as the others do.
    /// </para>
    /// </summary>
    internal static class MapiQuestions
    {
        /// <summary>
        /// How long one question may take for all mailboxes together, because the Outlook helper waits for all their answers and
        /// does nothing else meanwhile.
        /// </summary>
        internal const int TimeLimitMs = 20_000;

        /// <summary>How long a mailbox on this PC stays open after it was last asked something.</summary>
        internal const int KeptForMs = 10_000;

        /// <summary>How long <see cref="LetGo"/> waits for it. A thread that hangs goes with the program.</summary>
        private const int LetsGoWithinMs = 2_000;

        // MAPIX.h: MAPI_NEW_SESSION, MAPI_EXTENDED and MAPI_NO_MAIL; MDB_NO_DIALOG, MDB_NO_MAIL and MDB_ONLINE. MAPIDefS.h: MAPI_UNICODE.
        internal const uint Unicode = 0x80000000;
        private const uint SessionOfItsOwn = 0x2 | 0x20 | 0x8000 | Unicode;
        private const uint AsTheProfileHasIt = 0x1 | 0x80;
        private const uint OnTheServer = AsTheProfileHasIt | 0x100;

        /// <summary>
        /// The same with MAPI_BEST_ACCESS: with all that the account may do in it. The copy of a shared mailbox on this PC opens
        /// in no other way: asked for reading alone, which is what it means to say nothing, it answers 0x80070005. It is for the
        /// opening alone. Nothing here can write (ExtendedMapi.cs), and each folder is opened for reading
        /// (<see cref="MapiRows.OpenToRead"/>).
        /// </summary>
        private const uint WithAllAccess = AsTheProfileHasIt | 0x10;
        private static readonly uint[] MultithreadNotifications = { 0, 1 }; // MAPIINIT_0: version, flags

        /// <summary>
        /// PR_OST_OSTID, which names the .ost file a mailbox was opened from. One that was opened on its server has none,
        /// whichever entry of the profile gave the id.
        /// </summary>
        private const uint FileOnThisPc = 0x7C040102;

        private static readonly WaitingLines Lines = new WaitingLines("OutlookAI.MapiQuestions", KeptForMs, LetGoOfThisThreads);

        [ThreadStatic]
        private static OutlookMapiLibrary? _mapi;

        [ThreadStatic]
        private static Opened? _opened;

        /// <summary>
        /// Asks each of <paramref name="mailboxes"/>, the user's own on this PC in one session. The answers stand in their order.
        /// Never throws: <paramref name="notRead"/> makes an answer of what went wrong. A mailbox without the id of its top
        /// folder is not opened, and nothing is read of one that is not what was asked for
        /// (<see cref="ComMailboxToCount.OnlyTheCopyHere"/>).
        /// </summary>
        /// <param name="read">Asks one mailbox, by the id of its top folder. It lets go of all it opens itself.</param>
        internal static IReadOnlyList<T> Ask<T>(
            string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs,
            Func<OutlookMapiLibrary, IMapiStore, byte[], ComMailboxToCount, T> read, Func<string, T> notRead)
            where T : class
        {
            T?[] answers = new T?[mailboxes.Count];
            string?[] because = new string?[mailboxes.Count];
            List<(int Place, byte[] Id, byte[] Top)> asked = new List<(int, byte[], byte[])>();
            for (int i = 0; i < mailboxes.Count; i++)
            {
                if (!Hex.TryDecode(mailboxes[i].StoreEntryId, out byte[] id) || id.Length == 0)
                {
                    because[i] = "Outlook gave no id to open the mailbox by";
                }
                else if (!Hex.TryDecode(mailboxes[i].TopFolderEntryId, out byte[] top) || top.Length == 0)
                {
                    because[i] = "Outlook gave no id of the mailbox's top folder";
                }
                else
                {
                    asked.Add((i, id, top));
                }
            }

            List<IGrouping<string, (int Place, byte[] Id, byte[] Top)>> together = asked
                .GroupBy(a => LineOf(mailboxes[a.Place], onTheServer), StringComparer.OrdinalIgnoreCase)
                .ToList();
            IReadOnlyList<string?> failures = Lines.AskEach(timeLimitMs, together.Select(g => g.Key).ToList(), (which, isGivenUp) =>
            {
                bool allWell = false;
                try
                {
                    Opened opened = OpenedFor(profile);
                    allWell = !onTheServer;
                    foreach ((int place, byte[] id, byte[] top) in together[which].TakeWhile(_ => !isGivenUp()))
                    {
                        T answer;
                        try
                        {
                            IMapiStore store = opened.Store(id, HowToOpen(mailboxes[place], onTheServer));
                            answer = mailboxes[place].OnlyTheCopyHere && !(MapiRows.PropertyOf(store.GetProps, opened.Library, FileOnThisPc).Value is byte[])
                                ? notRead("its id opened no copy on this PC")
                                : read(opened.Library, store, top, mailboxes[place]);
                        }
                        catch (Exception ex) when (ex is not OutOfMemoryException)
                        {
                            allWell = false;
                            answer = notRead(ex.Message);
                        }

                        Volatile.Write(ref answers[place], answer);
                    }
                }
                finally
                {
                    if (allWell)
                    {
                        _opened?.LetGoOfUnasked();
                    }
                    else
                    {
                        LetGoOfThisThreads();
                    }
                }
            });
            for (int g = 0; g < together.Count; g++)
            {
                foreach ((int place, _, _) in together[g])
                {
                    because[place] = failures[g];
                }
            }

            return Enumerable.Range(0, answers.Length).Select(i => Volatile.Read(ref answers[i]) ?? notRead(because[i] ?? "no answer")).ToList();
        }

        /// <summary>
        /// Which thread asks it. The copy of a shared mailbox and its server are asked by two, because a thread opens an id in
        /// one way only.
        /// </summary>
        internal static string LineOf(ComMailboxToCount mailbox, bool onTheServer) =>
            onTheServer ? mailbox.StoreEntryId : mailbox.IsShared ? "shared " + mailbox.StoreEntryId : string.Empty;

        /// <summary>
        /// The flags to open a mailbox with. A shared one the profile lists twice is asked for reading alone too, and so refused:
        /// with all access its id can open the copy of its other entry, which nothing tells apart from its own.
        /// </summary>
        internal static uint HowToOpen(ComMailboxToCount mailbox, bool onTheServer) =>
            onTheServer ? OnTheServer : mailbox.IsShared && !mailbox.OnlyTheCopyHere ? WithAllAccess : AsTheProfileHasIt;

        /// <summary>Has every thread let go of what it holds, for when Outlook is gone or this program ends.</summary>
        internal static void LetGo() => Lines.AskAll(LetsGoWithinMs, LetGoOfThisThreads);

        /// <summary>This thread's session on the profile, begun now when it has none.</summary>
        private static Opened OpenedFor(string profile)
        {
            if (_opened?.Profile != profile)
            {
                LetGoOfThisThreads();
                if (_mapi == null)
                {
                    OutlookMapiLibrary library = OutlookMapiLibrary.Default;
                    MapiRows.Check("MAPIInitialize", library.Initialize(MultithreadNotifications));
                    _mapi = library;
                }

                MapiRows.Check("MAPILogonEx", _mapi.LogonEx(IntPtr.Zero, profile, null, SessionOfItsOwn, out IMapiSession? session));
                _opened = new Opened(_mapi, profile, session!);
            }

            return _opened!;
        }

        private static void LetGoOfThisThreads()
        {
            Opened? opened = _opened;
            _opened = null;
            opened?.LetGo();
        }

        /// <summary>A session of one thread on a profile, with the mailboxes it opened.</summary>
        private sealed class Opened
        {
            private readonly IMapiSession _session;
            private readonly KeptOpen<IMapiStore> _stores = new KeptOpen<IMapiStore>(KeptForMs, store => ComObjects.Release(store));

            internal Opened(OutlookMapiLibrary library, string profile, IMapiSession session)
            {
                Library = library;
                Profile = profile;
                _session = session;
            }

            internal OutlookMapiLibrary Library { get; }

            internal string Profile { get; }

            /// <summary>The mailbox with this id, opened now when it is not open yet. A thread opens each in one way only.</summary>
            internal IMapiStore Store(byte[] id, uint how) => _stores.Get(Hex.Upper(id), () =>
            {
                MapiRows.Check("OpenMsgStore", _session.OpenMsgStore(IntPtr.Zero, (uint)id.Length, id, IntPtr.Zero, how, out IMapiStore? store));
                return store!;
            });

            internal void LetGoOfUnasked() => _stores.LetGoOfUnasked();

            internal void LetGo()
            {
                _stores.LetGo();
                _ = _session.Logoff(IntPtr.Zero, 0, 0);
                ComObjects.Release(_session);
            }
        }
    }

    /// <summary>
    /// What was opened for one question and is kept for the next, each by its key, until nobody asked for it for a while. For one thread.
    /// </summary>
    internal sealed class KeptOpen<T>
        where T : class
    {
        private readonly int _keptForMs;
        private readonly Action<T> _letGo;
        private readonly Func<long> _nowMs;
        private readonly Dictionary<string, (T Thing, long AskedAtMs)> _kept = new Dictionary<string, (T, long)>(StringComparer.Ordinal);

        internal KeptOpen(int keptForMs, Action<T> letGo, Func<long>? nowMs = null)
        {
            _keptForMs = keptForMs;
            _letGo = letGo;
            Stopwatch since = Stopwatch.StartNew();
            _nowMs = nowMs ?? (() => since.ElapsedMilliseconds);
        }

        /// <summary>The one with this key, opened now when it is not open.</summary>
        internal T Get(string key, Func<T> open)
        {
            T thing = _kept.TryGetValue(key, out (T Thing, long AskedAtMs) kept) ? kept.Thing : open();
            _kept[key] = (thing, _nowMs());
            return thing;
        }

        /// <summary>Lets go of those that nobody asked for within the time.</summary>
        internal void LetGoOfUnasked()
        {
            long now = _nowMs();
            LetGoOf(_kept.Where(k => now - k.Value.AskedAtMs > _keptForMs).Select(k => k.Key));
        }

        internal void LetGo() => LetGoOf(_kept.Keys);

        private void LetGoOf(IEnumerable<string> keys)
        {
            foreach (string key in keys.ToList())
            {
                T thing = _kept[key].Thing;
                _ = _kept.Remove(key);
                _letGo(thing);
            }
        }
    }

    /// <summary>A <see cref="WaitingLine"/> for each of several who are asked, so that one who does not answer holds up no other.</summary>
    internal sealed class WaitingLines
    {
        private readonly string _name;
        private readonly int _idleMs;
        private readonly Action? _whenIdle;
        private readonly ConcurrentDictionary<string, WaitingLine> _lines = new ConcurrentDictionary<string, WaitingLine>(StringComparer.OrdinalIgnoreCase);

        /// <summary>See the constructor of <see cref="WaitingLine"/>.</summary>
        internal WaitingLines(string name, int idleMs = Timeout.Infinite, Action? whenIdle = null)
        {
            _name = name;
            _idleMs = idleMs;
            _whenIdle = whenIdle;
        }

        /// <summary>The same work for each that was asked anything so far.</summary>
        internal void AskAll(int timeLimitMs, Action work) => AskEach(timeLimitMs, _lines.Keys.ToList(), (_, _) => work());

        /// <summary>Does the work for all of <paramref name="asked"/> at the same time, and returns when all is done or the time is up.</summary>
        /// <param name="work">The work for one, by its place among them. See <see cref="WaitingLine.Ask"/>.</param>
        /// <returns>For each in their order: null when its work is done, else why not.</returns>
        internal IReadOnlyList<string?> AskEach(int timeLimitMs, IReadOnlyList<string> asked, Action<int, Func<bool>> work)
        {
            List<Func<string?>> begun = asked
                .Select((one, i) => _lines.GetOrAdd(one, _ => new WaitingLine(_name, _idleMs, _whenIdle)).Begin(timeLimitMs, isGivenUp => work(i, isGivenUp)))
                .ToList();
            return begun.Select(outcome => outcome()).ToList();
        }
    }

    /// <summary>
    /// One thread that does one piece of work after another, each for somebody who waits a limited time for it. Work that hangs keeps
    /// the thread and nothing else: nobody waits behind it.
    /// </summary>
    internal sealed class WaitingLine
    {
        private readonly string _name;
        private readonly int _idleMs;
        private readonly Action? _whenIdle;
        private readonly object _lock = new object();
        private readonly List<Turn> _open = new List<Turn>();
        private BlockingCollection<Turn>? _turns;

        /// <param name="name">The thread's name.</param>
        /// <param name="idleMs">After how long without work the thread does <paramref name="whenIdle"/>, once.</param>
        /// <param name="whenIdle">What it does then, such as to let go of what it kept for the next work.</param>
        internal WaitingLine(string name, int idleMs = Timeout.Infinite, Action? whenIdle = null)
        {
            _name = name;
            _idleMs = idleMs;
            _whenIdle = whenIdle;
        }

        /// <summary>
        /// Does the work when all before it is done, and returns when it is done or the time is up. The time covers the wait for its turn.
        /// </summary>
        /// <param name="work">Asks in between whether its caller still waits, and ends when not.</param>
        /// <returns>Null when the work is done, else why not.</returns>
        internal string? Ask(int timeLimitMs, Action<Func<bool>> work) => Begin(timeLimitMs, work)();

        /// <summary>The same without the wait: that is in what it returns, which counts the time from now on.</summary>
        internal Func<string?> Begin(int timeLimitMs, Action<Func<bool>> work)
        {
            Turn turn = new Turn(work, timeLimitMs);
            lock (_lock)
            {
                _ = _open.RemoveAll(t => t.IsOver);
                if (_open.Any(t => t.IsGivenUp))
                {
                    return () => "an earlier question has had no answer yet";
                }

                if (_turns == null)
                {
                    _turns = new BlockingCollection<Turn>();
                    Thread thread = new Thread(DoTurns) { IsBackground = true, Name = _name };
                    thread.SetApartmentState(ApartmentState.STA);
                    thread.Start();
                }

                _open.Add(turn);
                _turns.Add(turn);
            }

            return turn.Outcome;
        }

        private void DoTurns()
        {
            while (true)
            {
                if (!_turns!.TryTake(out Turn? turn, _idleMs))
                {
                    new Turn(_ => _whenIdle?.Invoke(), Timeout.Infinite).Do();
                    turn = _turns.Take();
                }

                turn.Do();
            }
        }

        private sealed class Turn
        {
            /// <summary>Null once it is done: it holds the answers of every mailbox of its question, and the line holds on to the turn.</summary>
            private Action<Func<bool>>? _work;
            private readonly int _timeLimitMs;
            private readonly Stopwatch _since = Stopwatch.StartNew();
            private readonly ManualResetEventSlim _over = new ManualResetEventSlim();
            private volatile bool _givenUp;
            private volatile string? _failure;

            internal Turn(Action<Func<bool>> work, int timeLimitMs)
            {
                _work = work;
                _timeLimitMs = timeLimitMs;
            }

            internal bool IsOver => _over.IsSet;

            internal bool IsGivenUp => _givenUp;

            internal string? Outcome()
            {
                if (_over.Wait((int)Math.Max(0, _timeLimitMs - _since.ElapsedMilliseconds)))
                {
                    return _failure;
                }

                _givenUp = true;
                return "no answer in " + (_timeLimitMs / 1000d).ToString("0.#", CultureInfo.InvariantCulture) + " seconds";
            }

            internal void Do()
            {
                try
                {
                    if (!_givenUp)
                    {
                        _work!(() => _givenUp);
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    _failure = ex.Message;
                }
                finally
                {
                    _work = null;
                    _over.Set();
                }
            }
        }
    }
}
