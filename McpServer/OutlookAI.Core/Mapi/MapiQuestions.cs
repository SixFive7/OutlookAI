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
    /// Asks mailboxes something through a MAPI session of its own on the profile Outlook runs with, so that Outlook is not used. It opens a
    /// mailbox as the profile has it, which is Outlook's own copy or data file, or on its server (MDB_ONLINE), of which the object model
    /// cannot speak at all where Outlook keeps a copy.
    /// <para>
    /// It shows no window: neither MAPI_LOGON_UI nor a dialog is asked for, so MAPI fails where it would have had to ask something.
    /// </para>
    /// <para>
    /// One thread asks what is on this PC, and each mailbox that is asked on its server has a thread of its own: one that does not answer
    /// costs no other its answer. On each thread MAPI is switched on once and stays on until this program ends. The program with which
    /// this was measured first switched it off after its last question, and ended there with an access violation. The session and the
    /// mailboxes are let go of after every question: an open one holds the data file, which a user can want to move.
    /// </para>
    /// </summary>
    internal static class MapiQuestions
    {
        /// <summary>
        /// How long one question may take for all mailboxes together. The Outlook helper does nothing else meanwhile. One mailbox took
        /// 0.8 s on its server (measured 2026-12-28).
        /// </summary>
        internal const int TimeLimitMs = 20_000;

        // MAPIX.h: MAPI_NEW_SESSION, MAPI_EXTENDED and MAPI_NO_MAIL; MDB_NO_DIALOG, MDB_NO_MAIL and MDB_ONLINE. MAPIDefS.h: MAPI_UNICODE.
        internal const uint Unicode = 0x80000000;
        private const uint SessionOfItsOwn = 0x2 | 0x20 | 0x8000 | Unicode;
        private const uint AsTheProfileHasIt = 0x1 | 0x80;
        private const uint OnTheServer = AsTheProfileHasIt | 0x100;
        private static readonly uint[] MultithreadNotifications = { 0, 1 }; // MAPIINIT_0: version, flags

        private static readonly WaitingLines Lines = new WaitingLines("OutlookAI.MapiQuestions");

        [ThreadStatic]
        private static OutlookMapiLibrary? _mapi;

        /// <summary>
        /// Asks each of <paramref name="mailboxes"/>, and those on this PC in one session. The answers stand in their order. Never throws:
        /// what went wrong is said by <paramref name="notRead"/>. A mailbox without the id of its top folder is not opened.
        /// </summary>
        /// <param name="read">Asks one mailbox, by the id of its top folder. It lets go of all it opens, the mailbox aside.</param>
        internal static IReadOnlyList<T> Ask<T>(
            string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs,
            Func<OutlookMapiLibrary, IMapiStore, byte[], T> read, Func<string, T> notRead)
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
                .GroupBy(a => onTheServer ? mailboxes[a.Place].StoreEntryId : string.Empty, StringComparer.OrdinalIgnoreCase)
                .ToList();
            IReadOnlyList<string?> failures = Lines.AskEach(timeLimitMs, together.Select(g => g.Key).ToList(), (which, isGivenUp) =>
            {
                IMapiSession? session = null;
                try
                {
                    OutlookMapiLibrary mapi = SwitchedOn();
                    MapiRows.Check("MAPILogonEx", mapi.LogonEx(IntPtr.Zero, profile, null, SessionOfItsOwn, out session));
                    foreach ((int place, byte[] id, byte[] top) in together[which].TakeWhile(_ => !isGivenUp()))
                    {
                        Volatile.Write(ref answers[place], AnswerOf(mapi, session!, id, top, onTheServer, read, notRead));
                    }
                }
                finally
                {
                    _ = session?.Logoff(IntPtr.Zero, 0, 0);
                    ComObjects.Release(session);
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

        private static OutlookMapiLibrary SwitchedOn()
        {
            if (_mapi == null)
            {
                OutlookMapiLibrary library = OutlookMapiLibrary.Default;
                MapiRows.Check("MAPIInitialize", library.Initialize(MultithreadNotifications));
                _mapi = library;
            }

            return _mapi;
        }

        private static T AnswerOf<T>(
            OutlookMapiLibrary mapi, IMapiSession session, byte[] id, byte[] top, bool onTheServer,
            Func<OutlookMapiLibrary, IMapiStore, byte[], T> read, Func<string, T> notRead)
        {
            IMapiStore? store = null;
            try
            {
                MapiRows.Check("OpenMsgStore", session.OpenMsgStore(
                    IntPtr.Zero, (uint)id.Length, id, IntPtr.Zero, onTheServer ? OnTheServer : AsTheProfileHasIt, out store));
                return read(mapi, store!, top);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return notRead(ex.Message);
            }
            finally
            {
                ComObjects.Release(store);
            }
        }
    }

    /// <summary>A <see cref="WaitingLine"/> for each of several who are asked, so that one who does not answer holds up no other.</summary>
    internal sealed class WaitingLines
    {
        private readonly string _name;
        private readonly ConcurrentDictionary<string, WaitingLine> _lines = new ConcurrentDictionary<string, WaitingLine>(StringComparer.OrdinalIgnoreCase);

        internal WaitingLines(string name)
        {
            _name = name;
        }

        /// <summary>Does the work for all of <paramref name="asked"/> at the same time, and returns when all is done or the time is up.</summary>
        /// <param name="work">The work for one, by its place among them. See <see cref="WaitingLine.Ask"/>.</param>
        /// <returns>For each in their order: null when its work is done, else why not.</returns>
        internal IReadOnlyList<string?> AskEach(int timeLimitMs, IReadOnlyList<string> asked, Action<int, Func<bool>> work)
        {
            List<Func<string?>> begun = asked
                .Select((one, i) => _lines.GetOrAdd(one, _ => new WaitingLine(_name)).Begin(timeLimitMs, isGivenUp => work(i, isGivenUp)))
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
        private readonly object _lock = new object();
        private readonly List<Turn> _open = new List<Turn>();
        private BlockingCollection<Turn>? _turns;

        internal WaitingLine(string name)
        {
            _name = name;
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
            foreach (Turn turn in _turns!.GetConsumingEnumerable())
            {
                turn.Do();
            }
        }

        private sealed class Turn
        {
            private readonly Action<Func<bool>> _work;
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
                        _work(() => _givenUp);
                    }
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    _failure = ex.Message;
                }
                finally
                {
                    _over.Set();
                }
            }
        }
    }
}
