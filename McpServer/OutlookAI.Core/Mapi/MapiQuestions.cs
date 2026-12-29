using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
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
    /// MAPI is switched on once and stays on until this program ends, on the one thread that asks. The program with which this was
    /// measured first switched it off after its last question, and ended there with an access violation. The session and the mailboxes
    /// are let go of after every question: an open one holds the data file, which a user can want to move.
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

        private static readonly WaitingLine Line = new WaitingLine("OutlookAI.MapiQuestions");
        private static OutlookMapiLibrary? _mapi;

        /// <summary>
        /// Asks each of <paramref name="mailboxes"/>, in one session. The answers stand in their order. Never throws: what went wrong
        /// is said by <paramref name="notRead"/>.
        /// </summary>
        /// <param name="read">Asks one mailbox, by its place among them. It lets go of all it opens, the mailbox aside.</param>
        internal static IReadOnlyList<T> Ask<T>(
            string profile, IReadOnlyList<ComMailboxToCount> mailboxes, bool onTheServer, int timeLimitMs,
            Func<OutlookMapiLibrary, IMapiStore, int, T> read, Func<string, T> notRead)
            where T : class
        {
            if (mailboxes.Count == 0)
            {
                return Array.Empty<T>();
            }

            T?[] answers = new T?[mailboxes.Count];
            string? because = Line.Ask(timeLimitMs, isGivenUp =>
            {
                IMapiSession? session = null;
                try
                {
                    OutlookMapiLibrary mapi = SwitchedOn();
                    MapiRows.Check("MAPILogonEx", mapi.LogonEx(IntPtr.Zero, profile, null, SessionOfItsOwn, out session));
                    for (int i = 0; i < answers.Length && !isGivenUp(); i++)
                    {
                        Volatile.Write(ref answers[i], AnswerOf(mapi, session!, mailboxes[i], onTheServer, i, read, notRead));
                    }
                }
                finally
                {
                    _ = session?.Logoff(IntPtr.Zero, 0, 0);
                    ComObjects.Release(session);
                }
            });
            return Enumerable.Range(0, answers.Length).Select(i => Volatile.Read(ref answers[i]) ?? notRead(because ?? "no answer")).ToList();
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
            OutlookMapiLibrary mapi, IMapiSession session, ComMailboxToCount mailbox, bool onTheServer, int place,
            Func<OutlookMapiLibrary, IMapiStore, int, T> read, Func<string, T> notRead)
        {
            IMapiStore? store = null;
            try
            {
                if (!Hex.TryDecode(mailbox.StoreEntryId, out byte[] id) || id.Length == 0)
                {
                    return notRead("Outlook gave no id to open the mailbox by");
                }

                MapiRows.Check("OpenMsgStore", session.OpenMsgStore(
                    IntPtr.Zero, (uint)id.Length, id, IntPtr.Zero, onTheServer ? OnTheServer : AsTheProfileHasIt, out store));
                return read(mapi, store!, place);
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
        internal string? Ask(int timeLimitMs, Action<Func<bool>> work)
        {
            Turn turn = new Turn(work);
            lock (_lock)
            {
                _ = _open.RemoveAll(t => t.IsOver);
                if (_open.Any(t => t.IsGivenUp))
                {
                    return "an earlier question has had no answer yet";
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

            return turn.DoneWithin(timeLimitMs);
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
            private readonly ManualResetEventSlim _over = new ManualResetEventSlim();
            private volatile bool _givenUp;
            private volatile string? _failure;

            internal Turn(Action<Func<bool>> work)
            {
                _work = work;
            }

            internal bool IsOver => _over.IsSet;

            internal bool IsGivenUp => _givenUp;

            internal string? DoneWithin(int timeLimitMs)
            {
                if (_over.Wait(timeLimitMs))
                {
                    return _failure;
                }

                _givenUp = true;
                return "no answer in " + (timeLimitMs / 1000d).ToString("0.#", CultureInfo.InvariantCulture) + " seconds";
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
