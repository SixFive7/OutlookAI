using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The date rung's resume position in one folder of an exhaustive scan, kept at WHOLE SECONDS (Q229 (a), decided on
    /// the maintainer's behalf 2026-11-30). A page hands over the second of the last mail it returned; the next page's restriction
    /// admits that whole second (<see cref="BoundBefore"/>, through <see cref="ExhaustiveDaslFilter"/>); and the cursor
    /// carries every mail already returned within that second, from this page and from every earlier page whose cursor
    /// stood in the same second, so that none comes back and none is skipped.
    /// <para>
    /// <b>The skip it ends.</b> A DASL date literal holds whole seconds (<see cref="DaslDateLiteral"/>), while Outlook
    /// compares a mail's received time at its full precision. The cursor kept its milliseconds and the bound was "at or
    /// before the cursor", so 10:59:35.865 became a bound of 10:59:35.000, and mail received between the two that no page
    /// had returned was never returned at all - the third of five mails on the Exchange test machine on 2026-11-18.
    /// </para>
    /// <para>
    /// <b>The loop it ends.</b> A page carried only the mail it had admitted itself at one exact instant. When more mail
    /// shares one instant than a page holds, the next page suppressed only the last page's share and admitted the earlier
    /// ones again, and the chain never ended - on Exchange every copy of mail sent within one minute is filed in Sent Items
    /// at the same whole minute, so five sent mails with pages of two went round between the same four.
    /// </para>
    /// <para>
    /// Pure and public so T1 can page through a folder with it; <c>OutlookComSession</c>'s scan state keeps one per open
    /// folder and does nothing with the date rung that does not go through it.
    /// </para>
    /// </summary>
    public sealed class ScanDateCursor
    {
        private readonly List<string> _returnedInSecond = new List<string>();
        private readonly HashSet<string> _returnedSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly int _cap;

        /// <summary>A cursor with no position yet, carrying at most <paramref name="cap"/> mails of its second.</summary>
        public ScanDateCursor(int cap)
        {
            if (cap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(cap), "A cursor has to be able to carry at least one mail.");
            }

            _cap = cap;
        }

        /// <summary>
        /// A cursor taken up where an earlier page left it: the second it stood in and the mail already returned within
        /// it. With no second there is nothing to take up, and the cursor starts with no position.
        /// </summary>
        public static ScanDateCursor Resume(DateTime? secondUtc, IReadOnlyList<string>? returnedInSecond, int cap)
        {
            ScanDateCursor cursor = new ScanDateCursor(cap);
            if (!secondUtc.HasValue)
            {
                return cursor;
            }

            cursor.SecondUtc = WholeSecond(secondUtc.Value);
            if (returnedInSecond != null)
            {
                for (int i = 0; i < returnedInSecond.Count; i++)
                {
                    cursor.Carry(returnedInSecond[i]);
                }
            }

            return cursor;
        }

        /// <summary>The whole second the cursor stands in, or null before any mail with a date was returned.</summary>
        public DateTime? SecondUtc { get; private set; }

        /// <summary>Every mail returned within <see cref="SecondUtc"/>, in the order returned, up to the cap.</summary>
        public IReadOnlyList<string> ReturnedInSecond => _returnedInSecond;

        /// <summary>
        /// True once a mail of the cursor's second could not be carried because the cap was reached: from then on a
        /// later page can return it again. The scan reports that through its duplicate-suppression capacity, as it does
        /// for the folder's emitted list.
        /// </summary>
        public bool CapReached { get; private set; }

        /// <summary>
        /// Records one mail a page returned, received at <paramref name="receivedUtc"/>. A mail in the cursor's second
        /// joins the mail already carried for it; one in another second moves the cursor there and starts its list anew,
        /// since the next page's bound then lies below every second before it.
        /// </summary>
        public void Admit(string key, DateTime receivedUtc)
        {
            if (string.IsNullOrEmpty(key))
            {
                throw new ArgumentException("A returned mail needs its key.", nameof(key));
            }

            DateTime second = WholeSecond(receivedUtc);
            if (!SecondUtc.HasValue || SecondUtc.Value != second)
            {
                SecondUtc = second;
                _returnedInSecond.Clear();
                _returnedSet.Clear();
                CapReached = false;
            }

            Carry(key);
        }

        /// <summary>Forgets the position: a returned mail with no readable date leaves no second to stand in.</summary>
        public void Clear()
        {
            SecondUtc = null;
            _returnedInSecond.Clear();
            _returnedSet.Clear();
            CapReached = false;
        }

        /// <summary><paramref name="value"/> cut down to its whole second, its kind kept.</summary>
        public static DateTime WholeSecond(DateTime value)
        {
            return new DateTime(value.Ticks - (value.Ticks % TimeSpan.TicksPerSecond), value.Kind);
        }

        /// <summary>
        /// The EXCLUSIVE upper bound a page resumed at <paramref name="cursorUtc"/> restricts to: the start of the second
        /// after the cursor's, so that every mail received in the cursor's own second is admitted again and the ones
        /// already returned are told apart by key, which a date cannot do.
        /// </summary>
        public static DateTime BoundBefore(DateTime cursorUtc)
        {
            return WholeSecond(cursorUtc).AddSeconds(1);
        }

        private void Carry(string key)
        {
            if (string.IsNullOrEmpty(key) || _returnedSet.Contains(key))
            {
                return;
            }

            if (_returnedInSecond.Count >= _cap)
            {
                CapReached = true;
                return;
            }

            _ = _returnedSet.Add(key);
            _returnedInSecond.Add(key);
        }
    }
}
