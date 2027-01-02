// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// One OutlookAI connection to Outlook at a time, across every OutlookAI process of the user: only one may start
    /// Outlook, and the others wait.
    /// <para>
    /// Every session of an AI app runs its own server, and each opens its own connection. With Outlook closed, two of them
    /// asked at once would both start it and both make their first calls into it while its add-ins are still loading, which
    /// can hang Outlook. So a connection holds this lock from before it looks whether Outlook runs until it is connected or
    /// has given up, the settle wait and the first calls included. One that finds it held waits, then attaches to the
    /// Outlook the holder started. Connections to an Outlook that started long ago take it too, for well under a second.
    /// </para>
    /// <para>
    /// A <see cref="ProcessClaim"/> in the session's namespace, where Outlook itself runs once per user. A holder that
    /// dies, because the server ended its COM host at the connect deadline, leaves it abandoned. Windows hands it to the
    /// next connection, which says so in the start log. A thread owns it: the connection takes and releases it on its own
    /// STA thread, inside one work item.
    /// </para>
    /// </summary>
    public sealed class OutlookStartLock : IDisposable
    {
        /// <summary>The mutex's name: one per logon session, like Outlook.</summary>
        public const string DefaultName = @"Local\OutlookAI.OutlookStart";

        private readonly ProcessClaim? _claim;

        private OutlookStartLock(ProcessClaim? claim)
        {
            _claim = claim;
        }

        /// <summary>Whether the connection before this one died holding the lock.</summary>
        public bool PreviousHolderDied => _claim != null && _claim.PreviousHolderDied;

        /// <summary>
        /// False for the stand-in handed out when the claim itself could not be made, for example when something else holds
        /// the name. The connection then goes on without it: the lock narrows a race, and refusing every connection over a
        /// lock nobody can take would be an outage.
        /// </summary>
        public bool Held => _claim != null;

        /// <summary>
        /// Takes the lock if it is free, without waiting; null when another connection holds it. Never throws: a lock that
        /// cannot be made at all comes back as a stand-in (<see cref="Held"/> false). The caller does the waiting, so that
        /// it keeps its thread's messages flowing and keeps looking at Outlook (<see cref="OutlookStartGuard"/>).
        /// </summary>
        public static OutlookStartLock? TryAcquire(string name = DefaultName)
        {
            try
            {
                ProcessClaim? claim = ProcessClaim.Take(name, TimeSpan.Zero);
                return claim == null ? null : new OutlookStartLock(claim);
            }
            catch (Exception ex) when (ProcessClaim.CannotBeMade(ex))
            {
                return new OutlookStartLock(null);
            }
        }

        /// <summary>
        /// Whether another connection holds the lock right now, for the gate in front of each request, which takes no lock
        /// of its own. Asks by taking and at once releasing it on the calling thread. One that cannot be made reads as not
        /// held, which leaves the decision to the connection's own lock.
        /// </summary>
        /// <param name="previousHolderDied">True when the look found the lock abandoned by a holder that died.</param>
        /// <param name="name">The mutex's name; tests use one of their own.</param>
        public static bool IsHeldElsewhere(out bool previousHolderDied, string name = DefaultName)
        {
            using (OutlookStartLock? look = TryAcquire(name))
            {
                previousHolderDied = look != null && look.PreviousHolderDied;
                return look == null;
            }
        }

        /// <summary>Releases the lock, on the thread that took it. A second call does nothing.</summary>
        public void Dispose() => _claim?.Dispose();
    }
}
