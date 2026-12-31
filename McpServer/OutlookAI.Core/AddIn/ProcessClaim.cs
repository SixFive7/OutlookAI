// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Text;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One at a time across OutlookAI's processes: a named mutex, held by the thread that takes it until the claim is
    /// disposed on that same thread. The one way OutlookAI makes such a claim (Q154): for a pass over the AI apps and a
    /// reading of what they hold, the set-up of the mail server's runtime, the start of Outlook, the session registry, a
    /// change of a signature and an append to the audit log. What each does when the claim cannot be made at all (<see cref="CannotBeMade"/>) is its
    /// own to say.
    /// </summary>
    public sealed class ProcessClaim : IDisposable
    {
        private Mutex? _mutex;

        private ProcessClaim(Mutex mutex, bool previousHolderDied)
        {
            _mutex = mutex;
            PreviousHolderDied = previousHolderDied;
        }

        /// <summary>Whether the thread that held it before ended without letting go. The claim is this one's all the same.</summary>
        public bool PreviousHolderDied { get; }

        /// <summary>
        /// The name of the claim on one file or folder, for one purpose: over every Windows session of the computer, and
        /// another for each path, so that the real one and a test's never wait for each other.
        /// </summary>
        public static string NameFor(string purpose, string path)
        {
            string full = Path.GetFullPath(path).ToUpperInvariant();
            return @"Global\OutlookAI." + purpose + "." + Hex.Sha256Upper(Encoding.UTF8.GetBytes(full));
        }

        /// <summary>
        /// The claim, or null when another thread still holds it after <paramref name="wait"/>. Throws what
        /// <see cref="CannotBeMade"/> names when there is no such mutex to be had.
        /// </summary>
        public static ProcessClaim? Take(string name, TimeSpan wait)
        {
            var mutex = new Mutex(false, name);
            try
            {
                if (mutex.WaitOne(wait))
                    return new ProcessClaim(mutex, previousHolderDied: false);
            }
            catch (AbandonedMutexException)
            {
                return new ProcessClaim(mutex, previousHolderDied: true);
            }

            mutex.Dispose();
            return null;
        }

        /// <summary>
        /// Whether <paramref name="ex"/> says that the mutex cannot be made or opened: something else has the name, or it
        /// belongs to an account or an elevated process this one may not reach.
        /// </summary>
        public static bool CannotBeMade(Exception ex)
        {
            return ex is UnauthorizedAccessException || ex is IOException || ex is WaitHandleCannotBeOpenedException || ex is ArgumentException;
        }

        /// <summary>Lets go. On the thread that took it; a second call does nothing.</summary>
        public void Dispose()
        {
            Mutex? mutex = Interlocked.Exchange(ref _mutex, null);
            if (mutex == null)
                return;
            try
            {
                mutex.ReleaseMutex();
            }
            catch (ApplicationException)
            {
                // Not this thread's: the mutex passes on as abandoned when the thread that took it ends.
            }

            mutex.Dispose();
        }
    }
}
