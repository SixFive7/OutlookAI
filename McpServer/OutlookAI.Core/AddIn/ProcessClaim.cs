using System;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One at a time across OutlookAI's processes: a named mutex, held by the thread that takes it until the claim is
    /// disposed on that same thread. Used for a pass over the AI apps (<see cref="McpClientReconciler.ClaimName"/>), a
    /// reading of what they hold (<see cref="McpClientStatusCache.ClaimName"/>) and the set-up of the mail server's
    /// runtime, which setup and the add-in can both start.
    /// </summary>
    public static class ProcessClaim
    {
        /// <summary>The claim, or null when another process still holds it after <paramref name="wait"/>.</summary>
        public static IDisposable? Take(string name, TimeSpan wait)
        {
            var mutex = new Mutex(false, name);
            bool owned;
            try
            {
                owned = mutex.WaitOne(wait);
            }
            catch (AbandonedMutexException)
            {
                // A process that held it ended without letting go; the claim is this one's now.
                owned = true;
            }

            if (!owned)
            {
                mutex.Dispose();
                return null;
            }

            return new Held(mutex);
        }

        private sealed class Held : IDisposable
        {
            private Mutex? _mutex;

            public Held(Mutex mutex)
            {
                _mutex = mutex;
            }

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
                    // Not owned by this thread any more; nothing to give back.
                }

                mutex.Dispose();
            }
        }
    }
}
