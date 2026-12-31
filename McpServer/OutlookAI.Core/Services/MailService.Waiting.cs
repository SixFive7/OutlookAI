// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Threading;

using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services.SearchFixes;

namespace OutlookAI.Core.Services
{
    // What comes by itself a search waits for inside the call: no answer says "not ready yet, ask again" of it (the maintainer, 2026-12-28). It holds
    // nothing meanwhile, neither Outlook nor a look beside the searches, and still_running answers for it once the caller has waited long enough.
    public sealed partial class MailService
    {
        /// <summary>The cancellation of the request that is being answered, which ends its waiting. The server sets it.</summary>
        public Func<CancellationToken> RequestToken { get; set; } = () => CancellationToken.None;

        /// <summary>Waits in place of <see cref="FolderLooker.Wait"/>, for a test. False when there is nobody to wait any more.</summary>
        internal Func<TimeSpan, bool>? Pause { get; set; }

        /// <summary>
        /// Does <paramref name="look"/>, and for as long as it refuses because of something that comes by itself in a time that is known
        /// (<see cref="SearchPatience"/>), waits and does all of it anew. What it then gives or refuses is judged on the numbers of that moment.
        /// </summary>
        private T WaitingForWhatComes<T>(Func<T> look)
        {
            SearchPatience patience = new SearchPatience();
            while (true)
            {
                int looksDone = _looker.Done;
                DateTime began = SearchCheckClock();
                try
                {
                    return look();
                }
                catch (Exception refused) when (WaitsOf(refused).Count > 0)
                {
                    if (!(patience.NextPause(WaitsOf(refused), began, SearchCheckClock()) is TimeSpan pause)
                        || !(Pause?.Invoke(pause) ?? _looker.Wait(pause, looksDone, RequestToken())))
                    {
                        throw;
                    }
                }
            }
        }

        private static IReadOnlyList<SearchWait> WaitsOf(Exception refused)
        {
            return (refused as SearchRefusedException)?.Refusal.Waits ?? (refused as SearchFixRefusedException)?.Waits ?? Array.Empty<SearchWait>();
        }
    }
}
