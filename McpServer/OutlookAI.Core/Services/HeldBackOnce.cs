using System;
using System.Collections.Concurrent;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The valid calls this server held back once, so that the AI app thinks about them before they go through.
    /// <para>
    /// Decided by the maintainer 2026-12-28 (277), in his words: <i>"the goal is to steer the ai not hard block it. [...]
    /// It should jsut be instructed to at least think about it. Maybe the same refuse once pattern for sends is also
    /// acceptable here?"</i> The pattern is BrowserAI's. No flag and no code confirms the call: the same call made again
    /// goes through.
    /// </para>
    /// <para>
    /// Kept in memory for as long as the server runs, without a time limit. The answer is a <see cref="HeldBackException"/>.
    /// </para>
    /// </summary>
    public sealed class HeldBackOnce
    {
        private readonly ConcurrentDictionary<string, string> _told = new ConcurrentDictionary<string, string>(StringComparer.Ordinal);

        /// <summary>
        /// Whether the AI app was told of this before: the last time <paramref name="key"/> came by, what was asked was
        /// <paramref name="asked"/> too. When not, it counts as told from now on, so the caller must tell it.
        /// </summary>
        /// <param name="key">What the call is about, the tool included: one draft, one search.</param>
        /// <param name="asked">What was asked of it. Something else is held back anew.</param>
        public bool WasTold(string key, string asked)
        {
            bool told = _told.TryGetValue(key, out string? before) && string.Equals(before, asked, StringComparison.Ordinal);
            _told[key] = asked;
            return told;
        }
    }

    /// <summary>
    /// A valid call that <see cref="HeldBackOnce"/> held back. The words around the reason are the same for every tool: that
    /// nothing is wrong with the call, and that the same call goes through.
    /// </summary>
    public sealed class HeldBackException : OperationOutcomeException
    {
        /// <summary>Creates the answer.</summary>
        /// <param name="notDoneAndWhy">
        /// What was not done, why, and what to think about first: one or more whole sentences, the first starting small.
        /// </param>
        public HeldBackException(string notDoneAndWhy)
            : base(
                Com.MutationOutcome.Unchanged,
                "Held back once, and the call is valid: " + notDoneAndWhy
                + " If it is right, make exactly the same call again: it goes through.")
        {
        }
    }
}
