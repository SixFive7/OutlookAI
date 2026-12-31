// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The valid calls this server held back once, so that the AI app thinks about them before they go through.
    /// <para>
    /// Decided by the maintainer 2026-12-28 (277), in his words: <i>"the goal is to steer the ai not hard block it. [...]
    /// It should jsut be instructed to at least think about it. Maybe the same refuse once pattern for sends is also
    /// acceptable here?"</i> The pattern is BrowserAI's, and both use the same words. No flag and no code confirms the
    /// call: the same call sent again goes through.
    /// </para>
    /// <para>
    /// A call is the tool and the arguments that decide what it does, and for a draft its content too. Each is remembered
    /// by itself, in memory for as long as the server runs, without a time limit, until it has gone through. The answer is
    /// a <see cref="HeldBackException"/>.
    /// </para>
    /// <para>
    /// The same call sent twice side by side is held back twice: a repeat counts only when it came in after the answer had
    /// gone out (<see cref="ServedCall"/>), since nobody had read it before.
    /// </para>
    /// </summary>
    public sealed class HeldBackOnce
    {
        // Per call, those that were answered with it. Several, when they came side by side.
        private readonly Dictionary<string, List<ServedCall>> _told = new Dictionary<string, List<ServedCall>>(StringComparer.Ordinal);

        /// <summary>
        /// Whether the AI app was told about <paramref name="call"/> before it sent the one at work now. When not, the caller
        /// must tell it, and it counts as told once that answer has gone out.
        /// </summary>
        public bool WasTold(string call)
        {
            ServedCall? served = ServedCall.Current;
            ServedCall now = served ?? new ServedCall();
            lock (_told)
            {
                if (!_told.TryGetValue(call, out List<ServedCall>? told))
                {
                    _told[call] = told = new List<ServedCall>();
                }

                if (told.Exists(now.CameInAfterTheAnswerTo))
                {
                    return true;
                }

                told.Add(now);
            }

            if (served == null)
            {
                now.Answered();
            }

            return false;
        }

        /// <summary>
        /// The call did what it was held back from, so the next one like it is held back anew. A repeat that failed for
        /// another reason has not gone through and is not held back again.
        /// </summary>
        public void WentThrough(string call)
        {
            lock (_told)
            {
                _told.Remove(call);
            }
        }

        /// <summary>Forgets every call that <paramref name="heldBackFor"/> picks, because what it was held back for is over.</summary>
        public void Forget(Func<string, bool> heldBackFor)
        {
            lock (_told)
            {
                foreach (string call in _told.Keys.Where(heldBackFor).ToList())
                {
                    _told.Remove(call);
                }
            }
        }
    }

    /// <summary>
    /// A valid call that <see cref="HeldBackOnce"/> held back. The words around the reason are the same for every tool: that
    /// nothing is wrong with the call, and that the same call goes through.
    /// </summary>
    public sealed class HeldBackException : OperationOutcomeException
    {
        /// <summary>The <c>error.type</c> of an answer that holds a call back once. Only a search keeps the type of its other refusals.</summary>
        public const string ErrorType = "HeldBack";

        /// <summary>How every such answer opens.</summary>
        public const string Opening = "Held back once, and the call is valid: ";

        /// <summary>Creates the answer, in the words of <see cref="Say"/>.</summary>
        public HeldBackException(string notDoneAndWhy, string? whatWillLack = null)
            : base(Com.MutationOutcome.Unchanged, Say(notDoneAndWhy, whatWillLack))
        {
        }

        /// <summary>The whole answer, for a tool whose refusals have a type of their own.</summary>
        /// <param name="notDoneAndWhy">
        /// What was not done, why, and what to think about first: one or more whole sentences, the first starting small.
        /// </param>
        /// <param name="whatWillLack">A whole sentence on what the answer will lack once the call goes through, or null.</param>
        public static string Say(string notDoneAndWhy, string? whatWillLack = null)
        {
            return Opening + notDoneAndWhy + (whatWillLack == null ? string.Empty : " " + whatWillLack)
                + " If you meant it, send exactly the same call again and it will go through.";
        }
    }
}
