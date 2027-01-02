// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The valid calls this server held back once, so that the AI app thinks about them before they go through. It
    /// steers an app that did not think of something, and stops nobody. The answer is a
    /// <see cref="HeldBackException"/>, in the words BrowserAI uses too.
    /// <para>
    /// What lets a call through is the code its warning ended with, and nothing else. An app sends equal calls side by
    /// side, or sends one again by itself when the answer was late, so that a call came twice does not show that
    /// anybody read the warning. The code does: it stands nowhere else. It shows no more than that. It is no secret,
    /// and no yes of a person, which for a mail is the <c>confirm_token</c> of <c>send</c>
    /// (<see cref="SendApproval"/>).
    /// </para>
    /// <para>
    /// A call is the tool and the arguments that decide what it does, and for a draft its content too: the key that
    /// each tool makes. It has one code, in memory for as long as the server runs, without a time limit, until it has
    /// gone through. So equal calls side by side get the same one, and after that the next one like it is held back
    /// anew with another.
    /// </para>
    /// <para>
    /// One repeat goes through on a code (<see cref="Attempt"/>). It takes the code when it starts, so that of two side
    /// by side the other is held back, and gives it back when it fails for another reason.
    /// </para>
    /// </summary>
    public sealed class HeldBackOnce
    {
        private readonly Dictionary<string, Hold> _holds = new Dictionary<string, Hold>(StringComparer.Ordinal);

        /// <summary>A call is at work from now until the result is disposed.</summary>
        /// <param name="code">The code it came with, or null.</param>
        /// <param name="caller">
        /// For a call that only reads: cancelled when nobody waits for its answer any more, and then it keeps the code from no repeat. Not for a
        /// change, which Outlook can be at work on after its caller left: that one keeps the code until it is over.
        /// </param>
        public Attempt Begin(string? code, CancellationToken caller = default)
        {
            return new Attempt(this, code, caller);
        }

        /// <summary>What <paramref name="isOver"/> picks is over: no call is held back for it any more, and the next time it is something new.</summary>
        public void Forget(Func<string, bool> isOver)
        {
            lock (_holds)
            {
                foreach (KeyValuePair<string, Hold> held in _holds.ToList())
                {
                    if (held.Value.Because.RemoveWhere(reason => isOver(reason)) > 0 && held.Value.Because.Count == 0)
                    {
                        _holds.Remove(held.Key);
                    }
                }
            }
        }

        /// <summary>
        /// What a call is held back with. One that is held back for more than its caller was told of gets another code, since the code it has
        /// stands below a warning without that. Called under the lock.
        /// </summary>
        private Hold HoldOn(string call, IReadOnlyCollection<string> because)
        {
            if (!_holds.TryGetValue(call, out Hold? hold) || !hold.Because.IsSupersetOf(because))
            {
                _holds[call] = hold = new Hold(because);
            }

            return hold;
        }

        /// <summary>One call at work, which may be the repeat of one that was held back.</summary>
        public sealed class Attempt : IDisposable
        {
            private readonly HeldBackOnce _calls;
            private readonly string? _code;
            private readonly CancellationToken _caller;
            private readonly List<Hold> _took = new List<Hold>();

            internal Attempt(HeldBackOnce calls, string? code, CancellationToken caller)
            {
                _calls = calls;
                _code = code?.Trim();
                _caller = caller;
            }

            private bool KeepsTheCode => !_caller.IsCancellationRequested;

            /// <summary>
            /// The code to hold <paramref name="call"/> back with, or null when it goes on because it came with that code. It can be asked as
            /// often as the work needs.
            /// </summary>
            /// <param name="call">What the call is known by.</param>
            /// <param name="because">What it is held back for, where that can be over or become more: see <see cref="Forget"/>.</param>
            public string? HoldBack(string call, params string[] because)
            {
                lock (_calls._holds)
                {
                    Hold hold = _calls.HoldOn(call, because);
                    if (hold.TakenBy == this)
                    {
                        return null;
                    }

                    if (hold.TakenBy?.KeepsTheCode == true || !string.Equals(_code, hold.Code, StringComparison.Ordinal))
                    {
                        return hold.Code;
                    }

                    hold.TakenBy = this;
                    _took.Add(hold);
                    return null;
                }
            }

            /// <summary>The call did what it was held back from, with a code or for another reason, so its code is used up.</summary>
            public void WentThrough(string call)
            {
                lock (_calls._holds)
                {
                    if (_calls._holds.TryGetValue(call, out Hold? hold) && (hold.TakenBy == this || hold.TakenBy?.KeepsTheCode != true))
                    {
                        _calls._holds.Remove(call);
                    }
                }
            }

            /// <summary>The call is over. A code that it took and that is not used up is there for the next repeat.</summary>
            public void Dispose()
            {
                lock (_calls._holds)
                {
                    foreach (Hold hold in _took.Where(h => h.TakenBy == this))
                    {
                        hold.TakenBy = null;
                    }
                }
            }
        }

        private sealed class Hold
        {
            internal Hold(IEnumerable<string> because)
            {
                Because = new HashSet<string>(because, StringComparer.Ordinal);
            }

            internal string Code { get; } = Hex.NewCode();

            internal HashSet<string> Because { get; }

            internal Attempt? TakenBy { get; set; }
        }
    }

    /// <summary>
    /// A valid call that <see cref="HeldBackOnce"/> held back. The words around the reason are the same for every tool: that
    /// nothing is wrong with the call, and with which code it goes through.
    /// </summary>
    public sealed class HeldBackException : OperationOutcomeException
    {
        /// <summary>The <c>error.type</c> of an answer that holds a call back once. Only a search keeps the type of its other refusals.</summary>
        public const string ErrorType = "HeldBack";

        /// <summary>How every such answer opens.</summary>
        public const string Opening = "Held back once, and the call is valid: ";

        /// <summary>The argument that takes the code, in every tool that holds back.</summary>
        public const string CodeArgument = "held_back_code";

        /// <summary>How an answer that gives a code ends. The code is its last word.</summary>
        public const string Ending =
            "If you meant it, send the same call again with this code in '" + CodeArgument + "', and it will go through: ";

        /// <summary>Creates the answer, in the words of <see cref="Say"/>.</summary>
        public HeldBackException(string notDoneAndWhy, string code)
            : base(Com.MutationOutcome.Unchanged, Say(notDoneAndWhy, code))
        {
        }

        /// <summary>Not a fault: with the code in the message the same call goes through, and the message says so.</summary>
        public override FailureAnswer Answer => new FailureAnswer(ErrorType, null, Outcome);

        /// <summary>The whole answer, for a tool whose refusals have a type of their own.</summary>
        /// <param name="notDoneAndWhy">
        /// What was not done, why, and what to think about first: one or more whole sentences, the first starting small.
        /// </param>
        /// <param name="code">The code that lets the call through.</param>
        /// <param name="whatWillLack">A whole sentence on what the answer will lack once the call goes through, or null.</param>
        public static string Say(string notDoneAndWhy, string code, string? whatWillLack = null)
        {
            return Opening + notDoneAndWhy + (whatWillLack == null ? string.Empty : " " + whatWillLack) + " " + Ending + code;
        }
    }
}
