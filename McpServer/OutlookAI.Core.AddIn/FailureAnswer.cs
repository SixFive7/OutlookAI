// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A failure that says itself what an AI is told of it. Every kind of failure of OutlookAI's own that can end a tool has this, so
    /// that its answer stands with it and nowhere else.
    /// </summary>
    public interface IKnownFailure
    {
        FailureAnswer Answer { get; }
    }

    /// <summary>What an AI is told of a failure beside the failure's own message.</summary>
    public sealed class FailureAnswer
    {
        /// <summary>The outcome of a failure that changed nothing for certain.</summary>
        public const string Unchanged = "unchanged";

        public FailureAnswer(string type, string? advice, string outcome = Unchanged, string? reason = null, int? retryAfterSeconds = null)
        {
            Type = type;
            Advice = advice;
            Outcome = outcome;
            Reason = reason;
            RetryAfterSeconds = retryAfterSeconds;
        }

        /// <summary>The kind of failure, as a word to branch on.</summary>
        public string Type { get; }

        /// <summary>What to do now; null when the message says all of it.</summary>
        public string? Advice { get; }

        /// <summary>Whether what the call asked for took effect: <see cref="Unchanged"/>, <c>applied</c> or <c>unknown</c>.</summary>
        public string Outcome { get; }

        /// <summary>Which of several reasons of this kind it is, as a word to branch on; null when there is but one.</summary>
        public string? Reason { get; }

        /// <summary>When to try again, for a state that passes by itself; null when nobody can say.</summary>
        public int? RetryAfterSeconds { get; }
    }
}
