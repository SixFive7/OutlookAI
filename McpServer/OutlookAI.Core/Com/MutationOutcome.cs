// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Says whether an operation took effect: three values, and the sentences that go with them. It goes by
    /// <see cref="ComSessionOperations"/>, where an operation that nobody classified counts as a change: the mistake is
    /// then "look before you repeat it" and never "nothing happened".
    /// <para>
    /// Only the opening sentence is here. What to do next differs per tool (after a send look in the Outbox, after a new
    /// draft in Drafts), so each caller adds its own.
    /// </para>
    /// </summary>
    public static class MutationOutcome
    {
        /// <summary>
        /// The mail is exactly as it was. Said only where the code proves it: a read, or a refusal before the first write.
        /// </summary>
        public const string Unchanged = AddIn.FailureAnswer.Unchanged;

        /// <summary>
        /// The change was made and stands, although the call is reported as a failure: a move whose audit line could not be
        /// written, or an answer too large to return.
        /// </summary>
        public const string Applied = "applied";

        /// <summary>Nobody can say whether it took effect.</summary>
        public const string Unknown = "unknown";

        /// <summary>
        /// The outcome of an operation that did not answer: it was ended, or Outlook refused it half way.
        /// </summary>
        public static string ForInterrupted(string? operationName)
        {
            return ComSessionOperations.IsRetryable(operationName) ? Unchanged : Unknown;
        }

        /// <summary>
        /// The outcome of an operation that ran to its end while the caller is told of a failure after it.
        /// </summary>
        public static string ForCompleted(string? operationName)
        {
            return ComSessionOperations.IsRetryable(operationName) ? Unchanged : Applied;
        }

        /// <summary>The opening sentence for an operation that did not answer. The caller adds what to do next.</summary>
        public static string DescribeInterrupted(string? operationName)
        {
            return ComSessionOperations.IsRetryable(operationName)
                ? string.Format(
                    CultureInfo.InvariantCulture,
                    "'{0}' only READS, so nothing was changed by it.",
                    Name(operationName))
                : string.Format(
                    CultureInfo.InvariantCulture,
                    "'{0}' CHANGES something and it did not answer, so whether it took effect is UNKNOWN.",
                    Name(operationName));
        }

        /// <summary>
        /// The opening sentence for an operation that ran to its end and whose answer was lost: to repeat it makes the
        /// change twice.
        /// </summary>
        public static string DescribeAnswerLost(string? operationName)
        {
            return ComSessionOperations.IsRetryable(operationName)
                ? string.Format(
                    CultureInfo.InvariantCulture,
                    "'{0}' only READS: it succeeded, nothing was changed, and only the answer was lost.",
                    Name(operationName))
                : string.Format(
                    CultureInfo.InvariantCulture,
                    "'{0}' CHANGES something: the work SUCCEEDED and its effect STANDS - only the answer was lost, "
                    + "so do NOT repeat it.",
                    Name(operationName));
        }

        private static string Name(string? operationName)
        {
            return string.IsNullOrWhiteSpace(operationName) ? "the operation" : operationName!;
        }
    }
}
