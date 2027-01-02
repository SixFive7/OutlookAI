// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What kind of trouble left a request without an answer, for whoever may ask again.</summary>
    public enum ClaudeTrouble
    {
        /// <summary>None: it answered, or it was stopped.</summary>
        None,

        /// <summary>What it was given is more than Claude takes at once.</summary>
        TooMuch,

        /// <summary>Anthropic refused what it was given, for another reason than its size.</summary>
        Refused,

        /// <summary>
        /// It may lie in what the conversation holds, or Claude Code has gone: a new one that gets everything may do.
        /// </summary>
        Conversation,

        /// <summary>Anything a new conversation does not change: the sign-in, a limit, the service, a refusal, silence.</summary>
        Other,
    }

    /// <summary>What a pane request came to.</summary>
    public sealed class ClaudeRun
    {
        internal ClaudeRun(ClaudeAnswer answer, bool stopped, string? modelNotice, string error, ClaudeTrouble trouble, string? removedMedia)
        {
            Answer = answer;
            Stopped = stopped;
            ModelNotice = modelNotice;
            Error = error;
            Trouble = trouble;
            RemovedMedia = removedMedia;
        }

        internal static ClaudeRun Failed(string words, string error = "", ClaudeTrouble trouble = ClaudeTrouble.Other)
        {
            return new ClaudeRun(ClaudeAnswer.Failed(words), false, null, error, trouble, null);
        }

        internal static ClaudeRun StoppedByCaller(string error = "")
        {
            return new ClaudeRun(ClaudeAnswer.Failed(ClaudeProgressText.Stopped), true, null, error, ClaudeTrouble.None, null);
        }

        /// <summary>The text, or the words for the person.</summary>
        public ClaudeAnswer Answer { get; }

        public bool Stopped { get; }

        /// <summary>What Claude Code said about using another model, or null.</summary>
        internal string? ModelNotice { get; }

        /// <summary>
        /// The words for the person when Claude Code had trouble with the model this was asked of, or null. It does not fail on one
        /// it cannot serve: it prints a warning on stderr, answers with its own default and exits 0, so the person would never
        /// learn that another model answered than the one they chose. The request worked, so it is no error.
        /// </summary>
        public string? ModelWarning { get; private set; }

        /// <summary>What Claude Code wrote to stderr, the first <see cref="ClaudeRunning.ErrorKept"/> characters of it.</summary>
        public string Error { get; }

        public ClaudeTrouble Trouble { get; }

        /// <summary>
        /// "document" or "image" when Claude Code took a file out of the request because Anthropic refused it, and went
        /// on without; else null. It drops every other file of that message too from the next request on (seen with
        /// 2.1.358), so such a conversation has ended.
        /// </summary>
        public string? RemovedMedia { get; }

        /// <summary>What the person has to know about a file that Claude could not read, or null.</summary>
        public string? FileNotice { get; private set; }

        internal ClaudeRun WithFileNotice(string notice)
        {
            return new ClaudeRun(Answer, Stopped, ModelNotice, Error, Trouble, RemovedMedia) { FileNotice = notice, ModelWarning = ModelWarning };
        }

        /// <param name="model">The model it was asked of, or null when Claude Code decided.</param>
        internal ClaudeRun AskedOf(string? model)
        {
            string? warning = ModelNotice ?? WarningIn(Error);
            if (warning != null)
            {
                // "May have", because which model answered is not known here.
                ModelWarning = (model == null
                        ? "Claude Code reported a problem with the model it was set to use"
                        : "Claude Code reported a problem with the model OutlookAI asked for (" + model + ")")
                    + ", so this answer may have come from a different one. It said: " + warning;
            }

            return this;
        }

        /// <summary>
        /// The first line of stderr with the word "model". Claude Code's wording is not documented, so a closer pattern could stop
        /// matching without a sign. A run that succeeds prints nothing on stderr as a rule.
        /// </summary>
        private static string? WarningIn(string stderr)
        {
            foreach (string line in stderr.Split('\n'))
            {
                if (line.IndexOf("model", StringComparison.OrdinalIgnoreCase) >= 0)
                    return ClaudeFailure.Cut(line.Trim());
            }

            return null;
        }
    }
}
