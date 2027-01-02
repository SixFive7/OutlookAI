// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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

        /// <summary>Whether the caller stopped it.</summary>
        public bool Stopped { get; }

        /// <summary>What Claude Code said about using another model, or null.</summary>
        public string? ModelNotice { get; }

        /// <summary>What Claude Code wrote to stderr, the first <see cref="ClaudeRunning.ErrorKept"/> characters of it.</summary>
        public string Error { get; }

        /// <summary>What kind of trouble left it without an answer.</summary>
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
            return new ClaudeRun(Answer, Stopped, ModelNotice, Error, Trouble, RemovedMedia) { FileNotice = notice };
        }
    }
}
