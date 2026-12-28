using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What Claude Code prints with <c>--output-format stream-json</c>, one JSON document a line, read as it comes. Every
    /// line is a sign of life; only the last document, <c>"type":"result"</c>, is the answer. The assistant's own
    /// documents are never taken for it: they also carry "API Error: ..." and text the model withdrew. Pure, and not
    /// thread-safe: one reader feeds it.
    /// </summary>
    public sealed class ClaudeStream
    {
        private const int RawKept = 500;

        private readonly StringBuilder _raw = new StringBuilder();
        private object? _result;
        private bool _tryingAgain;
        private bool _shortened;
        private bool _wroteText;
        private bool _cutOff;

        /// <summary>What Claude Code is doing, in a few words, or null.</summary>
        public string? Detail { get; private set; }

        /// <summary>What Claude Code said about answering with another model than the one asked for, or null.</summary>
        public string? ModelNotice { get; private set; }

        /// <summary>
        /// "document" or "image" when Claude Code said that Anthropic refused one and that it took it out, else null. It
        /// says so in a document that looks like an answer of the assistant's, and the result that follows is a success.
        /// </summary>
        public string? RemovedMedia { get; private set; }

        /// <summary>Whether the result document has come.</summary>
        public bool HasResult
        {
            get { return _result != null; }
        }

        /// <summary>Takes one line, whatever is in it: one that cannot be read is kept as it came.</summary>
        public void Read(string? line)
        {
            if (string.IsNullOrWhiteSpace(line))
                return;

            try
            {
                ReadDocument(JsonTree.Parse(line!));
            }
            catch (Exception)
            {
                // Not a document: a hook or an old version printed it. Kept for the message when no answer comes.
                Keep(_raw, line!, RawKept);
            }
        }

        /// <summary>Adds a line to what is kept of a text, as far as there is room for it.</summary>
        internal static void Keep(StringBuilder kept, string line, int most)
        {
            int room = most - kept.Length;
            if (room > 0)
                kept.Append(line, 0, Math.Min(line.Length, room)).Append('\n');
        }

        private void ReadDocument(object? document)
        {
            switch (JsonTree.Text(document, "type"))
            {
                case "result":
                    _result = document;
                    break;
                case "system":
                    ReadSystem(document);
                    break;
                case "stream_event":
                    _tryingAgain = false;
                    ReadEvent(document);
                    break;
                case "assistant":
                    if (JsonTree.Text(document, "api_error") == "media_removed")
                        RemovedMedia = JsonTree.Text(JsonTree.Member(document, "api_error_params"), "media") ?? "document";
                    break;
            }
        }

        /// <summary>
        /// The answer, or why there is none. Every rule the pane has had since it read one JSON document stands: a run
        /// Claude Code marks as failed is never an answer, whatever its exit code - its text would otherwise go into the
        /// mail - and neither is an empty one, which would empty the draft.
        /// </summary>
        public ClaudeAnswer Answer(string? stderr, int? exitCode)
        {
            if (_result == null)
                return ClaudeAnswer.Failed(ClaudeFailure.WithoutResult(stderr, exitCode, _raw.ToString()));
            if (Failed(exitCode))
                return ClaudeAnswer.Failed(ClaudeFailure.OfResult(JsonTree.Text(_result, "subtype"), ResultText, stderr));
            if (string.Equals(JsonTree.Text(_result, "stop_reason"), "refusal", StringComparison.Ordinal))
                return ClaudeAnswer.Failed("Claude declined this request, so your draft stays as you have it.");
            if (_cutOff)
                return ClaudeAnswer.Failed("Claude's answer was too long and came back incomplete, so your draft stays as you have it. Please try again, or ask for a shorter text.");
            if (string.IsNullOrWhiteSpace(ResultText))
                return ClaudeAnswer.Failed("Claude returned an empty answer, so your draft stays as you have it. Please try again.");
            return ClaudeAnswer.Of(ResultText!);
        }

        /// <summary>
        /// What kind of trouble left it without an answer, by the kind of error Claude Code names in its result (2.1.358). A
        /// conversation it shortened counts as one that cannot go on, also with an answer: a summary took the place of the
        /// files. OutlookAI switches that off (<see cref="ClaudeCommand"/>), so this is for a version that does it anyway.
        /// </summary>
        public ClaudeTrouble Trouble(int? exitCode)
        {
            if (_shortened)
                return ClaudeTrouble.Conversation;
            if (_result == null)
                return ClaudeTrouble.Conversation;
            if (!Failed(exitCode))
                return Answer(null, exitCode).Text == null ? ClaudeTrouble.Other : ClaudeTrouble.None;

            int? status = JsonTree.Integer(_result, "api_error_status");
            switch (JsonTree.Text(_result, "api_error"))
            {
                case "prompt_too_long":
                case "request_too_large":
                case "pdf_too_large":
                    return ClaudeTrouble.TooMuch;
                case "pdf_invalid":
                case "pdf_password_protected":
                    return ClaudeTrouble.Refused;
            }

            if (status == 413)
                return ClaudeTrouble.TooMuch;
            if (status == 400)
                return ClaudeTrouble.Refused;
            bool service = _tryingAgain || status == 401 || status == 403 || status == 429 || status >= 500 || ClaudeFailure.IsAboutSigningIn(ResultText);
            return service ? ClaudeTrouble.Other : ClaudeTrouble.Conversation;
        }

        private string? ResultText
        {
            get { return JsonTree.Text(_result, "result") ?? JsonTree.Text(_result, "text"); }
        }

        private bool Failed(int? exitCode)
        {
            string? subtype = JsonTree.Text(_result, "subtype");
            return (JsonTree.Member(_result, "is_error") is bool isError && isError)
                || (subtype != null && subtype.StartsWith("error", StringComparison.Ordinal))
                || (exitCode.HasValue && exitCode.Value != 0 && !string.Equals(JsonTree.Text(_result, "stop_reason"), "refusal", StringComparison.Ordinal));
        }

        private void ReadSystem(object? document)
        {
            switch (JsonTree.Text(document, "subtype"))
            {
                case "status":
                    Detail = "waiting for Claude";
                    break;
                case "compact_boundary":
                    _shortened = true;
                    break;
                case "api_retry":
                    _tryingAgain = true;
                    int? attempt = JsonTree.Integer(document, "attempt");
                    int? most = JsonTree.Integer(document, "max_retries");
                    Detail = "no answer from Claude yet, trying again"
                        + (attempt.HasValue && most.HasValue
                            ? ", " + attempt.Value.ToString(CultureInfo.InvariantCulture) + " of " + most.Value.ToString(CultureInfo.InvariantCulture)
                            : "");
                    break;
                case "thinking_tokens":
                    Detail = "thinking";
                    break;
                case "model_fallback":
                    ModelNotice = JsonTree.Text(document, "content");
                    break;
            }
        }

        private void ReadEvent(object? document)
        {
            object? item = JsonTree.Member(document, "event");
            object? delta = JsonTree.Member(item, "delta");

            // A subagent's events name the call that started it; only the answer's own messages can cut the answer off.
            bool own = JsonTree.Member(document, "parent_tool_use_id") == null;
            switch (JsonTree.Text(item, "type"))
            {
                case "message_start":
                    if (own)
                        _wroteText = false;
                    break;
                case "content_block_start":
                    switch (JsonTree.Text(JsonTree.Member(item, "content_block"), "type"))
                    {
                        case "thinking":
                            Detail = "thinking";
                            break;
                        case "text":
                            Detail = "writing";
                            break;
                    }

                    break;
                case "content_block_delta":
                    if (own && !string.IsNullOrWhiteSpace(JsonTree.Text(delta, "text")))
                        _wroteText = true;
                    break;
                case "message_delta":
                    // The API stopped at the limit on one message. Claude Code then asks for the rest, and its result holds
                    // only the last message, marked as a success (measured on 2.1.358, 2026-12-28). A message that was
                    // still thinking loses nothing: the whole text comes in the next one.
                    if (own && _wroteText && JsonTree.Text(delta, "stop_reason") == "max_tokens")
                        _cutOff = true;
                    break;
            }
        }
    }

    /// <summary>What a request came to: the text for the mail, or the words for the person.</summary>
    public sealed class ClaudeAnswer
    {
        private ClaudeAnswer(string? text, string? error)
        {
            Text = text;
            Error = error;
        }

        /// <summary>The answer; null when there is none.</summary>
        public string? Text { get; }

        /// <summary>Why there is none; null when there is one.</summary>
        public string? Error { get; }

        /// <summary>An answer.</summary>
        public static ClaudeAnswer Of(string text)
        {
            return new ClaudeAnswer(text, null);
        }

        /// <summary>No answer.</summary>
        public static ClaudeAnswer Failed(string error)
        {
            return new ClaudeAnswer(null, error);
        }
    }

    /// <summary>Claude Code's failures in the person's terms. Pure.</summary>
    public static class ClaudeFailure
    {
        private const int Excerpt = 300;

        /// <summary>How to install Claude Code and sign in.</summary>
        public const string InstallInstructions =
            "Install it by running this in PowerShell:\n" +
            "  irm https://claude.ai/install.ps1 | iex\n\n" +
            "Then sign in by running:\n" +
            "  claude\n\n" +
            "Then try again.";

        private static readonly string[] SignInWords =
        {
            "unauthorized", "not logged in", "auth required", "not authenticated", "please login", "please run /login",
            "authentication failed", "api key", "invalid key",
        };

        /// <summary>Claude Code is not where OutlookAI looks for it.</summary>
        public static string NotInstalled(string path)
        {
            return "Claude Code CLI was not found at " + path + ".\n\n" + InstallInstructions;
        }

        /// <summary>A Claude Code that does not know an option a request cannot do without.</summary>
        public static string TooOld(string option)
        {
            return "Your Claude Code does not know " + option + ", which OutlookAI needs. It is probably too old.\n\n"
                + "Update it by running this in a terminal:\n  claude update\n\nThen try again.";
        }

        /// <summary>A run whose result document says it failed.</summary>
        public static string OfResult(string? subtype, string? detail, string? stderr)
        {
            if (subtype == "error_max_turns")
                return "Claude stopped before finishing (turn limit reached). Please simplify or rephrase the request and try again.";
            if (ContainsAny(detail, SignInWords))
                return NotSignedIn;
            if (!string.IsNullOrWhiteSpace(detail))
                return "Claude could not complete the request: " + Cut(detail!.Trim());
            if (!string.IsNullOrWhiteSpace(stderr))
                return OfStderr(stderr!);
            return string.IsNullOrWhiteSpace(subtype)
                ? "Claude could not complete the request."
                : "Claude could not complete the request (" + subtype + ").";
        }

        /// <summary>A run that ended without a result document.</summary>
        public static string WithoutResult(string? stderr, int? exitCode, string? raw)
        {
            if (!string.IsNullOrWhiteSpace(stderr))
                return OfStderr(stderr!);
            if (exitCode.HasValue && exitCode.Value != 0)
                return "Claude Code exited with code " + exitCode.Value.ToString(CultureInfo.InvariantCulture) + ".";
            if (!string.IsNullOrWhiteSpace(raw))
                return "Could not read Claude's response. Raw output:\n" + raw!.Trim();
            return "Claude returned an empty response.";
        }

        /// <summary>The start of a text that is too long to show.</summary>
        public static string Cut(string text)
        {
            return text.Length <= Excerpt ? text : text.Substring(0, Excerpt) + "...";
        }

        /// <summary>Whether a failure is about the sign-in.</summary>
        internal static bool IsAboutSigningIn(string? text)
        {
            return ContainsAny(text, SignInWords);
        }

        private const string NotSignedIn =
            "Claude Code is not authenticated.\n\n" +
            "Run this command in a terminal:\n" +
            "  claude\n\n" +
            "Then sign in with your Claude subscription in the browser and try again.";

        private static string OfStderr(string stderr)
        {
            if (stderr.IndexOf("node", StringComparison.OrdinalIgnoreCase) >= 0
                && (ContainsAny(stderr, new[] { "not recognized", "not found" })))
                return "Node.js is required for Claude Code CLI but was not found.\n\n" +
                       "Install Node.js from https://nodejs.org\n\n" +
                       "Then restart Outlook.";
            if (ContainsAny(stderr, SignInWords))
                return NotSignedIn;
            if (ContainsAny(stderr, new[] { "rate limit", "too many" }))
                return "Rate limit reached. Please wait a moment and try again.";
            if (ContainsAny(stderr, new[] { "overloaded", "capacity" }))
                return "Claude is currently overloaded. Please try again in a moment.";
            return "Claude Code error: " + Cut(stderr.Trim());
        }

        private static bool ContainsAny(string? text, IEnumerable<string> words)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;
            foreach (string word in words)
            {
                if (text!.IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0)
                    return true;
            }

            return false;
        }
    }
}
