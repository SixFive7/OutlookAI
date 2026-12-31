// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The arguments a pane request starts Claude Code with, and what the stored model setting means. Pure.
    /// <para>
    /// <b>No tools.</b> A request is a mail in and text out, and part of the mail is somebody else's. So the
    /// run gets no built-in tool and no MCP server: there is nothing the text could talk the model into using,
    /// whatever the person's own Claude Code settings allow. Nothing of the mail is kept either: the run saves no
    /// transcript.
    /// </para>
    /// <para>
    /// <b>No file that the text names.</b> Claude Code replaces <c>@C:/Users/.../notes.txt</c> in a prompt by what that
    /// file holds, <c>@folder/</c> by the names in it, and a picture by the picture, also in a run without tools: any mail
    /// could have had any file of this PC sent along. Two locks, each enough by itself:
    /// CLAUDE_CODE_DISABLE_ATTACHMENTS leaves such words as they are, and the denied reads hold should a later Claude Code
    /// drop that switch, or a company's policy, which outranks this line, turn it off. The person's own CLAUDE.md and what
    /// it imports still go along, and so do pictures and documents that a message brings itself. Measured on 2026-12-28
    /// with every Claude Code at hand that takes this line, 2.0.76 to 2.1.358; an older one stops at
    /// <c>--no-session-persistence</c>. Nothing else in a prompt made it read, run or fetch anything: a path to another
    /// computer, a web address, <c>!</c>, <c>#</c>, or <c>/</c> on a line of its own.
    /// </para>
    /// <para>
    /// <b>The effort goes in twice.</b> CLAUDE_CODE_EFFORT_LEVEL outranks <c>--effort</c>, and the <c>env</c> block
    /// of the person's settings.json outranks the environment a process is started with (measured on Claude Code
    /// 2.1.358, 2026-12-26). What outranks both is the same variable in <c>--settings</c>, so it goes there too.
    /// </para>
    /// <para>
    /// <b>No shortening.</b> Claude Code puts a summary in the place of a conversation that grows full, and of one that a
    /// request became too large in, and the pictures and files in it are gone then. DISABLE_COMPACT switches that off, and
    /// a full conversation ends with an error instead (measured on 2.1.358 against a stand-in for the API, 2026-12-28).
    /// </para>
    /// <para>
    /// <b>The messages and the events.</b> Each message is a JSON document on a line of stdin, which is how it can hold
    /// pictures and files, and how one can follow another. <c>stream-json</c> with partial messages on the way back is what
    /// tells a request that works from one that hangs: without the partial messages the API's keep-alives and the first byte
    /// are not passed on.
    /// </para>
    /// </summary>
    public static class ClaudeCommand
    {
        /// <summary>The model when the person chose none: the newest Opus, by its alias, so it follows new versions.</summary>
        public const string DefaultModel = "opus";

        /// <summary>
        /// What is stored for "let Claude Code decide". Not a model id by <see cref="ModelCatalog.IsWellFormedModelId"/>,
        /// on purpose: an OutlookAI from before 2026-12-26 reads it as no value at all, which meant the same thing.
        /// </summary>
        public const string ClaudeCodeDecides = "(claude-code)";

        /// <summary>The effort of every request.</summary>
        public const string Effort = "max";

        /// <summary>The settings of a run, which outrank the person's own.</summary>
        private const string Settings =
            "{\"env\":{\"CLAUDE_CODE_EFFORT_LEVEL\":\"" + Effort + "\",\"CLAUDE_CODE_DISABLE_ATTACHMENTS\":\"1\",\"DISABLE_COMPACT\":\"1\"},"
            + "\"permissions\":{\"deny\":[\"Read(//**)\",\"Read(~/**)\",\"Read(/**)\",\"Read(**)\"]}}";

        /// <summary>
        /// The options a request can do without, each with its value. The effort is asked for in <c>--settings</c> too,
        /// and with no tools there is nothing to take a second turn for. <c>--max-turns</c> is here because Claude Code
        /// 2.1.358 takes it and no longer names it in its help, and it updates itself: one that dropped it would
        /// otherwise end every request.
        /// </summary>
        private static readonly string[][] Dispensable =
        {
            new[] { "--max-turns", "1" },
            new[] { "--effort", Effort },
        };

        /// <summary>
        /// The model a request asks for, from the stored setting: the default when nothing usable is stored, null -
        /// no <c>--model</c> - for <see cref="ClaudeCodeDecides"/>, else the id itself.
        /// </summary>
        public static string? ModelToSend(string? stored)
        {
            if (string.Equals(stored == null ? null : stored.Trim(), ClaudeCodeDecides, StringComparison.OrdinalIgnoreCase))
                return null;
            return ModelCatalog.IsWellFormedModelId(stored) ? stored!.Trim() : DefaultModel;
        }

        /// <summary>Every argument of a request, in order.</summary>
        /// <param name="model">The model, or null for none; an id that is not well formed is refused.</param>
        /// <param name="without">The options this Claude Code said it does not know (<see cref="MayRunWithout"/>), or null.</param>
        public static IReadOnlyList<string> Arguments(string? model, ICollection<string>? without = null)
        {
            if (model != null && !ModelCatalog.IsWellFormedModelId(model))
                throw new ArgumentException("Not a model id.", nameof(model));

            var arguments = new List<string>
            {
                "-p",
                "--input-format", "stream-json",
                "--output-format", "stream-json", "--verbose", "--include-partial-messages",
                "--tools", "",
                "--strict-mcp-config",
                "--no-session-persistence",
                "--settings", Settings,
            };
            foreach (string[] option in Dispensable)
            {
                if (without == null || !without.Contains(option[0]))
                    arguments.AddRange(option);
            }

            if (model != null)
            {
                arguments.Add("--model");
                arguments.Add(model);
            }

            return arguments;
        }

        /// <summary>
        /// The option Claude Code said it does not know - an older one than OutlookAI was written for ends at once,
        /// with "error: unknown option '--x'" on stderr - or null.
        /// </summary>
        public static string? UnknownOption(string? stderr)
        {
            const string said = "unknown option '";
            if (stderr == null)
                return null;
            int at = stderr.IndexOf(said, StringComparison.OrdinalIgnoreCase);
            if (at < 0)
                return null;
            int start = at + said.Length;
            int end = stderr.IndexOf('\'', start);
            return end > start ? stderr.Substring(start, end - start) : null;
        }

        /// <summary>
        /// Whether a request may run again without the option Claude Code does not know. Without any but these two the run
        /// would have tools, servers or a transcript, or its events could not be read, so it is refused instead.
        /// </summary>
        public static bool MayRunWithout(string? unknownOption)
        {
            foreach (string[] option in Dispensable)
            {
                if (string.Equals(unknownOption, option[0], StringComparison.Ordinal))
                    return true;
            }

            return false;
        }
    }
}
