using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The task pane's agreement with the AI about what text cannot hold: how its request explains the markers in a draft,
    /// and what an answer asks for with them. Nothing goes by accident: a marker the answer leaves out stays in the draft,
    /// and one goes only when the answer says so in so many words.
    /// </summary>
    public sealed class DraftAnswer
    {
        private static readonly Regex Removal = new Regex(
            @"\[\[\s*remove\s+(?<name>(picture|object|chart|drawing|table):\d+)[^\]]*\]\]", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase,
            TimeSpan.FromSeconds(5));

        private static readonly Regex AloneOnItsLine = new Regex(
            @"(?m)^[ \t]*" + Removal + @"[ \t]*(\r?\n|\z)", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));

        private readonly IReadOnlyList<string> _asRead;

        private DraftAnswer(string text, IReadOnlyList<string> remove, IReadOnlyList<string> asRead)
        {
            Text = text;
            Remove = remove;
            _asRead = asRead;
        }

        /// <summary>The text for the draft, without the removals.</summary>
        public string Text { get; }

        /// <summary>What the answer takes out, each as <c>picture:1</c>.</summary>
        public IReadOnlyList<string> Remove { get; }

        /// <summary>
        /// The write the answer asks for. A name that fits nothing in the draft is passed over: the AI miscounting is no
        /// reason to withhold its text. And nothing goes when somebody put a picture or a table in the draft, or took one
        /// out, while the AI was at work, because the numbers may then be other things'.
        /// </summary>
        public DraftWriteOptions Options => new DraftWriteOptions(Remove, Array.Empty<string>(), _asRead);

        /// <summary>
        /// Reads an answer to a request that carried <paramref name="sent"/>: the draft, or the part of it that was selected.
        /// </summary>
        public static DraftAnswer Read(string? answer, string? sent)
        {
            string text = answer ?? string.Empty;
            List<string> remove = Removal.Matches(text).Cast<Match>().Select(m => m.Groups["name"].Value.ToLowerInvariant()).Distinct().ToList();
            return new DraftAnswer(
                remove.Count == 0 ? text : Removal.Replace(AloneOnItsLine.Replace(text, string.Empty), string.Empty), remove,
                ObjectTokens.Any.Matches(sent ?? string.Empty).Cast<Match>().Select(m => m.Value).ToList());
        }

        /// <summary>
        /// What a request says about the markers in the draft it carries; empty when <paramref name="draftText"/> has none.
        /// </summary>
        public static string Rules(string? draftText)
        {
            if (string.IsNullOrEmpty(draftText) || !ObjectTokens.Any.IsMatch(draftText!))
            {
                return string.Empty;
            }

            return string.Join(
                "\r\n",
                "The draft holds things that are not text. Each stands in it as a marker in double square brackets: [[picture:1]] is a "
                + "picture, [[object:2]] an Office object, [[chart:3]] a chart, [[drawing:4]] a drawing, and [[table:5 holding: a | b / c | d]] "
                + "a table with the text of its cells. They stay where they are, and your text is written around them:",
                "- Repeat each marker once, in the draft's own order, at the place your text goes around it. What follows the number may be left out.",
                "- Do not write a table's cells out as text, and do not describe what a marker stands for.",
                "- To take one out, because the request asks for that or because it no longer belongs in the mail, write [[remove picture:1]] "
                + "instead of its marker, with its own kind and number. The user is told what you took out.");
        }

        /// <summary>The pane's word that an answer is in the draft, with what it took out.</summary>
        public static string Done(DraftWriteReport report)
        {
            return report.Removed.Count == 0
                ? "Done!"
                : "Done. The AI took " + ObjectTokens.Describe(report.Removed) + " out of your draft; Ctrl+Z brings "
                + (report.Removed.Count == 1 ? "it" : "them") + " back.";
        }
    }
}
