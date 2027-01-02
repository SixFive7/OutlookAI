// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The task pane's agreement with the AI about what text cannot hold: how its request explains the format
    /// (<see cref="DraftMarkdown"/>) and the markers in a draft, and what an answer asks for with them. Nothing goes by
    /// accident: a marker the answer leaves out stays in the draft, and one goes only when the answer says so in so many words.
    /// </summary>
    public sealed class DraftAnswer
    {
        private static readonly Regex Removal = new Regex(
            @"\[\[\s*remove\s+(?<name>(" + ObjectTokens.Words + @"):\d+)[^\]]*\]\]",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));

        private static readonly Regex AloneOnItsLine = new Regex(
            @"(?m)^[ \t]*" + Removal + @"[ \t]*(\r?\n|\z)", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));

        private static readonly Regex MarkerAloneOnItsLine = new Regex(
            @"(?m)^[ \t]*" + ObjectTokens.Any + @"[ \t]*(\r?\n|\z)", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex Link = new Regex(
            DraftMarkdown.LinkEnd, RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));

        /// <summary>The title an answer gives the mail (<see cref="DraftTitle.Append"/>): alone on its line, and to the line's last brackets.</summary>
        private static readonly Regex TitleLine = new Regex(
            @"(?m)^[ \t]*\[\[[ \t]*(?:title|subject)[ \t]*:(?<title>[^\r\n]*)\]\][ \t]*(?:\r?\n|\z)(?:[ \t]*\r?\n)?",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));

        private readonly IReadOnlyList<string> _asRead;
        private readonly bool _startsOver;

        private DraftAnswer(string text, string? title, IReadOnlyList<string> remove, IReadOnlyList<string> asRead, bool startsOver)
        {
            Text = text;
            Title = title;
            Remove = remove;
            _asRead = asRead;
            _startsOver = startsOver;
        }

        /// <summary>The text for the draft, without the removals and the title.</summary>
        public string Text { get; }

        /// <summary>The title the answer gives the mail; null when it leaves the one that is there.</summary>
        public string? Title { get; }

        /// <summary>
        /// Whether the answer is a title and nothing else, which is what a request about the title alone can bring: the text
        /// then stays as it is, and is not taken for an empty one.
        /// </summary>
        public bool IsTitleAlone => Title != null && Remove.Count == 0 && string.IsNullOrWhiteSpace(Text);

        /// <summary>What the answer takes out, each as <c>picture:1</c>.</summary>
        public IReadOnlyList<string> Remove { get; }

        /// <summary>
        /// The write the answer asks for. A name that fits nothing in the draft is passed over: the AI miscounting is no
        /// reason to withhold its text. And nothing goes when somebody put a picture or a table in the draft, or took one
        /// out, while the AI was at work, because the numbers may then be other things'.
        /// </summary>
        public DraftWriteOptions Options => _startsOver
            ? DraftWriteOptions.StartOver(_asRead.Where(t => !Remove.Contains(NameOf(t))), Remove)
            : new DraftWriteOptions(Remove, Array.Empty<string>(), _asRead);

        /// <summary>
        /// Puts the answer in the draft of <paramref name="document"/>: in the place of <paramref name="selection"/>, or without
        /// one in the place of all the text above the signature and the quoted mail. One undo step, taken back when it fails.
        /// <para>
        /// A request to take a picture out can bring the line that does so and no text. The text then stays as it is. Only a new
        /// draft has none to keep, and is refused.
        /// </para>
        /// </summary>
        public (bool Written, string? Error) PutIn(object document, DraftSelection? selection, out DraftWriteReport report)
        {
            string text = Text;
            if (Remove.Count > 0 && string.IsNullOrWhiteSpace(text))
            {
                report = DraftWriteReport.Nothing;
                if (_startsOver)
                    return (false, "Claude wrote no text");
                try
                {
                    text = WithoutWhatGoes(selection?.Text ?? ComposeDocument.ReadDraftText(document));
                }
                catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                {
                    return (false, ComObjects.DescribeFailure(ex));
                }
            }

            return selection != null
                ? selection.Replace(document, text, Options, out report)
                : ComposeDocument.WriteDraftText(document, text, DraftTextLayout.Paragraphs, Options, out report);
        }

        /// <summary>The text of a draft without the markers that the answer takes out, and without the lines they stand on alone.</summary>
        private string WithoutWhatGoes(string draft)
        {
            string Left(Match m) => Remove.Contains(NameOf(m.Value)) ? string.Empty : m.Value;
            return ObjectTokens.Any.Replace(MarkerAloneOnItsLine.Replace(draft, Left), Left);
        }

        /// <summary>
        /// Reads an answer to a request that carried <paramref name="sent"/>: the draft, or the part of it that was selected. A
        /// link to an address that is neither there nor in what the person asked for (<paramref name="request"/>) gets its
        /// address in the text: the quoted mail can have talked the AI into it, and behind other words nobody would see it.
        /// </summary>
        public static DraftAnswer Read(string? answer, string? sent, string? request) =>
            Read(answer, sent, request, startsOver: false);

        /// <summary>
        /// Reads an answer to a request for a new draft. It takes the place of everything the draft held when the button was
        /// pressed, pictures and tables included. <paramref name="sent"/> is what was put in the draft after that, which the
        /// AI was given: that stays, like anything else a person put in, unless the answer takes it out.
        /// </summary>
        public static DraftAnswer ReadNew(string? answer, string? sent, string? request) =>
            Read(answer, sent, request, startsOver: true);

        private static DraftAnswer Read(string? answer, string? sent, string? request, bool startsOver)
        {
            string stood = sent ?? string.Empty;
            string? title = null;

            // A person can write about a title line or a removal in the mail itself: one that was in the draft is text.
            bool IsText(string control) => stood.Contains(control.Trim());
            string withoutTitle = TitleLine.Replace(Shown(answer ?? string.Empty, stood), m =>
            {
                if (IsText(m.Value))
                    return m.Value;
                title = title ?? CleanTitle(m.Groups["title"].Value);
                return string.Empty;
            });
            string known = sent + "\n" + request;
            string text = Link.Replace(withoutTitle, m =>
                Names(known, m.Groups["to"].Value) ? m.Value : m.Value + " (" + m.Groups["to"].Value + ")");
            string Left(Match m) => IsText(m.Value) ? m.Value : string.Empty;
            return new DraftAnswer(
                Removal.Replace(AloneOnItsLine.Replace(text, Left), Left),
                title,
                Removal.Matches(text).Cast<Match>().Where(m => !IsText(m.Value)).Select(m => m.Groups["name"].Value.ToLowerInvariant()).Distinct().ToList(),
                ObjectTokens.Any.Matches(stood).Cast<Match>().Select(m => m.Value).ToList(),
                startsOver);
        }

        /// <summary>
        /// An answer without the characters that a mail does not show: the quoted mail can have talked the AI into writing
        /// something to its sender that the person does not see. A line that stood in the draft is the person's own.
        /// </summary>
        private static string Shown(string answer, string stood)
        {
            string shown = UnseenCharacters.Without(answer);
            return shown.Length == answer.Length
                ? answer
                : string.Join("\n", answer.Split('\n').Select(line => stood.Contains(line.TrimEnd('\r')) ? line : UnseenCharacters.Without(line)));
        }

        /// <summary>A title as a mail can have it, on one line and no longer than Outlook takes; null when nothing is left.</summary>
        private static string? CleanTitle(string title)
        {
            string clean = Regex.Replace(title, @"[\s\p{Cc}]+", " ", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5)).Trim();
            return clean.Length == 0 ? null : TextCut.Start(clean, DraftTitle.LongestTitle).Trim();
        }

        /// <summary>What a removal names the object of <paramref name="token"/> by: <c>picture:1</c>.</summary>
        private static string NameOf(string token)
        {
            Match match = ObjectTokens.Any.Match(token);
            return match.Groups["kind"].Value + ":" + match.Groups["n"].Value;
        }

        /// <summary>
        /// Whether <paramref name="text"/> has the address, as a whole and not as a part of a longer one. A person asks for
        /// www.example.com or anna@example.com; the answer's link has https:// or mailto: before it, or a / behind it.
        /// </summary>
        private static bool Names(string text, string address)
        {
            string bare = Regex.Replace(address, @"^(?:https?://|mailto:)", string.Empty, RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5))
                .TrimEnd('/');
            return Regex.IsMatch(
                text, @"(?<![\w@.%+-])(?<!(?<!/)/)" + Regex.Escape(bare) + @"/?(?![\w@/?#&=%+-]|[.:](?=\w))",
                RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(5));
        }

        /// <summary>
        /// What a request says about the format of the draft it carries and of the answer, and about the markers in it when
        /// <paramref name="draftText"/> has any. With <paramref name="selectedText"/> the answer is for that part of the draft
        /// alone.
        /// </summary>
        public static string Rules(string? draftText, string? selectedText = null)
        {
            string format = string.Join(
                "\r\n",
                "Outlook shows this much Markdown as real formatting, in the draft above and in your answer: **bold**, *italic*, "
                + "[text](https://address), and lines that start with \"- \" or \"1. \" for a list, with four spaces in front for each "
                + "level further in. A backslash before such a mark means it is an ordinary character:",
                "- Repeat each line you do not change exactly, marks included: only what differs is written into the draft, and the rest "
                + "keeps its font, colors and layout.",
                "- Use formatting where the draft or the request calls for it, not for decoration.",
                "- No headings, tables, quotes, rules or code: those would stand in the mail as characters.");
            if (string.IsNullOrEmpty(draftText) || !ObjectTokens.Any.IsMatch(draftText!))
            {
                return format;
            }

            const string MayLeaveOut = "What follows the number may be left out.";
            string repeat = string.IsNullOrWhiteSpace(selectedText)
                ? "- Repeat each marker once, in the draft's own order, at the place your text goes around it. " + MayLeaveOut
                : ObjectTokens.Any.IsMatch(selectedText!)
                ? "- Your answer is for the selected part alone. Repeat each marker that stands in that part once, in its order, at "
                + "the place your text goes around it, and none of the others. " + MayLeaveOut
                : "- Your answer is for the selected part alone, and no marker stands in it. Write none.";
            return format + "\r\n\r\n" + string.Join(
                "\r\n",
                "The draft holds things that are not text. Each stands in it as a marker in double square brackets: [[picture:1 320x200]] is "
                + "a picture and its size in pixels, [[object:2 480x120]] an Office object, [[chart:3 480x300]] a chart, [[drawing:4 90x90]] a "
                + "drawing, [[table:5 holding: a | b / c | d]] a table with the text of its cells, [[equation:6 holding: x=1]] an equation, and "
                + "[[link:7 holding: a b]] a link over more than one line, with its text. "
                + "They stay where they are, and your text is written around them:",
                repeat,
                "- Do not write a table's cells out as text, and do not describe what a marker stands for.",
                "- To take one out, because the request asks for that or because it no longer belongs in the mail, write [[remove picture:1]] "
                + "instead of its marker, with its own kind and number. The user is told what you took out.");
        }

        /// <summary>
        /// The pane's word that an answer is in the draft, with what it took out, where the text does not stand as the AI had
        /// it, and what became of the mail's title (<see cref="DraftTitle.Told"/>).
        /// </summary>
        /// <param name="report">What the write did.</param>
        /// <param name="ofTheTitle">What there is to say of the title; null for nothing.</param>
        public string Done(DraftWriteReport report, string? ofTheTitle = null)
        {
            List<string> said = new List<string>();
            if (report.Removed.Count > 0)
            {
                string objects = ObjectTokens.Describe(report.Removed);
                string inTables = string.Join(" and ", ObjectTokens.InTables(report.Removed));
                said.Add(_startsOver
                    ? "The old draft is gone, with " + objects + " in it; Ctrl+Z brings it back."
                    : "Claude took " + objects + " out of your draft" + (inTables.Length > 0 ? ", with " + inTables + " in it" : string.Empty)
                        + "; Ctrl+Z brings " + (report.Removed.Count == 1 ? "it" : "them") + " back.");
            }

            if (report.OutOfOrder.Count > 0)
            {
                said.Add("Claude wanted a picture, table or other object in another place, and those are not moved: check the text "
                    + "around them.");
            }

            string done = said.Count > 0 ? "Done. " + string.Join(" ", said) : report.Unchanged ? NothingNew : Plain;
            return ofTheTitle == null ? done : (done == Plain ? "Done." : done) + " " + ofTheTitle;
        }

        /// <summary>
        /// The pane's word that the AI chose the signature <paramref name="name"/> after it wrote, with what it
        /// <paramref name="said"/> about the text when there was more to say than that it is done.
        /// </summary>
        public static string WithSignature(string? said, string name)
        {
            return string.IsNullOrEmpty(said) || said == Plain
                ? "Claude chose the signature \"" + name + "\"."
                : said + " After that it chose the signature \"" + name + "\", which takes one Ctrl+Z of its own.";
        }

        private const string Plain = "Done!";

        private const string NothingNew = "Claude left the text as it was.";
    }
}
