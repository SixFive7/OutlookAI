using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// What the words of a search mean - the ONE place that says so, for both ways a mail is found: the
    /// Windows index (<see cref="WsSqlBuilder"/>) and the mail newer than the index, read through Outlook
    /// (<c>FreshMerge</c>). So no mail is found or missed depending on which of the two looked at it.
    /// <para>
    /// The rule is that of Outlook's own search box, because a mail the box shows may not be missed here
    /// (question 260, decided by the maintainer 2026-12-26). It was read out of the statements Outlook sends
    /// to the index, 82 queries typed into the box on the indexed test guest
    /// (<c>Docs/research/q260-search-truth/</c>):
    /// </para>
    /// <list type="bullet">
    /// <item><b>A word</b> is cut at every character that is not a letter, a digit or an underscore, and each
    /// piece has to BEGIN a word somewhere in the mail. The pieces may stand in different places:
    /// <c>report.pdf</c> asks for <c>report</c> and for <c>pdf</c>.</item>
    /// <item><b>Words in double quotes</b> are one phrase of whole words, in that order, their marks read as
    /// spaces. A <c>*</c> before the closing quote leaves the last word open.</item>
    /// <item>Every word and every phrase is required.</item>
    /// <item><b>In <c>from</c> and <c>to</c></b> a word that marks cut stands in one name or address as typed, or its pieces
    /// stand in the names: <c>alice@example.com</c> is not found in <c>Alice &lt;bob@example.com&gt;</c>.</item>
    /// <item>Capitals and accents make no difference.</item>
    /// </list>
    /// <para>
    /// What the box can and this rule cannot - <c>OR</c>, <c>NOT</c>, a leading minus, <c>from:</c> - is
    /// REFUSED, with what to do instead. Taken as ordinary words they gave a list that was short and did not
    /// say so.
    /// </para>
    /// </summary>
    public sealed class SearchWords
    {
        /// <summary>
        /// Longest piece or phrase the index is asked for, in characters. A longer one is refused; a longer
        /// word that marks cut into shorter pieces is not.
        /// </summary>
        public const int MaxLength = 128;

        /// <summary>
        /// What Outlook's box reads as "look in this field" when it stands before a colon, and what other mail
        /// programs do: the words an agent writes into a query out of habit, each a parameter here.
        /// </summary>
        private static readonly HashSet<string> FieldNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "from", "to", "cc", "bcc", "subject", "body", "attachment", "attachments", "hasattachment", "hasattachments",
            "received", "sent", "before", "after", "category", "read", "has", "is", "in", "folder", "filename",
        };

        private SearchWords(IReadOnlyList<SearchWord> words)
        {
            Words = words;
        }

        /// <summary>The words and phrases, in the order typed; never empty.</summary>
        public IReadOnlyList<SearchWord> Words { get; }

        /// <summary>
        /// Reads what was typed, or returns null when nothing was: no words, so no condition. Throws an
        /// <see cref="ArgumentException"/> whose message says what to do instead for an operator, a field name,
        /// a text without a letter or a digit, and a piece longer than <see cref="MaxLength"/>. Pure.
        /// </summary>
        /// <param name="text">The text as the caller gave it.</param>
        /// <param name="parameterName">The tool's own name for it, which the messages use.</param>
        public static SearchWords? Parse(string? text, string parameterName)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }

            List<SearchWord> words = new List<SearchWord>();
            int at = 0;
            string typed = text!;
            while (at < typed.Length)
            {
                if (char.IsWhiteSpace(typed[at]))
                {
                    at++;
                    continue;
                }

                if (typed[at] == '"')
                {
                    int close = typed.IndexOf('"', at + 1);
                    if (close < 0)
                    {
                        // A quote that is never closed quotes nothing: the box goes on with words.
                        at++;
                        continue;
                    }

                    Add(words, SearchWord.Phrase(typed.Substring(at + 1, close - at - 1)), parameterName);
                    at = close + 1;
                    continue;
                }

                int end = at;
                while (end < typed.Length && !char.IsWhiteSpace(typed[end]) && typed[end] != '"')
                {
                    end++;
                }

                string token = typed.Substring(at, end - at);
                bool opensQuote = end < typed.Length && typed[end] == '"' && typed.IndexOf('"', end + 1) > end;
                RefuseOperator(token, opensQuote, parameterName);
                if (token != "AND")
                {
                    Add(words, SearchWord.Typed(token), parameterName);
                }

                at = end;
            }

            if (words.Count == 0)
            {
                throw new ArgumentException(
                    parameterName + " has no word in it, so there is nothing to search for. Give at least one, or leave "
                    + parameterName + " out.");
            }

            return new SearchWords(words);
        }

        /// <summary>
        /// Whether a mail read through Outlook holds every word: <paramref name="fields"/> are the texts of the
        /// fields searched, each made with <see cref="Fold"/>. Pure.
        /// </summary>
        public bool MatchedBy(IReadOnlyList<string> fields)
        {
            if (fields == null)
            {
                throw new ArgumentNullException(nameof(fields));
            }

            IReadOnlyList<string> texts = WithHyphensJoined(fields);
            return Words.All(word => word.MatchedBy(texts));
        }

        /// <summary>
        /// Whether the people of a mail read through Outlook hold every word, as <c>from</c> and <c>to</c> ask: their
        /// <paramref name="names"/> and <paramref name="addresses"/>, each made with <see cref="Fold"/>. Pure.
        /// </summary>
        public bool MatchedByPeople(IReadOnlyList<string> names, IReadOnlyList<string> addresses)
        {
            IReadOnlyList<string> nameTexts = WithHyphensJoined(names ?? throw new ArgumentNullException(nameof(names)));
            IReadOnlyList<string> all = nameTexts.Concat(WithHyphensJoined(addresses ?? throw new ArgumentNullException(nameof(addresses)))).ToList();
            return Words.All(word => word.MatchedByPeople(nameTexts, all));
        }

        private static IReadOnlyList<string> WithHyphensJoined(IReadOnlyList<string> fields)
        {
            return fields.Concat(fields.Select(JoinHyphens).Where((joined, i) => joined.Length != fields[i].Length)).ToList();
        }

        /// <summary>
        /// <paramref name="text"/> without its capitals and accents, as the index compares words
        /// (<c>zébrafinch</c> and <c>Zebrafinch</c> find each other in the box). Only for comparing. Pure.
        /// </summary>
        public static string Fold(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            StringBuilder folded = new StringBuilder(text!.Length);
            foreach (char c in text)
            {
                if (c < 0x80)
                {
                    folded.Append(char.ToUpperInvariant(c));
                    continue;
                }

                if (char.IsSurrogate(c))
                {
                    // A cut body may end in half a pair, which Normalize refuses.
                    folded.Append(c);
                    continue;
                }

                if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark)
                {
                    continue; // The accent of a letter written as letter and accent.
                }

                string parts = c.ToString().Normalize(NormalizationForm.FormD);
                char letter = parts.Length > 1 && CharUnicodeInfo.GetUnicodeCategory(parts[1]) == UnicodeCategory.NonSpacingMark
                    ? parts[0]
                    : c;
                folded.Append(char.ToUpperInvariant(letter));
            }

            return folded.ToString();
        }

        private static void Add(List<SearchWord> words, SearchWord? word, string parameterName)
        {
            if (word == null)
            {
                return; // Marks alone: the box leaves them out too.
            }

            foreach (string asked in word.AllOf)
            {
                if (asked.Length > MaxLength)
                {
                    throw new ArgumentException(
                        parameterName + " holds a word or phrase of " + asked.Length.ToString(CultureInfo.InvariantCulture)
                        + " characters, too long to search for: at most " + MaxLength.ToString(CultureInfo.InvariantCulture)
                        + ". Search for a part of it.");
                }
            }

            words.Add(word);
        }

        private static void RefuseOperator(string token, bool opensQuote, string parameterName)
        {
            string bare = token.Trim('(', ')');
            string? problem = null;
            if (bare == "OR" || bare == "NOT")
            {
                problem = "'" + bare + "' is an operator";
            }
            else if (bare.Length > 0 && bare[0] == '-' && (bare.Length > 1 ? IsWordCharacter(bare[1]) : opensQuote))
            {
                problem = "'" + token + "' starts with a minus, an operator";
            }

            if (problem != null)
            {
                throw new ArgumentException(
                    problem + " in Outlook's own search box, and " + parameterName + " has no operators: every word in it has to be "
                    + "in the mail. For OR, run one search per alternative; for NOT, leave the word out and pass over the "
                    + "hits that have it. To search for the text itself, put it in double quotes.");
            }

            int colon = bare.IndexOf(':');
            if (colon > 0 && FieldNames.Contains(bare.Substring(0, colon)))
            {
                throw new ArgumentException(
                    "'" + token + "' names a field, and " + parameterName + " takes words only. Use the parameters: from, to, "
                    + "search_in (subject or body), after, before, has_attachments, unread_only, folder_id. To search for the "
                    + "text itself, put it in double quotes.");
            }
        }

        /// <summary>
        /// <paramref name="text"/> with the hyphens inside its words left out: Windows files <c>zebra-finch</c> under
        /// <c>zebra</c>, <c>finch</c> and <c>zebrafinch</c>, and the box finds it by all three. Pure.
        /// </summary>
        internal static string JoinHyphens(string text)
        {
            if (text.IndexOf('-') < 0)
            {
                return text;
            }

            StringBuilder joined = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] != '-' || i == 0 || i == text.Length - 1 || !char.IsLetter(text[i - 1]) || !char.IsLetter(text[i + 1]))
                {
                    joined.Append(text[i]);
                }
            }

            return joined.ToString();
        }

        /// <summary>A letter or a digit: what words are made of in a mail, where an underscore stands between two.</summary>
        internal static bool IsLetterOrDigit(char c)
        {
            return char.IsLetterOrDigit(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark;
        }

        /// <summary>A letter, a digit or an underscore: everything else cuts a word that is typed, as in the box.</summary>
        internal static bool IsWordCharacter(char c)
        {
            return c == '_' || IsLetterOrDigit(c);
        }
    }

    /// <summary>One word, or one phrase in quotes, of a <see cref="SearchWords"/>.</summary>
    public sealed class SearchWord
    {
        /// <summary>What a mail read through Outlook has to hold, all of it.</summary>
        private readonly IReadOnlyList<Run> _runs;

        /// <summary>The whole word or phrase, its pieces one after another.</summary>
        private readonly Run _whole;

        /// <summary>The same with the hyphens inside the word left out, or null when there are none.</summary>
        private readonly SearchWord? _joined;

        private SearchWord(IReadOnlyList<string> pieces, bool isPhrase, bool lastIsOpen, string? inOnePiece, SearchWord? joined)
        {
            Pieces = pieces;
            IsPhrase = isPhrase;
            LastIsOpen = lastIsOpen;
            _joined = joined;
            _whole = new Run(pieces, lastIsOpen);
            _runs = isPhrase
                ? new[] { _whole }
                : pieces.Select(piece => new Run(new[] { piece }, true)).ToArray();
            AllOf = isPhrase
                ? new[] { string.Join(" ", pieces) + (lastIsOpen ? "*" : string.Empty) }
                : pieces.Select(piece => piece + "*").ToArray();
            OrInOnePiece = inOnePiece;
            InOnePlace = inOnePiece ?? string.Join(" ", pieces) + (lastIsOpen ? "*" : string.Empty);
        }

        /// <summary>The words that marks cut it into, as typed.</summary>
        public IReadOnlyList<string> Pieces { get; }

        /// <summary>True for words in quotes: whole, and in this order.</summary>
        public bool IsPhrase { get; }

        /// <summary>True when a phrase's last word may go on (<c>"annual rep*"</c>). A word outside quotes always may.</summary>
        public bool LastIsOpen { get; }

        /// <summary>What the index is asked for, all of it: each a phrase for <c>CONTAINS</c> without its double quotes.</summary>
        public IReadOnlyList<string> AllOf { get; }

        /// <summary>
        /// What finds the mail as well as <see cref="AllOf"/>, or null: a word that marks cut, whole as typed.
        /// Outlook asks for it beside the pieces. It matters where Windows' reading of the PC's language makes one
        /// word of what a mark holds together.
        /// </summary>
        public string? OrInOnePiece { get; }

        /// <summary>The whole word or phrase as the index is asked for it in one place: what <c>from</c> and <c>to</c> ask first.</summary>
        public string InOnePlace { get; }

        /// <summary>A word typed outside quotes, or null when it holds only marks. Pure.</summary>
        internal static SearchWord? Typed(string token)
        {
            IReadOnlyList<string> pieces = Cut(token, out string? inOnePiece);
            string joined = SearchWords.JoinHyphens(token);
            return pieces.Count == 0
                ? null
                : new SearchWord(
                    pieces, false, true, inOnePiece == null ? null : inOnePiece + "*",
                    joined.Length == token.Length ? null : Typed(joined));
        }

        /// <summary>A phrase typed in quotes, or null when it holds only marks. Pure.</summary>
        internal static SearchWord? Phrase(string quoted)
        {
            string trimmed = quoted.TrimEnd();
            bool open = trimmed.Length > 0 && trimmed[trimmed.Length - 1] == '*';
            IReadOnlyList<string> pieces = Cut(quoted, out string? inOnePiece);
            string joined = SearchWords.JoinHyphens(quoted);
            return pieces.Count == 0
                ? null
                : new SearchWord(
                    pieces, true, open, inOnePiece == null ? null : inOnePiece + (open ? "*" : string.Empty),
                    joined.Length == quoted.Length ? null : Phrase(joined));
        }

        /// <summary>
        /// Whether one of the <paramref name="fields"/> holds this phrase, or whether the fields together hold every
        /// piece of this word. The fields are folded (<see cref="SearchWords.Fold"/>). Pure.
        /// </summary>
        internal bool MatchedBy(IReadOnlyList<string> fields)
        {
            return _runs.All(run => fields.Any(run.StandsIn)) || (_joined != null && _joined.MatchedBy(fields));
        }

        /// <summary>
        /// Whether one of the names and addresses in <paramref name="all"/> holds this word whole, or the
        /// <paramref name="names"/> hold every piece of it. Folded, as for <see cref="MatchedBy"/>. Pure.
        /// </summary>
        internal bool MatchedByPeople(IReadOnlyList<string> names, IReadOnlyList<string> all)
        {
            return all.Any(_whole.StandsIn) || _runs.All(run => names.Any(run.StandsIn))
                || (_joined != null && _joined.MatchedByPeople(names, all));
        }

        /// <summary>
        /// The pieces of <paramref name="text"/>. <paramref name="inOnePiece"/> is the text from its first to its last
        /// piece when marks stand between them, more than spaces; null otherwise.
        /// </summary>
        private static IReadOnlyList<string> Cut(string text, out string? inOnePiece)
        {
            List<string> pieces = new List<string>();
            int first = -1;
            int last = 0;
            int at = 0;
            while (at < text.Length)
            {
                if (!SearchWords.IsWordCharacter(text[at]))
                {
                    at++;
                    continue;
                }

                int end = AmountEnd(text, at);
                if (end == at)
                {
                    end = at + 1;
                    while (end < text.Length && SearchWords.IsWordCharacter(text[end]))
                    {
                        end++;
                    }
                }

                string piece = text.Substring(at, end - at);
                if (piece.Any(SearchWords.IsLetterOrDigit))
                {
                    pieces.Add(piece);
                    first = first < 0 ? at : first;
                    last = end;
                }

                at = end;
            }

            string whole = first < 0 ? string.Empty : text.Substring(first, last - first);
            bool askable = whole.Length <= SearchWords.MaxLength && whole.All(c => !char.IsControl(c) && c != '*');
            inOnePiece = askable && whole.Any(c => !SearchWords.IsWordCharacter(c) && c != ' ') && pieces.Count > 1 ? whole : null;
            return pieces;
        }

        /// <summary>
        /// THE PLACE FOR THE RULE ON NUMBERS. Where the amount that starts at <paramref name="at"/> ends, or
        /// <paramref name="at"/> itself when none starts there: digits with points or commas between them, and no
        /// letter, digit or further mark of that kind on either side. Outlook sent <c>1.234,56</c> whole and cut
        /// <c>28-12-2026</c>, <c>12:30</c> and <c>v1.2</c> as any other word.
        /// </summary>
        private static int AmountEnd(string text, int at)
        {
            bool IsMark(char c) => c == '.' || c == ',';
            if (at > 0 && (SearchWords.IsWordCharacter(text[at - 1]) || (IsMark(text[at - 1]) && at > 1 && SearchWords.IsWordCharacter(text[at - 2]))))
            {
                return at;
            }

            int end = at;
            bool marked = false;
            while (end < text.Length)
            {
                if (char.IsDigit(text[end]))
                {
                    end++;
                }
                else if (end > at && IsMark(text[end]) && end + 1 < text.Length && char.IsDigit(text[end + 1]))
                {
                    marked = true;
                    end++;
                }
                else
                {
                    break;
                }
            }

            return marked && (end == text.Length || !SearchWords.IsWordCharacter(text[end])) ? end : at;
        }

        /// <summary>Words that have to stand in one field one after another; the last may go on when it is open.</summary>
        private sealed class Run
        {
            private readonly IReadOnlyList<string> _words;
            private readonly bool _lastIsOpen;

            internal Run(IEnumerable<string> pieces, bool lastIsOpen)
            {
                // The index parts words at an underscore, which a typed word keeps: zebrafinch_part is a phrase there.
                _words = pieces.SelectMany(piece => SearchWords.Fold(piece).Split(new[] { '_' }, StringSplitOptions.RemoveEmptyEntries)).ToArray();
                _lastIsOpen = lastIsOpen;
            }

            internal bool StandsIn(string field)
            {
                string first = _words[0];
                for (int at = field.IndexOf(first, StringComparison.Ordinal); at >= 0;
                    at = at + 1 < field.Length ? field.IndexOf(first, at + 1, StringComparison.Ordinal) : -1)
                {
                    bool aWordStarts = at == 0 || !SearchWords.IsLetterOrDigit(field[at - 1]) || StandsAlone(field[at]);
                    if (aWordStarts && GoesOnFrom(field, at))
                    {
                        return true;
                    }
                }

                return false;
            }

            private bool GoesOnFrom(string field, int at)
            {
                for (int i = 0; i < _words.Count; i++)
                {
                    string word = _words[i];
                    if (string.CompareOrdinal(field, at, word, 0, word.Length) != 0)
                    {
                        return false;
                    }

                    at += word.Length;
                    bool last = i == _words.Count - 1;
                    if (at < field.Length && SearchWords.IsLetterOrDigit(field[at]) && !(last && _lastIsOpen) && !StandsAlone(field[at]))
                    {
                        return false; // A longer word than the one asked for.
                    }

                    while (!last && at < field.Length && !SearchWords.IsLetterOrDigit(field[at]))
                    {
                        at++;
                    }
                }

                return true;
            }

            /// <summary>A character of a script written without spaces (Chinese, Japanese, Thai): a word may start at each.</summary>
            private static bool StandsAlone(char c)
            {
                return (c >= 0x2E80 && c <= 0x9FFF) || (c >= 0xF900 && c <= 0xFAFF) || (c >= 0x0E00 && c <= 0x0EFF);
            }
        }
    }
}
