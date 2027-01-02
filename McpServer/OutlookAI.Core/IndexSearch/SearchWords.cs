// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// What the words of a search mean, for both ways a mail is found: the Windows index (<see cref="WsSqlBuilder"/>) and the mail newer
    /// than the index, read through Outlook (<c>FreshMerge</c>). So no mail is found or missed by which of the two looked at it.
    /// <para>
    /// The rule is that of Outlook's own search box, because a mail the box shows may not be missed here. It was read out of the
    /// statements Outlook sends to the index for 82 searches typed into the box (<c>McpServer/Docs/windows-search.md</c>):
    /// </para>
    /// <list type="bullet">
    /// <item><b>A word</b> is cut at every character that is not a letter, a digit or an underscore, and each
    /// piece has to begin a word somewhere in the mail. The pieces may stand in different places:
    /// <c>report.pdf</c> asks for <c>report</c> and for <c>pdf</c>. An amount (<c>1.234,56</c>, <c>3.5</c>) stays whole.</item>
    /// <item><b>Words in double quotes</b>, straight or curly, are one phrase of whole words, in that order, their
    /// marks read as spaces. A <c>*</c> before the closing quote leaves every word of it open: <c>"annual rep*"</c>
    /// finds <c>annually reported</c>, in the box too.</item>
    /// <item>Every word and every phrase is required.</item>
    /// <item><b>In <c>from</c> and <c>to</c></b> a word that marks cut stands in one name or address as typed, or its pieces
    /// stand in the names: <c>alice@example.com</c> is not found in <c>Alice &lt;bob@example.com&gt;</c>.</item>
    /// <item>Capitals and accents make no difference, nor does the way a letter is written: <c>ss</c> for <c>ß</c>.</item>
    /// </list>
    /// <para>
    /// What the box can and this rule cannot (<c>OR</c>, <c>NOT</c>, a leading minus, <c>from:</c>) is refused, with what to do
    /// instead, and so is what other mail programs read as one. Taken as ordinary words they would give a list that is short and
    /// does not say so.
    /// </para>
    /// </summary>
    public sealed class SearchWords
    {
        /// <summary>
        /// What Outlook's box, or another mail program, reads as "look in this field" when it stands before a colon: the
        /// words an agent writes into a query out of habit, each with what to do instead. A word that only ordinary text puts
        /// before a colon (<c>Re:</c>, <c>Fwd:</c>) is not in it.
        /// <para>
        /// The second list of a line has those that a person writes before a colon as well (<c>Betreff: Rechnung</c>). They name
        /// a field where the text follows the colon at once, as a field is typed.
        /// </para>
        /// </summary>
        private static readonly IReadOnlyDictionary<string, (string Instead, bool InTextToo)> FieldNames = Fields(
            ("Give the sender's name or address in the parameter from.",
                "from van von", "sender absender de da expéditeur remitente mittente remetente"),
            ("Give the name or address in the parameter to, which looks in To, Cc and Bcc.",
                "to cc bcc aan an", "recipient empfänger à para destinataire destinatario destinatário"),
            ("Give the name or address in the parameter from or to.", "", "participants"),
            ("Use the parameter search_in (subject or body), which goes for the whole query.",
                "subject body", "contents onderwerp betreff objet asunto oggetto assunto"),
            ("Use the parameters after and before.", "received sent before after date older newer older_than newer_than", ""),
            ("Use the parameter unread_only; no parameter filters on anything else of that kind.", "read isread is", ""),
            ("Use the parameter has_attachments.", "has attachments hasattachment hasattachments", ""),
            ("Give the file's name as a word; for mails with any attachment there is has_attachments.",
                "attachment filename", "bijlage anlage adjunto allegato anexo"),
            ("Give the category's name as a word.", "category label", "categorie kategorie catégorie categoría categoria"),
            ("Use the parameter folder_id.", "in folder", ""),
            ("No parameter filters on that: leave it out and choose among the hits.",
                "kind importance priority sensitivity size messagesize larger smaller hasflag isflagged followupflag due duedate", "flag"));

        /// <summary>What the box reads as an operator, by itself or against a bracket: <c>NOT(draft)</c>, <c>(draft)OR(offer)</c>.</summary>
        private static readonly Regex Operator = new Regex(@"(?<![^()])(OR|NOT|ODER|NICHT)(?![^()])", RegexOptions.CultureInvariant);

        /// <summary>
        /// The same in Dutch, French and Portuguese. In a text that is all in capitals these are words of it: <c>NOTICE OF
        /// TERMINATION</c>. What is as often a word of its own is not here: a letter, or <c>NO</c> before a number.
        /// </summary>
        private static readonly Regex OperatorAmongSmallLetters = new Regex(@"(?<![^()])(OF|NIET|OU|SAUF|NÃO)(?![^()])", RegexOptions.CultureInvariant);

        /// <summary>The operator that says what goes without saying here.</summary>
        private static readonly Regex And = new Regex(@"(?<![^()])AND(?![^()])", RegexOptions.CultureInvariant);

        /// <summary>A Hebrew abbreviation has a mark before its last letter, which most people type as a double quote.</summary>
        private static readonly Regex QuoteInAHebrewWord = new Regex(@"(?<=\p{IsHebrew})""(?=\p{IsHebrew})", RegexOptions.CultureInvariant);

        private static IReadOnlyDictionary<string, (string Instead, bool InTextToo)> Fields(
            params (string Instead, string Names, string InTextToo)[] groups)
        {
            Dictionary<string, (string, bool)> fields = new Dictionary<string, (string, bool)>(StringComparer.OrdinalIgnoreCase);
            foreach ((string instead, string names, string inTextToo) in groups)
            {
                foreach (string name in (names + " " + inTextToo).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    fields.Add(name, (instead, inTextToo.Split(' ').Contains(name)));
                }
            }

            return fields;
        }

        private SearchWords(IReadOnlyList<SearchWord> words)
        {
            Words = words;
        }

        /// <summary>The words and phrases, in the order typed; never empty.</summary>
        public IReadOnlyList<SearchWord> Words { get; }

        /// <summary>
        /// Reads what was typed, or returns null when nothing was: no words, so no condition. Throws an
        /// <see cref="ArgumentException"/> whose message says what to do instead for an operator, a field name
        /// and a text without a letter or a digit.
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

            // Curly quotes are quotes to the box as well: they come with text copied from a mail.
            string typed = text!.Replace('\u201C', '"').Replace('\u201D', '"').Replace('\u201E', '"').Replace('\u201F', '"');
            typed = QuoteInAHebrewWord.Replace(typed, "\u05F4");
            bool smallLetters = typed.Any(char.IsLower);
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

                    Add(words, SearchWord.Phrase(typed.Substring(at + 1, close - at - 1)));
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
                RefuseOperator(token, opensQuote, smallLetters, parameterName);
                foreach (string part in And.Split(token))
                {
                    Add(words, SearchWord.Typed(part));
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
        /// fields searched, each made with <see cref="Fold"/>. Null is that only the index can say (<see cref="InEitherReading"/>).
        /// </summary>
        public bool? MatchedBy(IReadOnlyList<string> fields)
        {
            if (fields == null)
            {
                throw new ArgumentNullException(nameof(fields));
            }

            return InEitherReading(fields, apostropheCuts =>
            {
                IReadOnlyList<string> texts = WithWordsJoined(fields, apostropheCuts);
                return word => word.MatchedBy(texts, apostropheCuts);
            });
        }

        /// <summary>
        /// Whether the people of a mail read through Outlook hold every word, as <c>from</c> and <c>to</c> ask: their
        /// <paramref name="names"/> and <paramref name="addresses"/>, each made with <see cref="Fold"/>. Null as in <see cref="MatchedBy"/>.
        /// </summary>
        public bool? MatchedByPeople(IReadOnlyList<string> names, IReadOnlyList<string> addresses)
        {
            if (names == null)
            {
                throw new ArgumentNullException(nameof(names));
            }

            if (addresses == null)
            {
                throw new ArgumentNullException(nameof(addresses));
            }

            return InEitherReading(names.Concat(addresses), apostropheCuts =>
            {
                IReadOnlyList<string> nameTexts = WithWordsJoined(names, apostropheCuts);
                IReadOnlyList<string> all = nameTexts.Concat(WithWordsJoined(addresses, apostropheCuts)).ToList();
                return word => word.MatchedByPeople(nameTexts, all, apostropheCuts);
            });
        }

        /// <summary>
        /// Whether the <paramref name="fields"/> hold every word, or null when that goes by the language Windows takes the mail to be in,
        /// which Outlook does not tell. In a German, French or Italian mail an apostrophe between two letters, straight or curly, ends a
        /// word and begins another: <c>école</c> finds <c>l'école</c>. In an English or a Dutch one, or one that names no language, it is
        /// inside the word: <c>école</c> does not find it, nor <c>"O'Brien"</c> in quotes <c>O'Brien's</c>, and <c>OBrien</c> finds
        /// <c>O'Brien</c>. So a mail is read both ways, with <paramref name="reading"/>, and where they differ the index has to say.
        /// </summary>
        private bool? InEitherReading(IEnumerable<string> fields, Func<bool, Func<SearchWord, bool>> reading)
        {
            Func<SearchWord, bool> inside = reading(false);
            Func<SearchWord, bool> cut = fields.Any(field => field.IndexOfAny(Apostrophes) >= 0) ? reading(true) : inside;
            bool? every = true;
            foreach (SearchWord word in Words)
            {
                bool found = inside(word);
                bool foundWhenCut = ReferenceEquals(cut, inside) ? found : cut(word);
                if (!found && !foundWhenCut)
                {
                    return false;
                }

                if (found != foundWhenCut)
                {
                    every = null;
                }
            }

            return every;
        }

        private static IReadOnlyList<string> WithWordsJoined(IReadOnlyList<string> fields, bool apostropheCuts)
        {
            char[] marks = apostropheCuts ? Hyphens : LeftOut;
            return fields.Concat(fields.Select(field => JoinWords(field, marks)).Where((joined, i) => joined.Length != fields[i].Length)).ToList();
        }

        /// <summary>
        /// <paramref name="text"/> without its capitals and accents, and with each letter in its plainest spelling, as
        /// the index compares words (<c>zébrafinch</c> and <c>Zebrafinch</c>, <c>Hauptstraße</c> and <c>Hauptstrasse</c>
        /// find each other in the box). Only for comparing.
        /// </summary>
        public static string Fold(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            StringBuilder folded = new StringBuilder(text!.Length);
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c < 0x80)
                {
                    folded.Append(char.ToUpperInvariant(c));
                    continue;
                }

                if (char.IsSurrogatePair(text, i))
                {
                    // Some scripts that are written in pairs have capitals.
                    folded.Append(text.Substring(i++, 2).ToUpperInvariant());
                    continue;
                }

                if (char.IsSurrogate(c) || (c >= 0x3400 && c <= 0x9FFF) || (c >= 0xAC00 && c <= 0xD7A3))
                {
                    // Half a pair, which Normalize refuses and a cut body may end in; and Chinese and Korean, which have
                    // no capitals or accents, and whose syllables would fall apart.
                    folded.Append(c);
                    continue;
                }

                if (PlainSpelling.TryGetValue(c, out string? plain))
                {
                    folded.Append(plain);
                    continue;
                }

                UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(c);
                if (category == UnicodeCategory.NonSpacingMark)
                {
                    continue; // The accent of a letter written as letter and accent.
                }

                if (!char.IsLetterOrDigit(c) && category != UnicodeCategory.SpacingCombiningMark)
                {
                    folded.Append(c);
                    continue;
                }

                // The letter without its accents, a ligature as its letters, a full-width letter as the ordinary one.
                foreach (char part in c.ToString().Normalize(NormalizationForm.FormKD))
                {
                    if (CharUnicodeInfo.GetUnicodeCategory(part) != UnicodeCategory.NonSpacingMark)
                    {
                        folded.Append(char.ToUpperInvariant(part));
                    }
                }
            }

            return folded.ToString();
        }

        /// <summary>The letters Unicode does not take apart and a comparison without accents does.</summary>
        private static readonly IReadOnlyDictionary<char, string> PlainSpelling = new Dictionary<char, string>
        {
            ['\u00DF'] = "SS", ['\u1E9E'] = "SS", // Sharp s.
            ['\u00C6'] = "AE", ['\u00E6'] = "AE", ['\u0152'] = "OE", ['\u0153'] = "OE",
            ['\u00D8'] = "O", ['\u00F8'] = "O", // O with a stroke.
            ['\u0141'] = "L", ['\u0142'] = "L", // L with a stroke.
            ['\u0110'] = "D", ['\u0111'] = "D", ['\u00D0'] = "D", ['\u00F0'] = "D", // D with a stroke, and eth.
            ['\u00DE'] = "TH", ['\u00FE'] = "TH", // Thorn.
            ['\u0131'] = "I", // I without its dot.
        };

        private static void Add(List<SearchWord> words, SearchWord? word)
        {
            // Marks alone are no word: the box leaves them out too.
            if (word != null)
            {
                words.Add(word);
            }
        }

        private static void RefuseOperator(string token, bool opensQuote, bool smallLetters, string parameterName)
        {
            string bare = token.Trim('(', ')');
            Match named = Operator.Match(token);
            string? problem = null;
            if (named.Success)
            {
                problem = "'" + named.Value + "' is an operator in Outlook's own search box";
            }
            else if (smallLetters && OperatorAmongSmallLetters.Match(token) is { Success: true } foreign)
            {
                problem = "'" + foreign.Value + "' in capitals reads as an operator";
            }
            else if (bare.Length > 0 && bare[0] == '-' && (opensQuote || Enumerable.Range(1, bare.Length - 1).Any(i => IsInAWord(bare, i))))
            {
                problem = "'" + token + "' starts with a minus, an operator in Outlook's own search box";
            }

            if (problem != null)
            {
                throw new ArgumentException(
                    problem + ", and " + parameterName + " has no operators: every word in it has to be "
                    + "in the mail. For OR, run one search per alternative; for NOT, leave the word out and pass over the "
                    + "hits that have it. To search for the text itself, put it in double quotes.");
            }

            int colon = bare.IndexOf(':');
            string field = colon > 0 ? bare.Substring(0, colon) : string.Empty;
            if (FieldNames.TryGetValue(field, out (string Instead, bool InTextToo) known)
                && (!known.InTextToo || opensQuote || colon < bare.Length - 1))
            {
                throw new ArgumentException(
                    "'" + token + "' names a field, and " + parameterName + " takes words only. " + known.Instead + " The parameters are "
                    + "from, to, search_in (subject or body), after, before, has_attachments, unread_only and folder_id. To "
                    + "search for the text itself, put it in double quotes.");
            }
        }

        /// <summary>The hyphen as typed, the one that shows only at the end of a line, the printer's, and the one that does not break.</summary>
        private static readonly char[] Hyphens = { '-', '\u00AD', '\u2010', '\u2011' };

        /// <summary>
        /// The marks Windows leaves out of a word: the hyphens, and the apostrophe as typed. It files <c>zebra-finch</c> under
        /// <c>zebra</c>, <c>finch</c> and <c>zebrafinch</c>, and <c>O'Brien</c> under itself and <c>OBrien</c>, or in a German, French or
        /// Italian mail under <c>O</c> and <c>Brien</c> (<see cref="InEitherReading"/>).
        /// </summary>
        internal static readonly char[] LeftOut = Hyphens.Append('\'').ToArray();

        /// <summary>
        /// The apostrophe as typed, and the curly one Word writes. In a mail that is not German, French or Italian a name with the
        /// curly one stands in the index under itself alone, so a word with either is looked for with both.
        /// </summary>
        internal static readonly char[] Apostrophes = { '\'', '\u2019' };

        /// <summary>Whether the character at <paramref name="at"/> is one of <paramref name="marks"/>, with a letter on both sides.</summary>
        internal static bool IsBetweenLetters(string text, int at, char[] marks)
        {
            return at > 0 && at < text.Length - 1 && Array.IndexOf(marks, text[at]) >= 0 && char.IsLetter(text[at - 1]) && char.IsLetter(text[at + 1]);
        }

        /// <summary><paramref name="text"/> without those of the <paramref name="marks"/> that stand between two letters.</summary>
        internal static string JoinWords(string text, char[] marks)
        {
            if (text.IndexOfAny(marks) < 0)
            {
                return text;
            }

            StringBuilder joined = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                if (!IsBetweenLetters(text, i, marks))
                {
                    joined.Append(text[i]);
                }
            }

            return joined.ToString();
        }

        /// <summary>
        /// Whether the character at <paramref name="at"/> belongs to a word in a mail, where an underscore stands between
        /// two: a letter, a digit, or a mark written on one - an accent, a vowel sign of Hindi. The sign that makes a
        /// picture of the character before it (U+FE0F, in most emoji) is none of these.
        /// </summary>
        internal static bool IsInAWord(string text, int at)
        {
            char c = text[at];
            if (c < 0x80)
            {
                return char.IsLetterOrDigit(c);
            }

            if (char.IsLowSurrogate(c) && at > 0 && char.IsHighSurrogate(text[at - 1]))
            {
                at--; // The second half of a letter that takes two characters.
            }

            if (char.IsLetterOrDigit(text, at))
            {
                return true;
            }

            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(text, at);
            return category == UnicodeCategory.SpacingCombiningMark
                || (category == UnicodeCategory.NonSpacingMark && !(c >= 0xFE00 && c <= 0xFE0F));
        }

        /// <summary>As <see cref="IsInAWord"/>, or an underscore: everything else cuts a word that is typed, as in the box.</summary>
        internal static bool IsWordCharacter(string text, int at)
        {
            return text[at] == '_' || IsInAWord(text, at);
        }

        /// <summary>
        /// A character of a script written without spaces (Chinese, Japanese, Thai, Burmese, Khmer): a word may start at
        /// each. The last range is the first half of the Chinese characters that take two.
        /// </summary>
        internal static bool StandsAlone(char c)
        {
            return (c >= 0x2E80 && c <= 0x9FFF) || (c >= 0xF900 && c <= 0xFAFF) || (c >= 0x0E00 && c <= 0x0EFF)
                || (c >= 0x1000 && c <= 0x109F) || (c >= 0x1780 && c <= 0x17FF) || (c >= 0xD840 && c <= 0xD8BF);
        }
    }

    /// <summary>One word, or one phrase in quotes, of a <see cref="SearchWords"/>.</summary>
    public sealed class SearchWord
    {
        /// <summary>What a mail read through Outlook has to hold, all of it.</summary>
        private readonly IReadOnlyList<Run> _runs;

        /// <summary>The whole word or phrase, its pieces one after another.</summary>
        private readonly Run _whole;

        /// <summary>
        /// The same without the apostrophes inside the word, or without its hyphens when it has no apostrophe; null when it has neither.
        /// </summary>
        private readonly SearchWord? _joined;

        /// <summary>Whether <see cref="_joined"/> is the word without its apostrophes, and so asks a mail without them.</summary>
        private readonly bool _withoutApostrophes;

        private SearchWord(IReadOnlyList<string> pieces, bool isPhrase, bool isOpen, string? inOnePiece, SearchWord? joined, bool withoutApostrophes)
        {
            Pieces = pieces;
            IsPhrase = isPhrase;
            IsOpen = isOpen;
            HoldsDigitOrMark = inOnePiece != null || pieces.Any(piece => piece.Any(IsDigitOrUnderscore));
            HasNoSpaces = pieces.Any(piece => piece.Any(SearchWords.StandsAlone));
            _joined = joined;
            _withoutApostrophes = withoutApostrophes;
            _whole = new Run(pieces, isOpen);
            _runs = isPhrase
                ? new[] { _whole }
                : pieces.Select(piece => new Run(new[] { piece }, true)).ToArray();
            AllOf = isPhrase
                ? new[] { string.Join(" ", pieces) + (isOpen ? "*" : string.Empty) }
                : pieces.Select(piece => piece + "*").ToArray();
            OrInOnePiece = inOnePiece;
            InOnePlace = inOnePiece ?? string.Join(" ", pieces) + (isOpen ? "*" : string.Empty);
        }

        private static bool IsDigitOrUnderscore(char c) => c == '_' || char.IsDigit(c);

        /// <summary>The words that marks cut it into, as typed.</summary>
        public IReadOnlyList<string> Pieces { get; }

        /// <summary>True for words in quotes: whole, and in this order.</summary>
        public bool IsPhrase { get; }

        /// <summary>True when each of its words may go on (<c>"annual rep*"</c>). A word outside quotes always may.</summary>
        public bool IsOpen { get; }

        /// <summary>
        /// True when it holds a digit, an underscore or a mark between its pieces: where Windows cuts it depends on the
        /// language it is asked in (<c>3.5</c>, <c>v1.2.3</c>, <c>O'Brien</c>).
        /// </summary>
        public bool HoldsDigitOrMark { get; }

        /// <summary>
        /// True when it holds a letter of a script written without spaces. There Windows cuts a run of letters as well, and where
        /// depends on the language. Any other word of letters has nothing to cut.
        /// </summary>
        public bool HasNoSpaces { get; }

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

        /// <summary>A word typed outside quotes, or null when it holds only marks.</summary>
        internal static SearchWord? Typed(string token)
        {
            IReadOnlyList<string> pieces = Cut(token, out string? inOnePiece);
            string joined = Join(token, out bool withoutApostrophes);
            return pieces.Count == 0
                ? null
                : new SearchWord(
                    pieces, false, true, inOnePiece == null ? null : inOnePiece + "*",
                    joined.Length == token.Length ? null : Typed(joined), withoutApostrophes);
        }

        /// <summary>A phrase typed in quotes, or null when it holds only marks.</summary>
        internal static SearchWord? Phrase(string quoted)
        {
            string trimmed = quoted.TrimEnd();
            bool open = trimmed.Length > 0 && trimmed[trimmed.Length - 1] == '*';
            IReadOnlyList<string> pieces = Cut(quoted, out string? inOnePiece);
            string joined = Join(quoted, out bool withoutApostrophes);
            return pieces.Count == 0
                ? null
                : new SearchWord(
                    pieces, true, open, inOnePiece == null ? null : inOnePiece + (open ? "*" : string.Empty),
                    joined.Length == quoted.Length ? null : Phrase(joined), withoutApostrophes);
        }

        private static string Join(string typed, out bool withoutApostrophes)
        {
            string joined = SearchWords.JoinWords(typed, SearchWords.Apostrophes);
            withoutApostrophes = joined.Length != typed.Length;
            return withoutApostrophes ? joined : SearchWords.JoinWords(typed, SearchWords.LeftOut);
        }

        /// <summary>The texts of a mail as <see cref="_joined"/> asks them: a word typed with an apostrophe finds it with either, or without.</summary>
        private IReadOnlyList<string> Joined(IReadOnlyList<string> fields)
        {
            return _withoutApostrophes ? fields.Select(field => SearchWords.JoinWords(field, SearchWords.Apostrophes)).ToList() : fields;
        }

        /// <summary>
        /// Whether one of the <paramref name="fields"/> holds this phrase, or whether the fields together hold every
        /// piece of this word. The fields are folded (<see cref="SearchWords.Fold"/>). <paramref name="apostropheCuts"/> is
        /// whether a word ends at an apostrophe between two letters and another begins after it.
        /// </summary>
        internal bool MatchedBy(IReadOnlyList<string> fields, bool apostropheCuts)
        {
            return _runs.All(run => fields.Any(field => run.StandsIn(field, apostropheCuts)))
                || (_joined != null && _joined.MatchedBy(Joined(fields), apostropheCuts));
        }

        /// <summary>
        /// Whether one of the names and addresses in <paramref name="all"/> holds this word whole, or the
        /// <paramref name="names"/> hold every piece of it. Folded, and with the apostrophe read, as for <see cref="MatchedBy"/>.
        /// </summary>
        internal bool MatchedByPeople(IReadOnlyList<string> names, IReadOnlyList<string> all, bool apostropheCuts)
        {
            return all.Any(text => _whole.StandsIn(text, apostropheCuts)) || _runs.All(run => names.Any(name => run.StandsIn(name, apostropheCuts)))
                || (_joined != null && _joined.MatchedByPeople(Joined(names), Joined(all), apostropheCuts));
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
                if (text[at] != '_' && !char.IsLetterOrDigit(text, at))
                {
                    at++; // Marks, one written on a letter included when it has none before it.
                    continue;
                }

                int end = AmountEnd(text, at);
                if (end == at)
                {
                    end = at + 1;
                    while (end < text.Length && SearchWords.IsWordCharacter(text, end))
                    {
                        end++;
                    }
                }

                string piece = text.Substring(at, end - at);
                if (Enumerable.Range(0, piece.Length).Any(i => char.IsLetterOrDigit(piece, i)))
                {
                    pieces.Add(piece);
                    first = first < 0 ? at : first;
                    last = end;
                }

                at = end;
            }

            string whole = first < 0 ? string.Empty : text.Substring(first, last - first);
            bool askable = whole.All(c => !char.IsControl(c) && c != '*');
            bool marked = Enumerable.Range(0, whole.Length).Any(i => whole[i] != ' ' && !SearchWords.IsWordCharacter(whole, i));
            inOnePiece = askable && marked && pieces.Count > 1 ? whole : null;
            return pieces;
        }

        /// <summary>
        /// The rule for numbers. Where the amount that starts at <paramref name="at"/> ends, or <paramref name="at"/> itself when none
        /// starts there. The box asks an amount whole, and cut into its numbers one is not found (<c>1.234,56</c>); so what has the shape
        /// of an amount stays whole, with no letter, digit or further mark of that kind on either side. Everything else that points and
        /// commas hold together (a date, an address, a version, a telephone number) is cut as any other word: its pieces, or the whole as
        /// typed, which finds what the whole alone does and more.
        /// </summary>
        private static int AmountEnd(string text, int at)
        {
            bool IsMark(int i) => text[i] == '.' || text[i] == ',';
            if (at > 0 && (SearchWords.IsWordCharacter(text, at - 1) || (IsMark(at - 1) && at > 1 && SearchWords.IsWordCharacter(text, at - 2))))
            {
                return at;
            }

            int end = at;
            while (end < text.Length
                && (char.IsDigit(text[end]) || (end > at && IsMark(end) && end + 1 < text.Length && char.IsDigit(text[end + 1]))))
            {
                end++;
            }

            bool goesOn = end < text.Length
                && (SearchWords.IsWordCharacter(text, end) || (IsMark(end) && end + 1 < text.Length && SearchWords.IsWordCharacter(text, end + 1)));
            return !goesOn && IsAmount(text.Substring(at, end - at)) ? end : at;
        }

        /// <summary>
        /// Whether digits and marks have the shape of an amount: one mark (<c>3.5</c>, <c>1.234</c>), or thousands in
        /// threes with one mark between them and perhaps the other mark before the rest (<c>1.234.567</c>,
        /// <c>1,234.56</c>).
        /// </summary>
        private static bool IsAmount(string number)
        {
            int[] marks = Enumerable.Range(0, number.Length).Where(i => number[i] == '.' || number[i] == ',').ToArray();
            if (marks.Length == 0)
            {
                return false;
            }

            if (marks.Length == 1)
            {
                // 020.1234567 is a telephone number; 0.5 is not.
                return number[0] != '0' || marks[0] == 1;
            }

            bool hasRest = number[marks[marks.Length - 1]] != number[marks[0]];
            string[] thousands = (hasRest ? number.Substring(0, marks[marks.Length - 1]) : number).Split(number[marks[0]]);
            return thousands[0].Length <= 3 && thousands[0][0] != '0' && thousands.Skip(1).All(group => group.Length == 3 && group.All(char.IsDigit))
                && !(thousands.Length == 4 && !hasRest && thousands.All(group => group.Length < 3 || string.CompareOrdinal(group, "255") <= 0)); // 192.168.100.200
        }

        /// <summary>Words that have to stand in one field one after another; each may go on when the run is open.</summary>
        private sealed class Run
        {
            private readonly IReadOnlyList<string> _words;
            private readonly bool _isOpen;

            internal Run(IEnumerable<string> pieces, bool isOpen)
            {
                // The index parts words at an underscore, which a typed word keeps: zebrafinch_part is a phrase there.
                _words = pieces.SelectMany(piece => SearchWords.Fold(piece).Split(new[] { '_' }, StringSplitOptions.RemoveEmptyEntries)).ToArray();
                _isOpen = isOpen;
            }

            internal bool StandsIn(string field, bool apostropheCuts)
            {
                if (_words.Count == 0)
                {
                    return true; // No word, no condition.
                }

                string first = _words[0];
                for (int at = field.IndexOf(first, StringComparison.Ordinal); at >= 0;
                    at = at + 1 < field.Length ? field.IndexOf(first, at + 1, StringComparison.Ordinal) : -1)
                {
                    bool aWordStarts = at == 0 || !IsInside(field, at - 1, apostropheCuts) || SearchWords.StandsAlone(field[at]);
                    if (aWordStarts && GoesOnFrom(field, at, apostropheCuts))
                    {
                        return true;
                    }
                }

                return false;
            }

            private bool GoesOnFrom(string field, int at, bool apostropheCuts)
            {
                for (int i = 0; i < _words.Count; i++)
                {
                    string word = _words[i];
                    if (string.CompareOrdinal(field, at, word, 0, word.Length) != 0)
                    {
                        return false;
                    }

                    at += word.Length;
                    if (!_isOpen && at < field.Length && IsInside(field, at, apostropheCuts) && !SearchWords.StandsAlone(field[at]))
                    {
                        return false; // A longer word than the one asked for.
                    }

                    bool last = i == _words.Count - 1;
                    while (!last && _isOpen && at < field.Length && IsInside(field, at, apostropheCuts) && !SearchWords.StandsAlone(field[at]))
                    {
                        at++; // The rest of the word that was asked for by its beginning.
                    }

                    while (!last && at < field.Length && !IsInside(field, at, apostropheCuts))
                    {
                        at++;
                    }
                }

                return true;
            }

            /// <summary>
            /// Whether the character at <paramref name="at"/> belongs to a word, as an apostrophe between two letters does unless
            /// <paramref name="apostropheCuts"/>.
            /// </summary>
            private static bool IsInside(string field, int at, bool apostropheCuts)
            {
                return SearchWords.IsInAWord(field, at) || (!apostropheCuts && SearchWords.IsBetweenLetters(field, at, SearchWords.Apostrophes));
            }
        }
    }
}
