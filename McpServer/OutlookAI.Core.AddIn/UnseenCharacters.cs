// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Characters that a mail does not show, for every text an AI writes into one. A text can spell words in them that no person
    /// sees and every program reads: in Unicode's tags (U+E0020 and on), a second, invisible alphabet, and in a row of variation
    /// selectors or of spaces without width. And the control characters are marks of Word's own: three of them bound a field,
    /// another ends a cell.
    /// </summary>
    internal sealed class UnseenCharacters
    {
        private const int BlackFlag = 0x1F3F4;
        private const int FirstTag = 0xE0000;
        private const int LastTag = 0xE007F;

        /// <summary>The flag of Scotland is a black flag, five tags and an end tag; no flag has more.</summary>
        private const int MostTagsOfAFlag = 7;

        private int _tagsLeft;
        private bool _mayBeSelected;

        /// <summary>
        /// Whether a mail shows the next character of a text, which is asked of each in turn. The tags of a flag stay, because they
        /// are what makes it that flag, and so does one variation selector behind a character, which says how that is drawn. What
        /// joins two characters or keeps them apart (U+200C, U+200D) stays too: Persian and many an emoji need it.
        /// </summary>
        internal bool Shows(int code)
        {
            bool tag = code >= FirstTag && code <= LastTag;
            bool ofAFlag = tag && _tagsLeft > 0;
            _tagsLeft = code == BlackFlag ? MostTagsOfAFlag : ofAFlag ? _tagsLeft - 1 : 0;
            bool selector = (code >= 0xFE00 && code <= 0xFE0F) || (code >= 0xE0100 && code <= 0xE01EF);
            bool shows = tag ? ofAFlag : selector ? _mayBeSelected : !IsControl(code) && !HasNoWidth(code);
            if (shows)
            {
                _mayBeSelected = !selector && code > ' ';
            }

            return shows;
        }

        /// <summary>The text without them.</summary>
        internal static string Without(string text)
        {
            var unseen = new UnseenCharacters();
            StringBuilder? kept = null;
            for (int i = 0; i < text.Length; i++)
            {
                int length = char.IsSurrogatePair(text, i) ? 2 : 1;
                if (!unseen.Shows(length == 2 ? char.ConvertToUtf32(text, i) : text[i]))
                {
                    kept ??= new StringBuilder(text, 0, i, text.Length);
                }
                else
                {
                    kept?.Append(text, i, length);
                }

                i += length - 1;
            }

            return kept == null ? text : kept.ToString();
        }

        private static bool IsControl(int code) => code == 0x7F || (code < ' ' && "\t\n\v\f\r".IndexOf((char)code) < 0);

        /// <summary>A space without width, the signs that join words and formulas, and the mark that a file begins with.</summary>
        private static bool HasNoWidth(int code) => code == 0x200B || (code >= 0x2060 && code <= 0x2064) || code == 0xFEFF;
    }
}
