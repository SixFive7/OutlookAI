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
    internal static class UnseenCharacters
    {
        private const int BlackFlag = 0x1F3F4;
        private const int FirstTag = 0xE0000;
        private const int LastTag = 0xE007F;

        /// <summary>The flag of Scotland is a black flag, five tags and an end tag; no flag has more.</summary>
        private const int MostTagsOfAFlag = 7;

        /// <summary>
        /// The text without them. The tags of a flag stay, because they are what makes it that flag, and so does one variation
        /// selector behind a character, which says how that is drawn. What joins two characters or keeps them apart (U+200C, U+200D)
        /// stays too: Persian and many an emoji need it.
        /// </summary>
        internal static string Without(string text)
        {
            StringBuilder? kept = null;
            int tagsLeft = 0;
            bool mayBeSelected = false;
            for (int i = 0; i < text.Length; i++)
            {
                bool pair = char.IsSurrogatePair(text, i);
                int code = pair ? char.ConvertToUtf32(text, i) : text[i];
                bool tag = code >= FirstTag && code <= LastTag;
                bool selector = (code >= 0xFE00 && code <= 0xFE0F) || (code >= 0xE0100 && code <= 0xE01EF);
                tagsLeft = code == BlackFlag ? MostTagsOfAFlag : tag ? tagsLeft - 1 : 0;
                int length = pair ? 2 : 1;
                if ((tag && tagsLeft < 0) || (selector && !mayBeSelected) || IsControl(code) || HasNoWidth(code))
                {
                    kept ??= new StringBuilder(text, 0, i, text.Length);
                    tagsLeft = 0;
                }
                else
                {
                    kept?.Append(text, i, length);
                    mayBeSelected = !selector && code > ' ';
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
