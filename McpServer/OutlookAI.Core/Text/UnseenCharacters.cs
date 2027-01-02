// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Text;

namespace OutlookAI.Core.Text
{
    /// <summary>
    /// Characters that a mail does not show. Unicode has a second, invisible alphabet (its tags, U+E0020 and on) in which a text can spell
    /// words that no person sees and every program reads. And the control characters are marks of Word's own: three of them bound a
    /// field, another ends a cell.
    /// </summary>
    internal static class UnseenCharacters
    {
        private const int BlackFlag = 0x1F3F4;
        private const int FirstTag = 0xE0000;
        private const int LastTag = 0xE007F;

        /// <summary>The flag of Scotland is a black flag, five tags and an end tag; no flag has more.</summary>
        private const int MostTagsOfAFlag = 7;

        /// <summary>The text without them. The tags of a flag stay, because they are what makes it that flag.</summary>
        internal static string Without(string text)
        {
            StringBuilder? kept = null;
            int tagsLeft = 0;
            for (int i = 0; i < text.Length; i++)
            {
                bool pair = char.IsSurrogatePair(text, i);
                int code = pair ? char.ConvertToUtf32(text, i) : text[i];
                bool tag = code >= FirstTag && code <= LastTag;
                tagsLeft = code == BlackFlag ? MostTagsOfAFlag : tag ? tagsLeft - 1 : 0;
                int length = pair ? 2 : 1;
                if ((tag && tagsLeft < 0) || code == 0x7F || (code < ' ' && "\t\n\v\f\r".IndexOf((char)code) < 0))
                {
                    kept ??= new StringBuilder(text, 0, i, text.Length);
                    tagsLeft = 0;
                }
                else
                {
                    kept?.Append(text, i, length);
                }

                i += length - 1;
            }

            return kept == null ? text : kept.ToString();
        }
    }
}
