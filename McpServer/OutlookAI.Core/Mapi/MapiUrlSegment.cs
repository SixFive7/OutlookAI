// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Text;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// How Outlook spells the name of a store or a folder in an index address, and back. Five characters are percent-encoded:
    /// <c>%</c> as <c>%25</c>, <c>/</c> as <c>%2F</c>, <c>\</c> as <c>%5C</c>, <c>*</c> as <c>%2A</c> and <c>?</c> as <c>%3F</c>
    /// (Microsoft, <i>About MAPI URLs for Notification-Based Indexing</i>; Office LTSC 2024 does it so). All else stays as it is,
    /// a space and an accented letter too. The index's display paths, such as <c>System.ItemFolderPathDisplay</c>, have the names
    /// themselves.
    /// <para>
    /// An address made with the plain name of a folder called <c>50% off</c> finds nothing, without an error. And the name in an
    /// address, when it is not read back, is one that no folder in Outlook has.
    /// </para>
    /// <para>
    /// Each way goes through the name once. To replace the characters one after the other would give a folder called <c>%2A</c>,
    /// which is spelled <c>%252A</c>, another name.
    /// </para>
    /// </summary>
    public static class MapiUrlSegment
    {
        /// <summary>The five, in Microsoft's order.</summary>
        public const string EncodedCharacters = "%/\\*?";

        private static readonly char[] Encoded = EncodedCharacters.ToCharArray();

        /// <summary>The four of them that a part of a path joined with <c>/</c> can hold.</summary>
        private static readonly char[] InSegmentCharacters = { '%', '\\', '*', '?' };

        /// <summary>The name as an index address spells it, with the hex digits in capitals.</summary>
        public static string Encode(string name)
        {
            if (name == null)
            {
                throw new ArgumentNullException(nameof(name));
            }

            if (name.IndexOfAny(Encoded) < 0)
            {
                return name;
            }

            StringBuilder encoded = new StringBuilder(name.Length + 8);
            foreach (char c in name)
            {
                switch (c)
                {
                    case '%':
                        encoded.Append("%25");
                        break;
                    case '/':
                        encoded.Append("%2F");
                        break;
                    case '\\':
                        encoded.Append("%5C");
                        break;
                    case '*':
                        encoded.Append("%2A");
                        break;
                    case '?':
                        encoded.Append("%3F");
                        break;
                    default:
                        encoded.Append(c);
                        break;
                }
            }

            return encoded.ToString();
        }

        /// <summary>
        /// A folder's path as an index address spells it: each part encoded, and the <c>/</c> between them kept. A <c>/</c> in
        /// the name of a folder cannot be told from those, so it stays one too.
        /// </summary>
        public static string EncodePath(string path)
        {
            if (path == null)
            {
                throw new ArgumentNullException(nameof(path));
            }

            if (path.IndexOfAny(InSegmentCharacters) < 0)
            {
                return path;
            }

            string[] segments = path.Split('/');
            for (int i = 0; i < segments.Length; i++)
            {
                segments[i] = Encode(segments[i]);
            }

            return string.Join("/", segments);
        }

        /// <summary>
        /// The name that a part of an index address spells; the hex digits can be small letters. A <c>%</c> that does not begin
        /// one of the five stays as it is.
        /// </summary>
        public static string Decode(string segment)
        {
            if (segment == null)
            {
                throw new ArgumentNullException(nameof(segment));
            }

            int first = segment.IndexOf('%');
            if (first < 0)
            {
                return segment;
            }

            StringBuilder decoded = new StringBuilder(segment.Length);
            decoded.Append(segment, 0, first);
            int i = first;
            while (i < segment.Length)
            {
                char c = segment[i];
                if (c == '%' && i + 2 < segment.Length && TryDecodeEscape(segment[i + 1], segment[i + 2], out char escaped))
                {
                    decoded.Append(escaped);
                    i += 3;
                    continue;
                }

                decoded.Append(c);
                i++;
            }

            return decoded.ToString();
        }

        private static bool TryDecodeEscape(char high, char low, out char escaped)
        {
            escaped = '\0';
            switch (char.ToUpperInvariant(high))
            {
                case '2':
                    switch (char.ToUpperInvariant(low))
                    {
                        case '5':
                            escaped = '%';
                            return true;
                        case 'F':
                            escaped = '/';
                            return true;
                        case 'A':
                            escaped = '*';
                            return true;
                        default:
                            return false;
                    }

                case '3':
                    if (char.ToUpperInvariant(low) == 'F')
                    {
                        escaped = '?';
                        return true;
                    }

                    return false;

                case '5':
                    if (char.ToUpperInvariant(low) == 'C')
                    {
                        escaped = '\\';
                        return true;
                    }

                    return false;

                default:
                    return false;
            }
        }
    }
}
