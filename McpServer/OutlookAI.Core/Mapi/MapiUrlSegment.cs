// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Text.RegularExpressions;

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

        private static readonly Regex Plain = new Regex(@"[%/\\*?]", RegexOptions.CultureInvariant);

        private static readonly Regex Escaped = new Regex("%(25|2F|5C|2A|3F)", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        /// <summary>The name as an index address spells it, with the hex digits in capitals.</summary>
        public static string Encode(string name) =>
            Plain.Replace(name, m => "%" + ((int)m.Value[0]).ToString("X2", CultureInfo.InvariantCulture));

        /// <summary>
        /// A folder's path as an index address spells it: each part encoded, and the <c>/</c> between them kept. A <c>/</c> in
        /// the name of a folder cannot be told from those, so it stays one too.
        /// </summary>
        public static string EncodePath(string path) => Encode(path).Replace("%2F", "/", StringComparison.Ordinal);

        /// <summary>
        /// The name that a part of an index address spells; the hex digits can be small letters. A <c>%</c> that does not begin
        /// one of the five stays as it is.
        /// </summary>
        public static string Decode(string segment) =>
            Escaped.Replace(segment, m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
    }
}
