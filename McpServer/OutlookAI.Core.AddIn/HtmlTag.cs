// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Net;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The tags of an HTML text and the attributes in them, as a mail program reads them.</summary>
    internal static class HtmlTag
    {
        /// <summary>
        /// A whole tag as a regular expression. A <c>&gt;</c> in a quoted value does not end it, but for a value whose quote
        /// never closes. A <c>&lt;</c> before anything but a name is text.
        /// </summary>
        internal const string Pattern =
            @"<(?=[A-Za-z/!?])(?:(?>(?:[^>=]+|=\s*(?:""[^""]*""|'[^']*')|=)+)>|[^>]+>)";

        internal static readonly Regex Any = new Regex(
            Pattern, RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromSeconds(2));

        private static readonly Regex Attribute = new Regex(
            @"(?<=[\s""'/])(?<name>[^\s""'<>/=]+)\s*=\s*(?:""(?<value>[^""]*)""|'(?<value>[^']*)'|(?<value>[^\s>]+))",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>The attributes of a tag in their order: the name in small letters, and the value with HTML's own spelling undone.</summary>
        internal static IEnumerable<KeyValuePair<string, string>> Attributes(string tag)
        {
            foreach (Match attribute in Attribute.Matches(tag))
            {
                yield return new KeyValuePair<string, string>(
                    attribute.Groups["name"].Value.ToLowerInvariant(), WebUtility.HtmlDecode(attribute.Groups["value"].Value));
            }
        }
    }
}
