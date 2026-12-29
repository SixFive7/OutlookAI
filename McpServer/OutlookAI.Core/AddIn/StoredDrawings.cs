using System;
using System.Collections.Generic;
using System.Net;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The floating drawings in a mail's stored HTML - text boxes, arrows, pictures the text runs around. Word writes each in
    /// a comment for itself, <c>&lt;!--[if gte vml 1]&gt;</c>, placed on the page; a picture in the line stands there too,
    /// without a place. What Word shows of a draft can be held against these before anything is written in it.
    /// </summary>
    internal static class StoredDrawings
    {
        private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline;

        private static readonly Regex ForWord = new Regex(@"^<!--\[if [^\]]*\bvml\b", Options);

        /// <summary>A drawing, or a group of them; the quoted values of its attributes may hold a "&gt;".</summary>
        private static readonly Regex Element = new Regex(
            @"<(?<close>/?)v:(?<name>group|shape|rect|roundrect|oval|line|polyline|curve|arc|image)\b(?<attributes>(?:""[^""]*""|'[^']*'|[^>""'])*)>", Options);

        private static readonly Regex Placed = new Regex(@"\bstyle\s*=\s*(?:""[^""]*position:\s*absolute|'[^']*position:\s*absolute)", Options);

        private static readonly Regex Id = new Regex(@"(?<![\w:])id\s*=\s*(?:""(?<id>[^""]*)""|'(?<id>[^']*)'|(?<id>[^\s>]+))", Options);

        /// <summary>How Word writes a character that an id cannot hold: <c>_x0020_</c> for a space.</summary>
        private static readonly Regex Escaped = new Regex("_x([0-9a-f]{4})_", Options);

        /// <summary>
        /// The names of the floating drawings in one comment of the HTML, as Word calls them ("Text Box 1"), from the top; a
        /// group is one. Empty for a comment that holds none.
        /// </summary>
        internal static IReadOnlyList<string> NamesIn(string comment)
        {
            List<string> names = new List<string>();
            if (!ForWord.IsMatch(comment))
            {
                return names;
            }

            int inGroups = 0;
            foreach (Match element in Element.Matches(comment))
            {
                bool group = string.Equals(element.Groups["name"].Value, "group", StringComparison.OrdinalIgnoreCase);
                if (element.Groups["close"].Length > 0)
                {
                    inGroups -= group && inGroups > 0 ? 1 : 0;
                    continue;
                }

                string attributes = element.Groups["attributes"].Value;
                if (inGroups == 0 && Placed.IsMatch(attributes))
                {
                    names.Add(NameOf(attributes));
                }

                inGroups += group && !attributes.EndsWith("/", StringComparison.Ordinal) ? 1 : 0;
            }

            return names;
        }

        private static string NameOf(string attributes)
        {
            // _x0000_s1031 is a number of Word's own, for a drawing without a name.
            string id = WebUtility.HtmlDecode(Id.Match(attributes).Groups["id"].Value).Trim();
            return id.Length == 0 || id.StartsWith("_x0000_", StringComparison.OrdinalIgnoreCase)
                ? "a drawing"
                : Escaped.Replace(id, found => ((char)Convert.ToInt32(found.Groups[1].Value, 16)).ToString()).Trim();
        }
    }
}
