// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What a signature would have Outlook get by itself each time it goes into a mail, other than its own pictures and those on
    /// the web: a file on another computer, which is then offered the person's sign-in, and what Word's own fields and objects bring
    /// in. An AI that wrote it may have taken it from a mail it read, so a change that adds one is refused.
    /// </summary>
    internal static class SignatureFetches
    {
        private static readonly Regex StyleSheet = new Regex(
            @"<style\b[^>]*>(?<css>.*?)</style\s*>",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex CssComment = new Regex(
            @"/\*.*?\*/", RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex CssEscape = new Regex(
            @"\\(?:(?<code>[0-9a-f]{1,6})\s?|(?<character>.))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex AddressInCss = new Regex(
            @"(?:\burl\s*\(|@import\s)\s*[""']?(?<address>[^""')\s;]+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex FieldInCss = new Regex(
            @"\bmso-field-code\s*:(?<code>[^;]*)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex FieldPart = new Regex(
            @"\bmso-element\s*:\s*field-(?<part>begin|separator|end)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>The fields of Word that bring in a file, a part of one or another program's data.</summary>
        private static readonly Regex FetchingField = new Regex(
            @"\A[\s""']*(?<kind>INCLUDEPICTURE|INCLUDETEXT|INCLUDE|IMPORT|LINK|DDEAUTO|DDE|DATABASE|RD)\b(?<rest>.*)\z",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>What a field names first, behind its switches: <c>\d</c>, <c>\* MERGEFORMAT</c>.</summary>
        private static readonly Regex FirstArgument = new Regex(
            @"\A\s*(?:\\(?:[a-z]|\*\s*\w+)\s+)*(?:""(?<argument>[^""]*)""|(?<argument>\S*))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>What an HTML has Outlook get, each as it is written.</summary>
        internal static IReadOnlyList<string> InHtml(string? html)
        {
            string text = html ?? string.Empty;
            List<string> found = new List<string>();
            List<string> styles = StyleSheet.Matches(text).Cast<Match>().Select(sheet => sheet.Groups["css"].Value).ToList();
            List<StringBuilder> fields = new List<StringBuilder>();
            int at = 0;
            foreach (Match tag in HtmlTag.Any.Matches(text))
            {
                fields.ForEach(field => field.Append(text, at, tag.Index - at));
                at = tag.Index + tag.Length;
                bool loadsItsLink = Regex.IsMatch(tag.Value, @"\A<(?:link|base)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                foreach (KeyValuePair<string, string> attribute in HtmlTag.Attributes(tag.Value))
                {
                    if (attribute.Key is "src" or "background" or "data" or "o:href" || (loadsItsLink && attribute.Key == "href"))
                    {
                        AddAddress(attribute.Value, found);
                    }
                    else if (attribute.Key == "style")
                    {
                        styles.Add(attribute.Value);
                        string part = FieldPart.Match(AsRead(attribute.Value)).Groups["part"].Value.ToLowerInvariant();
                        if (part == "begin")
                        {
                            fields.Add(new StringBuilder());
                        }
                        else if (part.Length > 0 && fields.Count > 0)
                        {
                            AddField(WebUtility.HtmlDecode(fields[fields.Count - 1].ToString()), found);
                            fields.RemoveAt(fields.Count - 1);
                        }
                    }
                }
            }

            fields.ForEach(field => AddField(WebUtility.HtmlDecode(field.ToString()), found));
            foreach (string css in styles)
            {
                // CSS has a "\" stand for the character after it, so "\\host" is a computer only to who does not follow that. Both are looked at.
                string read = AsRead(css);
                foreach (Match address in AddressInCss.Matches(read).Cast<Match>().Concat(AddressInCss.Matches(css).Cast<Match>()))
                {
                    AddAddress(address.Groups["address"].Value, found);
                }

                foreach (Match field in FieldInCss.Matches(read))
                {
                    AddField(field.Groups["code"].Value, found);
                }
            }

            return found;
        }

        /// <summary>What an RTF has Outlook get, each as it is written.</summary>
        internal static IReadOnlyList<string> InRtf(string? rtf)
        {
            string text = rtf ?? string.Empty;
            List<string> found = new List<string>();
            foreach (string code in SignatureRtf.TextsBehind(text, "fldinst"))
            {
                AddField(code, found);
            }

            // The value of a property of a drawing: one of them names a linked picture.
            foreach (string value in SignatureRtf.TextsBehind(text, "sv"))
            {
                AddAddress(value, found);
            }

            foreach (string template in SignatureRtf.TextsBehind(text, "template"))
            {
                if (IsOnAnotherComputer(template) || template.TrimStart().StartsWith("http", StringComparison.OrdinalIgnoreCase))
                {
                    found.Add(@"the template " + template.Trim());
                }
            }

            if (SignatureRtf.TextsBehind(text, "object").Any())
            {
                found.Add(@"an \object of another program");
            }

            return found;
        }

        private static void AddAddress(string address, List<string> found)
        {
            if (IsOnAnotherComputer(address))
            {
                found.Add(address.Trim());
            }
        }

        private static void AddField(string code, List<string> found)
        {
            Match field = FetchingField.Match(code);
            if (!field.Success)
            {
                return;
            }

            // A picture on the web is one like any other. Word writes each "\" of an address in a field twice.
            string address = FirstArgument.Match(field.Groups["rest"].Value).Groups["argument"].Value;
            bool picture = field.Groups["kind"].Value.ToUpperInvariant() is "INCLUDEPICTURE" or "IMPORT";
            if (!picture || IsOnAnotherComputer(address) || IsOnAnotherComputer(address.Replace(@"\\", @"\")))
            {
                found.Add("the field " + code.Trim(' ', '\t', '\r', '\n', '"', '\''));
            }
        }

        /// <summary>
        /// Whether an address names a file on a computer by its name: <c>//host/logo.png</c>, which a browser reads as a web address
        /// and Windows as such a file, <c>\\host\share</c> and <c>file:</c> with anything but a drive.
        /// </summary>
        private static bool IsOnAnotherComputer(string address)
        {
            string path = address.Trim();
            try
            {
                path = Uri.UnescapeDataString(path);
            }
            catch (UriFormatException)
            {
                // Not percent-encoded after all: as it is written.
            }

            path = path.Replace('\\', '/');
            if (!path.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
            {
                return path.StartsWith("//", StringComparison.Ordinal);
            }

            path = path.Substring("file:".Length).TrimStart('/');
            return path.Length < 2 || !char.IsAsciiLetter(path[0]) || path[1] is not (':' or '|');
        }

        /// <summary>A style as a reader takes it: without its comments, and every character as itself.</summary>
        private static string AsRead(string css) =>
            CssEscape.Replace(CssComment.Replace(css, string.Empty), escape =>
            {
                string code = escape.Groups["code"].Value;
                return code.Length == 0 ? escape.Groups["character"].Value
                    : int.Parse(code, NumberStyles.HexNumber, CultureInfo.InvariantCulture) is int value && value > 0 && value <= char.MaxValue
                        ? ((char)value).ToString()
                        : string.Empty;
            });
    }
}
