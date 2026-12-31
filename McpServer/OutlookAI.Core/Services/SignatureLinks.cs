// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The links of a signature that still go where they went when the address shown over them was changed:
    /// <c>replace</c> changes what a person reads and never the markup, so <c>jan@new.example</c> can stand over
    /// <c>mailto:jan@old.example</c>. Pure logic; nothing here changes a link.
    /// </summary>
    internal static class SignatureLinks
    {
        /// <summary>How many digits at the end make two telephone numbers one: the way a country is written differs too much.</summary>
        private const int TelephoneDigits = 7;

        private static readonly Regex RtfLink = new Regex(
            @"HYPERLINK\s*""(?<v>[^""]+)""", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>Something with a dot or an @ inside: an e-mail address, a host name, a web address.</summary>
        private static readonly Regex Address = new Regex(
            @"[^\s<>()\[\]{}""',;]*\w[.@]\w[^\s<>()\[\]{}""',;]*", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));

        private static readonly Regex Scheme = new Regex(
            @"\A(?:[a-z][a-z0-9+\-]*:)?(?://)?(?:www\.)?", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));

        /// <summary>Where the links of an HTML and an RTF rendition go, each as it is written; either may be null.</summary>
        internal static IReadOnlyList<string> In(string? html, string? rtf)
        {
            IEnumerable<string> links = SignaturePictureFolder.References(html).Where(r => r.Key == "href").Select(r => r.Value)
                .Where(link => link.IndexOf(':') >= 0);
            if (rtf != null)
            {
                links = links.Concat(RtfLink.Matches(rtf.Replace("\r", string.Empty).Replace("\n", string.Empty))
                    .Cast<Match>().Select(m => m.Groups["v"].Value));
            }

            return links.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }

        /// <summary>The links among <paramref name="links"/> on an address that <paramref name="edit"/> takes out of the text.</summary>
        internal static IReadOnlyList<string> LeftBehind(SignatureTextEdit edit, IReadOnlyList<string> links)
        {
            string replacement = edit.Replace ?? string.Empty;
            List<string> gone = Address.Matches(edit.Find).Cast<Match>().Select(m => Bare(m.Value))
                .Where(address => address.Length > 0 && replacement.IndexOf(address, StringComparison.OrdinalIgnoreCase) < 0)
                .ToList();
            string? number = LastDigits(edit.Find);
            if (number == LastDigits(replacement))
            {
                number = null;
            }

            return links.Where(link =>
                gone.Any(address => Holds(Bare(link), address))
                || (number != null && link.StartsWith("tel:", StringComparison.OrdinalIgnoreCase) && LastDigits(link) == number)).ToList();
        }

        private static string Bare(string address)
        {
            string plain;
            try
            {
                plain = Uri.UnescapeDataString(address.Trim());
            }
            catch (UriFormatException)
            {
                plain = address.Trim();
            }

            return Scheme.Replace(plain, string.Empty).TrimEnd('/', '.');
        }

        /// <summary>Whether a link names an address, and not merely one that ends or begins with the same letters.</summary>
        private static bool Holds(string link, string address)
        {
            return Regex.IsMatch(link, @"(?<![\w\-])" + Regex.Escape(address) + @"(?![\w\-])",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));
        }

        private static string? LastDigits(string text)
        {
            string digits = new string(text.Where(c => c >= '0' && c <= '9').ToArray());
            return digits.Length < TelephoneDigits ? null : digits.Substring(digits.Length - TelephoneDigits);
        }
    }
}
