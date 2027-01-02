// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The body of the RTF that a new signature gets from its HTML (<see cref="SignatureRtf.FromHtml"/>).</summary>
    internal static class HtmlToRtf
    {
        private static readonly Regex HtmlToken = new Regex(
            @"<!--.*?-->|<![^>]*>|<(?<close>/)?(?<tag>[A-Za-z][A-Za-z0-9:]*)(?<attrs>[^>]*)>|(?<text>[^<]+)|<",
            RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex HtmlAttribute = new Regex(
            @"(?<name>[A-Za-z_:][-A-Za-z0-9_:.]*)\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)'|(?<v>[^\s>]+))",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        internal static string Body(string html, Func<string, byte[]?> pictureFile, ICollection<string>? leftOut)
        {
            StringBuilder rtf = new StringBuilder(html.Length);
            Stack<string> open = new Stack<string>();
            int skipDepth = 0;
            bool lastWasBreak = true;
            foreach (Match token in HtmlToken.Matches(html))
            {
                if (token.Value.StartsWith("<!", StringComparison.Ordinal))
                {
                    continue;
                }

                if (token.Groups["text"].Success)
                {
                    if (skipDepth > 0)
                    {
                        continue;
                    }

                    // HTML's own white space, which shows as one space. A no-break space is a letter like any other: a blank
                    // line is a paragraph with one in it.
                    string text = Regex.Replace(
                        WebUtility.HtmlDecode(token.Groups["text"].Value), @"[ \t\r\n\f]+", " ", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));
                    if (lastWasBreak)
                    {
                        text = text.TrimStart(' ');
                    }

                    if (text.Length > 0)
                    {
                        rtf.Append(SignatureRtf.EscapeText(text));
                        lastWasBreak = false;
                    }

                    continue;
                }

                if (!token.Groups["tag"].Success)
                {
                    continue;
                }

                string tag = token.Groups["tag"].Value.ToLowerInvariant();
                bool closing = token.Groups["close"].Success;
                if (tag == "head" || tag == "style" || tag == "script" || tag == "title" || tag == "xml")
                {
                    skipDepth = Math.Max(0, skipDepth + (closing ? -1 : 1));
                    continue;
                }

                if (skipDepth > 0)
                {
                    continue;
                }

                switch (tag)
                {
                    case "br":
                        rtf.Append(@"\line ");
                        lastWasBreak = true;
                        break;
                    case "p":
                    case "div":
                    case "h1":
                    case "h2":
                    case "h3":
                    case "h4":
                    case "h5":
                    case "h6":
                    case "li":
                    case "tr":
                    case "table":
                        if (closing && !lastWasBreak)
                        {
                            rtf.Append(@"\par ");
                            lastWasBreak = true;
                        }

                        break;
                    case "td":
                    case "th":
                        if (closing)
                        {
                            rtf.Append(@"\tab ");
                        }

                        break;
                    case "b":
                    case "strong":
                    case "i":
                    case "em":
                    case "u":
                    case "a":
                        if (!closing)
                        {
                            string attrs = token.Groups["attrs"].Value;
                            string? href = tag == "a" ? Attribute(attrs, "href") : null;
                            if (href != null && (href.StartsWith("http", StringComparison.OrdinalIgnoreCase)
                                || href.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)))
                            {
                                rtf.Append(@"{\field{\*\fldinst HYPERLINK """).Append(SignatureRtf.EscapeText(href).Replace("\"", "%22"))
                                    .Append(@"""}{\fldrslt {\ul ");
                                open.Push("}}}");
                            }
                            else
                            {
                                string control = tag == "b" || tag == "strong" ? @"{\b " : tag == "i" || tag == "em" ? @"{\i " : tag == "u" ? @"{\ul " : "{";
                                rtf.Append(control);
                                open.Push("}");
                            }
                        }
                        else if (open.Count > 0)
                        {
                            rtf.Append(open.Pop());
                        }

                        break;
                    case "img":
                        string? src = Attribute(token.Groups["attrs"].Value, "src");
                        byte[]? image = src == null ? null : pictureFile(src);
                        if (image != null && (SignaturePictures.IsPng(image) || SignaturePictures.IsJpeg(image)))
                        {
                            int? width = PixelAttribute(token.Groups["attrs"].Value, "width");
                            int? height = PixelAttribute(token.Groups["attrs"].Value, "height");
                            rtf.Append(SignatureRtf.PictureGroup(image, width, height));
                            lastWasBreak = false;
                        }
                        else if (src != null)
                        {
                            leftOut?.Add(src);
                        }

                        break;
                }
            }

            while (open.Count > 0)
            {
                rtf.Append(open.Pop());
            }

            return rtf.ToString();
        }

        private static string? Attribute(string attributes, string name)
        {
            foreach (Match attribute in HtmlAttribute.Matches(attributes))
            {
                if (string.Equals(attribute.Groups["name"].Value, name, StringComparison.OrdinalIgnoreCase))
                {
                    return WebUtility.HtmlDecode(attribute.Groups["v"].Value);
                }
            }

            return null;
        }

        private static int? PixelAttribute(string attributes, string name)
        {
            string? value = Attribute(attributes, name);
            return SignatureRtf.Pixels((value ?? string.Empty).Replace("px", string.Empty).Trim()) is int pixels && pixels > 0 ? pixels : (int?)null;
        }
    }
}
