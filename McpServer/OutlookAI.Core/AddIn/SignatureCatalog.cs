// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One signature as installed in the Outlook Signatures folder (data only).
    /// </summary>
    public sealed class SignatureInfo
    {
        /// <summary>Creates a signature descriptor.</summary>
        public SignatureInfo(
            string name,
            string? excerpt,
            string? htmlPath,
            string? rtfPath,
            string? textPath,
            string? resourceDirectory = null,
            int pictureCount = 0)
        {
            Name = name;
            Excerpt = excerpt;
            HtmlPath = htmlPath;
            RtfPath = rtfPath;
            TextPath = textPath;
            ResourceDirectory = resourceDirectory;
            PictureCount = pictureCount;
        }

        /// <summary>Signature name (file base name - what Outlook shows in its pickers).</summary>
        public string Name { get; }

        /// <summary>Short plain-text excerpt (first lines) for language/purpose detection.</summary>
        public string? Excerpt { get; }

        /// <summary>Full path of the .htm rendition (preferred for insertion), when present.</summary>
        public string? HtmlPath { get; }

        /// <summary>Full path of the .rtf rendition, when present.</summary>
        public string? RtfPath { get; }

        /// <summary>Full path of the .txt rendition, when present.</summary>
        public string? TextPath { get; }

        /// <summary>The folder holding the HTML rendition's pictures (<see cref="SignaturePictureFolder"/>), when it exists.</summary>
        public string? ResourceDirectory { get; }

        /// <summary>How many picture files <see cref="ResourceDirectory"/> holds.</summary>
        public int PictureCount { get; }

        /// <summary>The best rendition for Word InsertFile: .htm, then .rtf, then .txt.</summary>
        public string? PreferredFilePath => HtmlPath ?? RtfPath ?? TextPath;

        /// <summary>
        /// The account this signature belongs to when its name is shaped like Outlook's local copy of
        /// a roaming signature, <c>Name (address)</c>; null for a signature of this device.
        /// </summary>
        public string? ScopeAccount => SignatureRoaming.AccountSuffixOf(Name);

        /// <summary>The renditions present, in the answers' vocabulary: html, rtf, text.</summary>
        public IReadOnlyList<string> Formats
        {
            get
            {
                List<string> formats = new List<string>(3);
                if (HtmlPath != null)
                {
                    formats.Add(SignatureFormats.Html);
                }

                if (RtfPath != null)
                {
                    formats.Add(SignatureFormats.Rtf);
                }

                if (TextPath != null)
                {
                    formats.Add(SignatureFormats.Text);
                }

                return formats;
            }
        }
    }

    /// <summary>The three renditions Outlook keeps of a signature, one per mail format, by name.</summary>
    public static class SignatureFormats
    {
        /// <summary>The .htm rendition, used by HTML mail.</summary>
        public const string Html = "html";

        /// <summary>The .rtf rendition, used by Rich Text mail.</summary>
        public const string Rtf = "rtf";

        /// <summary>The .txt rendition, used by plain-text mail.</summary>
        public const string Text = "text";

        /// <summary>All three, in the order they are reported.</summary>
        public static readonly IReadOnlyList<string> All = Array.AsReadOnly(new[] { Html, Rtf, Text });
    }

    /// <summary>
    /// Reads the signature files in the folder Outlook uses (<see cref="SignatureFolder"/>): names,
    /// renditions, pictures and short plain-text excerpts. Content is never logged. Pure
    /// filesystem - no COM, no registry beyond the folder value, safe on any machine, host-neutral
    /// (v3.MD section 0.5.2). Which account uses which signature is <see cref="SignatureEnvironment"/>.
    /// </summary>
    public static class SignatureCatalog
    {
        /// <summary>Maximum excerpt length (payload discipline).</summary>
        public const int ExcerptMaxChars = 160;

        /// <summary>Prefix of the throwaway test signatures live tests may create (S3 cleanup set).</summary>
        public const string TestSignaturePrefix = "OutlookAI-McpTest-";

        private static readonly string[] SignatureExtensions = { ".htm", ".html", ".rtf", ".txt" };

        private static readonly string[] PictureExtensions =
        {
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".emz", ".wmz", ".svg", ".webp",
        };

        /// <summary>
        /// The Outlook signatures directory, resolved NOW from the value Outlook records
        /// (<see cref="SignatureFolder"/>) - <c>%APPDATA%\Microsoft\Signatures</c> only when none is.
        /// </summary>
        public static string DefaultSignatureDirectory => SignatureFolder.CurrentPath;

        /// <summary>True when a file name is a picture by its extension.</summary>
        public static bool IsPictureFile(string? fileName)
        {
            string extension = Path.GetExtension(fileName ?? string.Empty);
            return PictureExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Whether any signature is installed: the first file that is one answers it, and none is opened. For a pane that is
        /// being built on Outlook's own thread, where <see cref="ListSignatures"/> would read every signature first.
        /// </summary>
        public static bool AnySignature(string? directory = null)
        {
            string root = directory ?? DefaultSignatureDirectory;
            return Directory.Exists(root) && Directory.EnumerateFiles(root).Any(IsSignatureFile);
        }

        private static bool IsSignatureFile(string file) =>
            SignatureExtensions.Contains(Path.GetExtension(file), StringComparer.OrdinalIgnoreCase)
            && Path.GetFileNameWithoutExtension(file).Length > 0;

        /// <summary>
        /// Enumerates the installed signatures (name-sorted). Missing directory =>
        /// empty list. <paramref name="directory"/> overrides the resolved folder for tests.
        /// </summary>
        public static IReadOnlyList<SignatureInfo> ListSignatures(string? directory = null)
        {
            string root = directory ?? DefaultSignatureDirectory;
            if (!Directory.Exists(root))
            {
                return Array.Empty<SignatureInfo>();
            }

            Dictionary<string, Dictionary<string, string>> byName =
                new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
            foreach (string file in Directory.GetFiles(root).Where(IsSignatureFile))
            {
                string name = Path.GetFileNameWithoutExtension(file);
                if (!byName.TryGetValue(name, out Dictionary<string, string>? files))
                {
                    files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    byName[name] = files;
                }

                files[Path.GetExtension(file).ToLowerInvariant()] = file;
            }

            IReadOnlyList<string> folders = SignaturePictureFolder.NamesIn(root);
            List<SignatureInfo> result = new List<SignatureInfo>(byName.Count);
            foreach (KeyValuePair<string, Dictionary<string, string>> pair in byName.OrderBy(p => p.Key, StringComparer.OrdinalIgnoreCase))
            {
                string? html = pair.Value.TryGetValue(".htm", out string? htm) ? htm
                    : pair.Value.TryGetValue(".html", out string? htmlAlt) ? htmlAlt : null;
                string? rtf = pair.Value.TryGetValue(".rtf", out string? rtfPath) ? rtfPath : null;
                string? text = pair.Value.TryGetValue(".txt", out string? txtPath) ? txtPath : null;

                // The HTML is read for it only where a folder can be this signature's: this list is asked for often.
                string? pictureFolder = folders.Any(folder => SignaturePictureFolder.MayBeOf(folder, pair.Key))
                    ? SignaturePictureFolder.Of(root, pair.Key, html).Path
                    : null;
                pictureFolder = Directory.Exists(pictureFolder) ? pictureFolder : null;
                result.Add(new SignatureInfo(
                    pair.Key, TryReadExcerpt(text, html, rtf), html, rtf, text, pictureFolder,
                    pictureFolder != null ? CountPictures(pictureFolder) : 0));
            }

            return result;
        }

        /// <summary>
        /// Resolves a signature by name (case-insensitive). Returns null when no
        /// signature of that name exists.
        /// </summary>
        public static SignatureInfo? TryResolve(string name, string? directory = null)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                return null;
            }

            return ListSignatures(directory)
                .FirstOrDefault(s => string.Equals(s.Name, name.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Short plain-text excerpt of a signature: the first two non-empty lines of the .txt
        /// rendition, else of the HTML converted to text, else of the RTF's text - each decoded the
        /// way it was written (<see cref="SignatureText"/>). Capped at <see cref="ExcerptMaxChars"/>.
        /// Null when nothing is readable.
        /// </summary>
        public static string? TryReadExcerpt(string? textPath, string? htmlPath, string? rtfPath = null)
        {
            string? plain = TryReadPlainText(new[] { textPath, htmlPath, rtfPath }.FirstOrDefault(path => path != null && File.Exists(path)));
            if (string.IsNullOrWhiteSpace(plain))
            {
                return null;
            }

            List<string> lines = new List<string>(2);
            foreach (string rawLine in plain!.Split('\n'))
            {
                string line = rawLine.Trim().Trim('\uFEFF', '\uFFFE');
                if (line.Length > 0)
                {
                    lines.Add(line);
                    if (lines.Count == 2)
                    {
                        break;
                    }
                }
            }

            if (lines.Count == 0)
            {
                return null;
            }

            return TextCut.Start(string.Join(" / ", lines), ExcerptMaxChars);
        }

        /// <summary>
        /// One rendition's whole text, decoded the way it was written (<see cref="SignatureText"/>): the .txt as it is,
        /// the HTML and the RTF converted. Null when the file is absent or cannot be read.
        /// </summary>
        public static string? TryReadPlainText(string? path) => TryReadPlainText(path, out _);

        /// <summary>The same, with the number of pictures and lines across the page that the file puts in a mail.</summary>
        internal static string? TryReadPlainText(string? path, out int pictures)
        {
            pictures = 0;
            try
            {
                if (path == null || !File.Exists(path))
                {
                    return null;
                }

                switch (Path.GetExtension(path).ToLowerInvariant())
                {
                    case ".txt":
                        return SignatureText.ReadText(path).Text;
                    case ".rtf":
                        string rtf = SignatureText.ReadRtf(path).Text;
                        pictures = Regex.Matches(rtf, @"\\pict\b").Count;
                        return SignatureRtf.ToPlainText(rtf);
                    default:
                        string html = SignatureText.ReadHtml(path).Text;
                        pictures = Regex.Matches(html, @"<(?:img|hr)\b", RegexOptions.IgnoreCase).Count;
                        return HtmlToText.Convert(html);
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException or ArgumentException)
            {
                return null;
            }
        }

        private static int CountPictures(string resourceDirectory)
        {
            try
            {
                return Directory.GetFiles(resourceDirectory).Count(f => IsPictureFile(Path.GetFileName(f)));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return 0;
            }
        }
    }
}
