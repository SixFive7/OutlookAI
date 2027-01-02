// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One signature as installed in the folder Outlook keeps them in.</summary>
    public sealed class SignatureInfo
    {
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

        /// <summary>The files' name without its extension, which is what Outlook shows.</summary>
        public string Name { get; }

        /// <summary>The first lines of its text, to tell its language and purpose by.</summary>
        public string? Excerpt { get; }

        public string? HtmlPath { get; }

        public string? RtfPath { get; }

        public string? TextPath { get; }

        /// <summary>The folder with the HTML's pictures (<see cref="SignaturePictureFolder"/>), when it exists.</summary>
        public string? ResourceDirectory { get; }

        public int PictureCount { get; }

        /// <summary>The file that goes into a mail: the .htm, else the .rtf, else the .txt.</summary>
        public string? PreferredFilePath => HtmlPath ?? RtfPath ?? TextPath;

        /// <summary>
        /// The account this signature belongs to by its name, <c>Name (address)</c>, as Outlook's copy of a roaming
        /// one has it; null for one of this PC.
        /// </summary>
        public string? ScopeAccount => SignatureRoaming.AccountSuffixOf(Name);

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

    /// <summary>The three files Outlook keeps of a signature, one per mail format, by name.</summary>
    public static class SignatureFormats
    {
        /// <summary>The .htm, for HTML mail.</summary>
        public const string Html = "html";

        /// <summary>The .rtf, for rich-text mail.</summary>
        public const string Rtf = "rtf";

        /// <summary>The .txt, for plain-text mail.</summary>
        public const string Text = "text";

        public static readonly IReadOnlyList<string> All = Array.AsReadOnly(new[] { Html, Rtf, Text });
    }

    /// <summary>
    /// Reads the signature files in the folder Outlook uses (<see cref="SignatureFolder"/>): names, formats, pictures and
    /// short excerpts. Nothing of their content is logged. Which account uses which signature is
    /// <see cref="SignatureEnvironment"/>.
    /// </summary>
    public static class SignatureCatalog
    {
        public const int ExcerptMaxChars = 160;

        /// <summary>How the name of every signature that the live tests make begins; what they clean up is known by it.</summary>
        public const string TestSignaturePrefix = "OutlookAI-McpTest-";

        private static readonly string[] SignatureExtensions = { ".htm", ".html", ".rtf", ".txt" };

        private static readonly string[] PictureExtensions =
        {
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".emz", ".wmz", ".svg", ".webp",
        };

        /// <summary>The folder Outlook uses at this moment (<see cref="SignatureFolder"/>).</summary>
        public static string DefaultSignatureDirectory => SignatureFolder.CurrentPath;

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
        /// The installed signatures, sorted by name; none when the folder is not there. <paramref name="directory"/> is for tests.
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

        /// <summary>By its name, in any case; null when there is none of that name.</summary>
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
        /// The first two lines with text of the .txt, else of the HTML, else of the RTF, no longer than
        /// <see cref="ExcerptMaxChars"/>. Null when none can be read.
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
        /// One file's whole text, decoded the way it was written (<see cref="SignatureText"/>): the .txt as it is, the HTML and
        /// the RTF converted. Null when the file is absent or cannot be read.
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
