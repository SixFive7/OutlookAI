// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The folder beside a signature's .htm that holds its pictures. Office names it after the signature and one word in the
    /// language of the Office that wrote it: <c>Name_files</c>, <c>Name_bestanden</c>, <c>Name-Dateien</c>,
    /// <c>Name_fichiers</c>, <c>Name.files</c>. No list of those words is kept: the signature's own files say which
    /// folder it is, the HTML by what it refers to and Word's <c>filelist.xml</c> by the document it names.
    /// </summary>
    public sealed class SignaturePictureFolder
    {
        /// <summary>The word a folder gets that OutlookAI makes: <c>Name_files</c>, an English Office's.</summary>
        public const string NewSuffix = "_files";

        private const string FileList = "filelist.xml";

        /// <summary>One separator and one word: <c>Jan-work_files</c> is a folder of 'Jan-work' and never one of 'Jan'.</summary>
        private static readonly Regex Suffix = new Regex(@"\A[_.\-]\p{L}+\z", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));

        private static readonly Regex Reference = new Regex(
            @"(?<attr>\b(?:src|href|background))\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)'|(?<v>[^\s>]+))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private static readonly Regex MainFile = new Regex(
            @"<o:MainFile\s+HRef\s*=\s*""(?<v>[^""]*)""", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));

        private SignaturePictureFolder(string directory, string name, IReadOnlyList<string> own)
        {
            Name = name;
            Path = System.IO.Path.Combine(directory, name);
            Own = own;
        }

        /// <summary>The folder's name: where the signature's pictures are, or where its first one goes.</summary>
        public string Name { get; }

        /// <summary>The folder, absolute. It need not exist.</summary>
        public string Path { get; }

        /// <summary>
        /// The folders on disk that are this signature's and nobody else's, absolute - what a delete takes along. One that the
        /// HTML only shows a picture from is not among them: another signature may show it too.
        /// </summary>
        public IReadOnlyList<string> Own { get; }

        /// <summary>
        /// The picture folder of the signature <paramref name="signatureName"/> in <paramref name="directory"/>, whose HTML is
        /// <paramref name="htmlPath"/> (null when it has none). Never throws for a file that cannot be read.
        /// </summary>
        public static SignaturePictureFolder Of(string directory, string signatureName, string? htmlPath)
        {
            List<string> onDisk = NamesIn(directory).Where(folder => MayBeOf(folder, signatureName)).ToList();
            List<KeyValuePair<string, string>> inHtml = FilesTheHtmlNames(htmlPath)
                .Where(reference => MayBeOf(reference.Key, signatureName)).ToList();
            string usual = signatureName + NewSuffix;

            bool IsOwn(string folder) =>
                SameName(folder, usual)
                || inHtml.Any(reference => SameName(reference.Key, folder) && SameName(reference.Value, FileList))
                || NamesTheSignature(System.IO.Path.Combine(directory, folder, FileList), signatureName);

            List<string> own = onDisk.Where(IsOwn).ToList();
            string? name = inHtml.Select(reference => reference.Key).FirstOrDefault(folder => onDisk.Any(there => SameName(there, folder)))
                ?? inHtml.Select(reference => reference.Key).FirstOrDefault()
                ?? own.FirstOrDefault(folder => SameName(folder, usual))
                ?? own.FirstOrDefault();
            return new SignaturePictureFolder(
                directory, name ?? usual, own.Select(folder => System.IO.Path.Combine(directory, folder)).ToList());
        }

        /// <summary>The names of the folders in a signature folder; none when it cannot be read.</summary>
        public static IReadOnlyList<string> NamesIn(string directory)
        {
            try
            {
                return Directory.Exists(directory)
                    ? Directory.GetDirectories(directory).Select(folder => System.IO.Path.GetFileName(folder)).ToList()
                    : new List<string>();
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return new List<string>();
            }
        }

        /// <summary>Whether a folder's name is the signature's with one word behind it, in whatever language.</summary>
        public static bool MayBeOf(string folderName, string signatureName)
        {
            return folderName.Length > signatureName.Length
                && folderName.StartsWith(signatureName, StringComparison.OrdinalIgnoreCase)
                && Suffix.IsMatch(folderName.Substring(signatureName.Length));
        }

        /// <summary>
        /// The references an HTML document makes, in order: the attribute (src, href, background) and its value as a reader
        /// takes it, with HTML's own spelling undone and percent signs as they are.
        /// </summary>
        internal static IEnumerable<KeyValuePair<string, string>> References(string? html)
        {
            foreach (Match match in Reference.Matches(html ?? string.Empty))
            {
                yield return new KeyValuePair<string, string>(
                    match.Groups["attr"].Value.ToLowerInvariant(), WebUtility.HtmlDecode(match.Groups["v"].Value.Trim()));
            }
        }

        /// <summary>
        /// The relative path a reference names, with <c>/</c> between folders and what stands behind <c>?</c> or <c>#</c>
        /// dropped, or null when it is no relative path: a web address, a drive, a server, a place in the document itself.
        /// </summary>
        internal static string? RelativePathOf(string? reference)
        {
            string value = (reference ?? string.Empty).Trim();
            int end = value.IndexOfAny(new[] { '?', '#' });
            value = end >= 0 ? value.Substring(0, end) : value;
            if (value.Length == 0 || value.IndexOf(':') >= 0)
            {
                return null;
            }

            try
            {
                value = Uri.UnescapeDataString(value);
            }
            catch (UriFormatException)
            {
                // Not percent-encoded after all: as it is written.
            }

            value = value.Replace('\\', '/');
            return value[0] == '/' ? null : value;
        }

        /// <summary>The folder and the file of a reference that names a file one folder down, or null.</summary>
        internal static KeyValuePair<string, string>? FileInFolder(string? reference)
        {
            string[] parts = (RelativePathOf(reference) ?? string.Empty).Split('/');
            return parts.Length == 2 && parts[0].Length > 0 && parts[1].Length > 0 && parts[1] != "." && parts[1] != ".."
                ? new KeyValuePair<string, string>(parts[0], parts[1])
                : (KeyValuePair<string, string>?)null;
        }

        private static IEnumerable<KeyValuePair<string, string>> FilesTheHtmlNames(string? htmlPath)
        {
            try
            {
                return htmlPath == null || !File.Exists(htmlPath)
                    ? new List<KeyValuePair<string, string>>()
                    : References(SignatureText.ReadHtml(htmlPath).Text)
                        .Select(reference => FileInFolder(reference.Value))
                        .Where(file => file != null).Select(file => file!.Value).ToList();
            }
            catch (Exception ex) when (IsUnreadable(ex))
            {
                return new List<KeyValuePair<string, string>>();
            }
        }

        /// <summary>Whether Word's index of a folder says that the folder belongs to this signature's .htm.</summary>
        private static bool NamesTheSignature(string fileList, string signatureName)
        {
            try
            {
                if (!File.Exists(fileList))
                {
                    return false;
                }

                Match main = MainFile.Match(SignatureText.ReadHtml(fileList).Text);
                string? document = main.Success ? RelativePathOf(WebUtility.HtmlDecode(main.Groups["v"].Value)) : null;
                return SameName(document, "../" + signatureName + ".htm") || SameName(document, "../" + signatureName + ".html");
            }
            catch (Exception ex) when (IsUnreadable(ex))
            {
                return false;
            }
        }

        private static bool IsUnreadable(Exception ex)
        {
            return ex is IOException or UnauthorizedAccessException or NotSupportedException or ArgumentException or RegexMatchTimeoutException;
        }

        private static bool SameName(string? one, string? other) => string.Equals(one, other, StringComparison.OrdinalIgnoreCase);
    }
}
