// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What a create or an update will write, worked out whole before anything is written: the renditions, the pictures, Word's
    /// list of them, and what the answer says of it. Every refusal about the content comes from here.
    /// </summary>
    internal sealed class SignatureContentPlan
    {
        public Dictionary<string, byte[]> Files { get; } = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

        public List<string> FormatsWritten { get; } = new List<string>();

        public List<string> FormatsDerived { get; } = new List<string>();

        /// <summary>What the files were that the plan was made from, by their paths; null for one that was not there.</summary>
        public Dictionary<string, byte[]?> Before { get; } = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Where the pictures are, or go.</summary>
        public string PictureDirectory { get; set; } = string.Empty;

        /// <summary>Every file to write, in the order it is written.</summary>
        public IEnumerable<KeyValuePair<string, byte[]>> Writes =>
            Files.Concat(PicturesToWrite.Select(p => new KeyValuePair<string, byte[]>(Path.Combine(PictureDirectory, p.Key), p.Value)))
                .Concat(FileList == null
                    ? Array.Empty<KeyValuePair<string, byte[]>>()
                    : new[] { new KeyValuePair<string, byte[]>(Path.Combine(PictureDirectory, "filelist.xml"), FileList) });

        public Dictionary<string, byte[]> PicturesToWrite { get; } = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

        public List<string> PicturesAdded { get; } = new List<string>();

        public List<string> PicturesReplaced { get; } = new List<string>();

        public List<string> PicturesToRemove { get; } = new List<string>();

        public byte[]? FileList { get; set; }

        private const int MaxFileNameChars = 255;

        public List<SignatureReplacementView> Replacements { get; } = new List<SignatureReplacementView>();

        public List<string> Warnings { get; } = new List<string>();

        /// <summary>Plans a create or an update. An <see cref="ArgumentException"/> is a refusal, with nothing written.</summary>
        public static SignatureContentPlan Of(string action, string root, string name, ManageSignatureRequest request)
        {
            // A new signature gets the folder the tool's text names; one that is there has its own.
            SignaturePictureFolder folder = SignaturePictureFolder.Of(root, name, action == "create" ? null : SignatureFiles.HtmlFileOf(root, name));
            string folderName = action == "create" ? name + SignaturePictureFolder.NewSuffix : folder.Name;
            string resourceDirectory = Path.Combine(root, folderName);
            SignatureContentPlan plan = new SignatureContentPlan { PictureDirectory = resourceDirectory };
            HashSet<string> picturesBefore = new HashSet<string>(
                Directory.Exists(resourceDirectory)
                    ? Directory.GetFiles(resourceDirectory).Select(f => Path.GetFileName(f) ?? string.Empty).Where(f => f.Length > 0)
                    : Array.Empty<string>(),
                StringComparer.OrdinalIgnoreCase);
            PlanPictures(request.Pictures, picturesBefore, plan);
            HashSet<string> picturesAfter = new HashSet<string>(picturesBefore, StringComparer.OrdinalIgnoreCase);
            picturesAfter.UnionWith(plan.PicturesToWrite.Keys);
            picturesAfter.ExceptWith(plan.PicturesToRemove);

            byte[]? PictureBytes(string reference)
            {
                string? file = SignatureHtml.ResourceFileOf(reference, folderName)
                    ?? (Path.IsPathRooted(reference) ? null : reference.Trim());
                if (file != null && plan.PicturesToWrite.TryGetValue(file, out byte[]? planned))
                {
                    return planned;
                }

                if (file != null && picturesAfter.Contains(file) && File.Exists(Path.Combine(resourceDirectory, file)))
                {
                    return File.ReadAllBytes(Path.Combine(resourceDirectory, file));
                }

                // ReadNewPicture refuses a path that leads to another computer, so it goes there before anything looks for the file.
                if (Path.IsPathRooted(reference) && (SignaturePictures.WhyNotLookedFor(reference) != null || File.Exists(reference)))
                {
                    return SignaturePictures.ReadNewPicture(reference, Path.GetFileName(reference));
                }

                return null;
            }

            if (action == "create")
            {
                PlanCreate(root, name, request, plan, PictureBytes, new HtmlReferences(folderName, picturesAfter, plan.PicturesToRemove));
            }
            else
            {
                PlanUpdate(root, name, request, plan, PictureBytes, new HtmlReferences(
                    folderName, picturesAfter, plan.PicturesToRemove, folder.Own.Where(own => !string.Equals(own, folder.Path, StringComparison.OrdinalIgnoreCase))));
            }

            if (plan.PicturesToWrite.Count > 0 || plan.PicturesToRemove.Count > 0)
            {
                plan.FileList = plan.Read(Path.Combine(resourceDirectory, "filelist.xml")) is byte[] fileList
                    ? UpdateFileList(fileList, plan.PicturesAdded, plan.PicturesToRemove)
                    : null;
            }

            return plan;
        }

        /// <summary>A file the plan is made from, as it is now.</summary>
        private byte[]? Read(string? path)
        {
            return path == null ? null : Before[path] = SignatureFiles.Content(path);
        }

        private static void PlanPictures(IReadOnlyList<SignaturePictureChange>? changes, HashSet<string> existing, SignatureContentPlan plan)
        {
            foreach (SignaturePictureChange change in changes ?? Array.Empty<SignaturePictureChange>())
            {
                // No other white space goes: with a wide space (U+3000) taken off, a name can be another file's.
                string file = (change?.File ?? string.Empty).Trim(' ', '\t', '\r', '\n');
                if (file.Length == 0 || file.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || file == "." || file == "..")
                {
                    throw new ArgumentException("pictures: '" + file + "' is not a plain file name (no folders) for the picture folder. Nothing was written.");
                }

                if (file.Length > MaxFileNameChars)
                {
                    throw new ArgumentException("pictures: '" + Short(file) + "' is longer than the " + MaxFileNameChars
                        + " characters Windows allows a file name. Nothing was written.");
                }

                if (string.Equals(file, "filelist.xml", StringComparison.OrdinalIgnoreCase))
                {
                    throw new ArgumentException("pictures: filelist.xml is Word's index of the picture folder, kept up to date by OutlookAI. Nothing was written.");
                }

                if (plan.PicturesToWrite.ContainsKey(file) || plan.PicturesToRemove.Contains(file, StringComparer.OrdinalIgnoreCase))
                {
                    throw new ArgumentException("pictures: '" + file + "' is named twice in one call. Nothing was written.");
                }

                if (change!.Remove)
                {
                    if (change.Path != null)
                    {
                        throw new ArgumentException("pictures: '" + file + "' has both remove and a path - say one. Nothing was written.");
                    }

                    if (!existing.Contains(file))
                    {
                        throw new ArgumentException("pictures: '" + file + "' is not in the signature's picture folder, so it cannot be removed. Nothing was written.");
                    }

                    plan.PicturesToRemove.Add(file);
                    continue;
                }

                if (string.IsNullOrWhiteSpace(change.Path))
                {
                    throw new ArgumentException("pictures: '" + file + "' needs a path to copy in, or remove=true. Nothing was written.");
                }

                plan.PicturesToWrite[file] = SignaturePictures.ReadNewPicture(change.Path!.Trim(' ', '\t', '\r', '\n'), file);
                (existing.Contains(file) ? plan.PicturesReplaced : plan.PicturesAdded).Add(file);
            }
        }

        private static void PlanCreate(
            string root, string name, ManageSignatureRequest request, SignatureContentPlan plan, Func<string, byte[]?> pictureBytes, HtmlReferences references)
        {
            string? html = string.IsNullOrWhiteSpace(request.BodyHtml) ? null : SignatureText.EnsureHtmlDocument(request.BodyHtml!);
            string? rtf = string.IsNullOrWhiteSpace(request.BodyRtf) ? null : SignatureRtf.Expand(request.BodyRtf!, string.Empty, pictureBytes);
            string? text = string.IsNullOrWhiteSpace(request.BodyText) ? null : request.BodyText;
            if (rtf != null)
            {
                RequireRtfDocument(rtf);
            }

            RequireNothingFetched("body_html", SignatureFetches.InHtml(html), Array.Empty<string>());
            RequireNothingFetched("body_rtf", SignatureFetches.InRtf(rtf), Array.Empty<string>());
            if (html != null)
            {
                references.RequireResolved(html, null);
            }

            if (text == null)
            {
                text = html != null ? AddIn.HtmlToText.Convert(html) : SignatureRtf.ToPlainText(rtf!);
                plan.FormatsDerived.Add(SignatureFormats.Text);
            }

            if (html == null)
            {
                html = BuildHtmlFromText(text);
                plan.FormatsDerived.Add(SignatureFormats.Html);
            }

            if (rtf == null)
            {
                List<string> leftOut = new List<string>();
                rtf = !string.IsNullOrWhiteSpace(request.BodyHtml) ? SignatureRtf.FromHtml(html, pictureBytes, leftOut) : SignatureRtf.FromText(text);
                plan.FormatsDerived.Add(SignatureFormats.Rtf);
                if (leftOut.Count > 0)
                {
                    plan.Warnings.Add(
                        "The RTF version made from the HTML leaves out " + string.Join(", ", leftOut.Distinct(StringComparer.Ordinal).Select(Short))
                        + ": it can only hold a PNG or a JPEG that is a file on this computer. Rich Text mail shows the signature without "
                        + "it; to have it there too, give the picture as a PNG or a JPEG with 'pictures'.");
                }
            }

            plan.Files[Path.Combine(root, name + ".htm")] = SignatureText.EncodeHtml(html, null);
            plan.Files[Path.Combine(root, name + ".rtf")] = SignatureText.EncodeRtf(rtf);
            plan.Files[Path.Combine(root, name + ".txt")] = SignatureText.EncodeText(text, null);
            plan.FormatsWritten.AddRange(SignatureFormats.All);
        }

        private static void PlanUpdate(
            string root, string name, ManageSignatureRequest request, SignatureContentPlan plan, Func<string, byte[]?> pictureBytes, HtmlReferences references)
        {
            string? htmlPath = SignatureFiles.HtmlFileOf(root, name);
            string rtfPath = Path.Combine(root, name + ".rtf");
            string txtPath = Path.Combine(root, name + ".txt");
            DecodedSignatureText? htmlBefore = plan.Read(htmlPath) is byte[] htmlFile ? SignatureText.DecodeHtml(htmlFile) : null;
            string? rtfBefore = plan.Read(rtfPath) is byte[] rtfFile ? SignatureText.DecodeRtf(rtfFile).Text : null;
            DecodedSignatureText? textBefore = plan.Read(txtPath) is byte[] txtFile ? SignatureText.DecodePlain(txtFile) : null;

            RequireEveryRendition(name, request, htmlBefore != null, rtfBefore != null, textBefore != null);

            string? html = htmlBefore?.Text;
            string? rtf = rtfBefore;
            string? text = textBefore?.Text;
            bool htmlChanged = false;
            bool rtfChanged = false;
            bool textChanged = false;

            if (!string.IsNullOrWhiteSpace(request.BodyHtml))
            {
                html = SignatureText.EnsureHtmlDocument(request.BodyHtml!);
                htmlChanged = true;
            }

            if (!string.IsNullOrWhiteSpace(request.BodyRtf))
            {
                rtf = SignatureRtf.Expand(request.BodyRtf!, rtfBefore ?? string.Empty, pictureBytes);
                RequireRtfDocument(rtf);
                rtfChanged = true;
            }

            if (!string.IsNullOrWhiteSpace(request.BodyText))
            {
                text = request.BodyText;
                textChanged = true;
            }

            foreach (SignatureTextEdit edit in request.Replace ?? Array.Empty<SignatureTextEdit>())
            {
                SignatureReplacementView view = new SignatureReplacementView { Find = edit.Find };
                List<string> split = new List<string>();
                List<string> partlySplit = new List<string>();
                if (html != null)
                {
                    SignatureTextReplacement result = SignatureHtml.ReplaceText(html, edit.Find, edit.Replace ?? string.Empty);
                    view.Html = result.Replaced;
                    if (result.LeftSplit > 0)
                    {
                        (result.FoundButSplit ? split : partlySplit).Add(SignatureFormats.Html);
                    }

                    htmlChanged |= result.Replaced > 0;
                    html = result.Content;
                }

                if (rtf != null)
                {
                    SignatureTextReplacement result = SignatureRtf.ReplaceText(rtf, edit.Find, edit.Replace ?? string.Empty);
                    view.Rtf = result.Replaced;
                    if (result.LeftSplit > 0)
                    {
                        (result.FoundButSplit ? split : partlySplit).Add(SignatureFormats.Rtf);
                    }

                    rtfChanged |= result.Replaced > 0;
                    rtf = result.Content;
                }

                if (text != null)
                {
                    int count = 0;
                    text = SignatureText.Finder(edit.Find).Replace(text, _ =>
                    {
                        count++;
                        return edit.Replace ?? string.Empty;
                    });
                    view.Text = count;
                    textChanged |= count > 0;
                }

                if (split.Count > 0)
                {
                    throw new ArgumentException(
                        "replace: '" + edit.Find + "' appears in the " + string.Join(" and ", split) + " rendition, but formatting "
                        + "splits it there (a word in bold, a spelling mark), so it cannot be replaced without moving or dropping "
                        + "that formatting. Nothing was written. Read the signature with list_signatures(name) and send that "
                        + "rendition whole as body_" + split[0] + ", edited.");
                }

                if ((view.Html ?? 0) + (view.Rtf ?? 0) + (view.Text ?? 0) == 0)
                {
                    throw new ArgumentException(
                        "replace: '" + edit.Find + "' was not found in any rendition of '" + name + "'. It is matched exactly as it "
                        + "reads, case included. Nothing was written.");
                }

                plan.Replacements.Add(view);
                WarnOfWhatStayed(view, partlySplit, plan.Warnings);
            }

            WarnOfLinksLeftBehind(request.Replace, SignatureLinks.In(html, rtf), plan.Warnings);
            RequireNothingFetched("body_html", SignatureFetches.InHtml(html), SignatureFetches.InHtml(htmlBefore?.Text));
            RequireNothingFetched("body_rtf", SignatureFetches.InRtf(rtf), SignatureFetches.InRtf(rtfBefore));

            if (html != null)
            {
                references.RequireResolved(html, htmlBefore?.Text);
                List<string> notShown = plan.PicturesAdded.Except(references.Shown(html), StringComparer.OrdinalIgnoreCase)
                    .Where(added => request.BodyRtf == null || request.BodyRtf.IndexOf("[[picture-file:" + added, StringComparison.OrdinalIgnoreCase) < 0)
                    .ToList();
                if (notShown.Count > 0)
                {
                    plan.Warnings.Add(
                        "The HTML does not show " + string.Join(", ", notShown) + ": a picture in the folder is seen only where the HTML refers "
                        + "to it, as '" + references.Prefix + "<file>'.");
                }
            }

            if (htmlChanged && htmlPath != null)
            {
                plan.Files[htmlPath] = SignatureText.EncodeHtml(html!, htmlBefore);
                plan.FormatsWritten.Add(SignatureFormats.Html);
            }
            else if (htmlChanged)
            {
                plan.Files[Path.Combine(root, name + ".htm")] = SignatureText.EncodeHtml(html!, null);
                plan.FormatsWritten.Add(SignatureFormats.Html);
            }

            if (rtfChanged)
            {
                plan.Files[rtfPath] = SignatureText.EncodeRtf(rtf!);
                plan.FormatsWritten.Add(SignatureFormats.Rtf);
            }

            if (textChanged)
            {
                plan.Files[txtPath] = SignatureText.EncodeText(text!, textBefore);
                plan.FormatsWritten.Add(SignatureFormats.Text);
            }

            // A text edit keeps the pictures in the RTF as they were; only an RTF that is sent whole says what becomes of them.
            if ((plan.PicturesReplaced.Count > 0 || plan.PicturesToRemove.Count > 0) && string.IsNullOrWhiteSpace(request.BodyRtf)
                && rtfBefore != null && SignatureRtf.FindPictures(rtfBefore).Count > 0)
            {
                plan.Warnings.Add(
                    "The RTF rendition embeds its own copies of its pictures, so it still shows the old ones: to change them there "
                    + "too, read the signature with list_signatures(name) and send body_rtf with [[picture-file:<file>]] where the "
                    + "old [[picture:N]] stood (or without it, to remove it).");
            }
        }

        /// <summary>
        /// An update that sends one rendition whole has to send every rendition the signature has. Each mail format
        /// inserts only its own, so one left out would go on saying what the signature said before. An update that only
        /// replaces text or changes pictures sends none.
        /// </summary>
        private static void RequireEveryRendition(string name, ManageSignatureRequest request, bool hasHtml, bool hasRtf, bool hasText)
        {
            List<string> sent = new List<string>();
            if (!string.IsNullOrWhiteSpace(request.BodyHtml))
            {
                sent.Add(SignatureFormats.Html);
            }

            if (!string.IsNullOrWhiteSpace(request.BodyRtf))
            {
                sent.Add(SignatureFormats.Rtf);
            }

            if (!string.IsNullOrWhiteSpace(request.BodyText))
            {
                sent.Add(SignatureFormats.Text);
            }

            if (sent.Count == 0)
            {
                return;
            }

            List<string> has = new List<string>();
            if (hasHtml)
            {
                has.Add(SignatureFormats.Html);
            }

            if (hasRtf)
            {
                has.Add(SignatureFormats.Rtf);
            }

            if (hasText)
            {
                has.Add(SignatureFormats.Text);
            }

            List<string> missing = has.Where(f => !sent.Contains(f)).ToList();
            if (missing.Count == 0)
            {
                return;
            }

            throw new ArgumentException(
                "update: '" + name + "' has " + DescribeRenditions(has) + ", and this update sends only "
                + string.Join(" and ", sent.Select(f => "body_" + f)) + ". An update that sends a rendition whole must send every "
                + "rendition the signature has: nothing is converted from one format to another, and each mail format inserts only "
                + "its own, so a rendition left out would go on saying what it said before. Missing: "
                + string.Join(" and ", missing.Select(f => "body_" + f)) + ". Read the current ones with list_signatures(name) and "
                + "send all of them, edited - or change text in every rendition at once with replace. Nothing was written.");
        }

        /// <summary>"an HTML, an RTF and a plain-text rendition" - the renditions a signature has, in words.</summary>
        private static string DescribeRenditions(IReadOnlyList<string> formats)
        {
            List<string> words = formats
                .Select(f => f == SignatureFormats.Html ? "an HTML" : f == SignatureFormats.Rtf ? "an RTF" : "a plain-text")
                .ToList();
            string joined = words.Count <= 2
                ? string.Join(" and ", words)
                : string.Join(", ", words.Take(words.Count - 1)) + " and " + words[words.Count - 1];
            return joined + " rendition";
        }

        /// <summary>Refuses what a call adds of <see cref="SignatureFetches"/>; what the signature had already is its own affair.</summary>
        private static void RequireNothingFetched(string parameter, IReadOnlyList<string> now, IReadOnlyList<string> before)
        {
            List<string> added = now.Except(before, StringComparer.Ordinal).ToList();
            if (added.Count > 0)
            {
                throw new ArgumentException(
                    parameter + " would make Outlook get " + string.Join(", ", added.Select(Short)) + " each time the signature goes into a mail. "
                    + "Of an address without https: or http: it makes a file on the computer of that name, and some fields and objects of Word's "
                    + "bring in files too. Give a picture its whole web address or add it with 'pictures', and leave out anything else of this "
                    + "kind. Nothing was written.");
            }
        }

        private static void RequireRtfDocument(string rtf)
        {
            if (!rtf.TrimStart().StartsWith(@"{\rtf", StringComparison.Ordinal))
            {
                throw new ArgumentException(
                    "body_rtf must be a whole RTF document, starting with {\\rtf1 - as list_signatures(name) returns it. Nothing was written.");
            }
        }

        /// <summary>Says where the text of an edit is still the old one: in a format that does not have it, or that splits it.</summary>
        private static void WarnOfWhatStayed(SignatureReplacementView view, IReadOnlyList<string> partlySplit, List<string> warnings)
        {
            List<string> without = new List<string>();
            foreach ((string format, int? count) in new[]
            {
                (SignatureFormats.Html, view.Html), (SignatureFormats.Rtf, view.Rtf), (SignatureFormats.Text, view.Text),
            })
            {
                if (count == 0)
                {
                    without.Add(format);
                }
            }

            if (without.Count > 0)
            {
                warnings.Add("replace: '" + Short(view.Find) + "' does not stand in the " + string.Join(" and the ", without)
                    + " version, so nothing changed there, and mail in that format says what it said before.");
            }

            if (partlySplit.Count > 0)
            {
                warnings.Add("replace: '" + Short(view.Find) + "' stands in the " + string.Join(" and the ", partlySplit)
                    + " version once more or oftener, where formatting splits it (a word in bold, a spelling mark), and was left there.");
            }
        }

        private static void WarnOfLinksLeftBehind(
            IReadOnlyList<SignatureTextEdit>? edits, IReadOnlyList<string> links, List<string> warnings)
        {
            List<string> old = (edits ?? Array.Empty<SignatureTextEdit>()).SelectMany(edit => SignatureLinks.LeftBehind(edit, links))
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (old.Count > 0)
            {
                warnings.Add(
                    "A click still goes to " + string.Join(", ", old.Select(Short)) + ": replace changes the text a person sees and never the "
                    + "link under it. To change the link, read the signature with list_signatures(name) and send every version whole, with the "
                    + "new address in the HTML's href and the RTF's HYPERLINK.");
            }
        }

        /// <summary>A value as a message quotes it: a picture inside the HTML itself is an address of thousands of characters.</summary>
        private static string Short(string value) => TextCut.Start(value, 100, "...");

        /// <summary>
        /// Whether an HTML rendition can show its pictures once a call is through. A reference that was there before the call is
        /// the signature's own affair, and refused only when the call takes away the picture it shows.
        /// </summary>
        private sealed class HtmlReferences
        {
            private readonly string _folderName;
            private readonly HashSet<string> _pictures;
            private readonly IReadOnlyList<string> _removed;
            private readonly IReadOnlyList<string> _otherFolders;

            public HtmlReferences(
                string folderName, HashSet<string> picturesAfter, IReadOnlyList<string> removed, IEnumerable<string>? otherFolders = null)
            {
                _folderName = folderName;
                _pictures = picturesAfter;
                _removed = removed;
                _otherFolders = (otherFolders ?? Array.Empty<string>()).ToList();
            }

            /// <summary>What stands before a file name in a reference.</summary>
            public string Prefix => SignatureHtml.ReferenceFor(_folderName, string.Empty);

            /// <summary>The files of the picture folder an HTML refers to.</summary>
            public IEnumerable<string> Shown(string html) =>
                SignatureHtml.References(html, _folderName).Where(r => r.FileName != null).Select(r => r.FileName!);

            public void RequireResolved(string html, string? before)
            {
                HashSet<string> known = new HashSet<string>(
                    SignaturePictureFolder.References(before).Select(r => r.Value), StringComparer.OrdinalIgnoreCase);
                IReadOnlyList<SignatureHtmlReference> all = SignatureHtml.References(html, _folderName);
                List<SignatureHtmlReference> added = all.Where(r => !known.Contains(r.Value)).ToList();

                List<string> stillShown = Distinct(all.Select(r => r.FileName).Where(f => f != null && _removed.Contains(f, StringComparer.OrdinalIgnoreCase)));
                if (stillShown.Count > 0)
                {
                    throw new ArgumentException(
                        "pictures: " + string.Join(", ", stillShown) + " is still shown by the HTML rendition. Remove its reference in "
                        + "the same call (replace, or body_html) or keep the picture. Nothing was written.");
                }

                List<string> missing = Distinct(added.Select(r => r.FileName).Where(f => f != null && !_pictures.Contains(f)));
                if (missing.Count > 0)
                {
                    throw new ArgumentException(
                        "body_html refers to " + string.Join(", ", missing) + " in '" + _folderName
                        + "', which will not exist. Add it with 'pictures' in the same call. Nothing was written.");
                }

                List<string> stray = Distinct(added.Where(r => SignatureHtml.IsStrayLocalReference(r) && !IsInAnotherOwnFolder(r.Value)).Select(r => r.Value));
                if (stray.Count > 0)
                {
                    throw new ArgumentException(
                        "body_html refers to " + string.Join(", ", stray) + " outside the signature's own "
                        + "picture folder, which Outlook cannot follow. Add the picture with 'pictures' and refer to it as '"
                        + Prefix + "<file>'. Nothing was written.");
                }
            }

            private bool IsInAnotherOwnFolder(string reference)
            {
                return _otherFolders.Any(folder => SignatureHtml.ResourceFileOf(reference, Path.GetFileName(folder)) is string file
                    && File.Exists(Path.Combine(folder, file)));
            }

            private static List<string> Distinct(IEnumerable<string?> values) =>
                values.Where(v => v != null).Select(v => v!).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }

        /// <summary>
        /// Word's <c>filelist.xml</c> with the added pictures in it and the removed ones out, in the encoding it has; null when
        /// that changes nothing. It is changed as text and never parsed as XML, so nothing that a file in a user's folder declares
        /// is followed.
        /// </summary>
        private static byte[]? UpdateFileList(byte[] original, IReadOnlyList<string> added, IReadOnlyList<string> removed)
        {
            DecodedSignatureText decoded = SignatureText.DecodeHtml(original);
            string xml = decoded.Text;
            if (removed.Count > 0)
            {
                xml = Regex.Replace(xml, @"[ \t]*<o:File\s+HRef\s*=\s*(?<quote>[""'])(?<file>.*?)\k<quote>\s*/>\r?\n?",
                    entry => removed.Contains(WebUtility.HtmlDecode(entry.Groups["file"].Value), StringComparer.OrdinalIgnoreCase) ? string.Empty : entry.Value,
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2));
            }

            int anchor = xml.IndexOf("<o:File HRef=\"filelist.xml\"", StringComparison.OrdinalIgnoreCase);
            if (anchor < 0)
            {
                anchor = xml.IndexOf("</xml>", StringComparison.OrdinalIgnoreCase);
            }

            if (anchor >= 0 && added.Count > 0)
            {
                StringBuilder entries = new StringBuilder();
                foreach (string file in added)
                {
                    entries.Append(" <o:File HRef=\"").Append(SecurityElement.Escape(file)).Append("\"/>\r\n");
                }

                xml = xml.Substring(0, anchor) + entries + xml.Substring(anchor);
            }

            return xml == decoded.Text ? null : SignatureText.EncodeXml(xml, decoded);
        }

        /// <summary>Derives the HTML rendition from plain text (one &lt;p&gt; per line, escaped).</summary>
        private static string BuildHtmlFromText(string text)
        {
            StringBuilder body = new StringBuilder();
            foreach (string rawLine in text.Replace("\r\n", "\n").Split('\n'))
            {
                string line = WebUtility.HtmlEncode(rawLine.TrimEnd('\r'));
                body.Append("<p>").Append(line.Length == 0 ? "&nbsp;" : line).Append("</p>\r\n");
            }

            return "<html><head><meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\"></head><body>\r\n"
                + body
                + "</body></html>";
        }
    }
}
