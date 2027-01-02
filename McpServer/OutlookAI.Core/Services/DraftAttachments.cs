// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// One file accepted for a draft: the path that goes to <c>Attachments.Add</c>, and the name and size that the
    /// answer gives.
    /// </summary>
    public sealed class DraftAttachmentFile
    {
        public DraftAttachmentFile(string path, string fileName, long sizeBytes)
        {
            Path = path;
            FileName = fileName;
            SizeBytes = sizeBytes;
        }

        /// <summary>Absolute; the file existed and could be read when it was checked.</summary>
        public string Path { get; }

        /// <summary>The name the file gets on the mail.</summary>
        public string FileName { get; }

        public long SizeBytes { get; }
    }

    /// <summary>
    /// Checks the draft tools' <c>attachments</c> argument before Outlook is asked anything. Any file the server
    /// process can read may be attached, wherever it lives; the checks are about whether Outlook can take it.
    /// <para>
    /// One bad entry refuses the whole call, and the message names every bad path with its own reason. Attaching the
    /// good ones alone would make a mail that misses a file the agent believes it sent.
    /// </para>
    /// <para>
    /// <b>Paths Outlook cannot be handed</b> are refused on their text, before the disk is asked anything. Measured
    /// with Office LTSC 2024 on Windows 11: <c>Attachments.Add</c> with a <c>\\?\</c> path crashes OUTLOOK.EXE every
    /// time, whatever the file is called. Outlook refuses a file called after a Windows device, an alternate data
    /// stream (<c>file.txt:stream</c>) and a path longer than <see cref="WindowsFileNames.MaxPathChars"/>, and the
    /// draft would be made without them. <c>\\.\C:\...</c> and <c>\??\C:\...</c> attach the right file and are
    /// accepted. The rest of the device namespace (pipes, devices, volumes, shares reached through it) names no file on
    /// a drive and is refused, and so is a <c>\??\</c> path to a name ending in a dot or a space, which only such a
    /// path can reach.
    /// </para>
    /// <para>
    /// <b>Paths that lead to a computer outside the person's own network</b> are refused on their text too, for the sake
    /// of the sign-in that Windows would offer it (<see cref="NetworkPaths"/>).
    /// </para>
    /// </summary>
    public static class DraftAttachments
    {
        public const int MaxFiles = 20;

        public const long MaxTotalBytes = 150L * 1024 * 1024;

        public const int MaxRemoveNames = 50;

        /// <summary>
        /// The accepted files; an empty list when <paramref name="paths"/> is null or empty. Throws
        /// <see cref="ArgumentException"/> that lists every path refused.
        /// </summary>
        public static IReadOnlyList<DraftAttachmentFile> Validate(IReadOnlyList<string>? paths, string parameterName = "attachments")
        {
            if (paths == null || paths.Count == 0)
            {
                return Array.Empty<DraftAttachmentFile>();
            }

            if (paths.Count > MaxFiles)
            {
                throw new ArgumentException(
                    parameterName + " holds " + paths.Count.ToString(CultureInfo.InvariantCulture)
                    + " paths; at most " + MaxFiles.ToString(CultureInfo.InvariantCulture)
                    + " files can be attached in one call.",
                    parameterName);
            }

            List<string> problems = new List<string>();
            List<DraftAttachmentFile> accepted = new List<DraftAttachmentFile>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            long total = 0;

            for (int i = 0; i < paths.Count; i++)
            {
                string raw = paths[i];
                if (string.IsNullOrWhiteSpace(raw))
                {
                    problems.Add("entry " + (i + 1).ToString(CultureInfo.InvariantCulture) + ": blank path");
                    continue;
                }

                string path = PathOnly(raw);
                string? problem = Describe(path, out string fullPath, out string fileName, out long size);
                if (problem != null)
                {
                    problems.Add("'" + path + "': " + problem);
                    continue;
                }

                if (!seen.Add(OnItsDrive(fullPath)))
                {
                    problems.Add("'" + path + "': the same file is listed more than once");
                    continue;
                }

                total += size;
                accepted.Add(new DraftAttachmentFile(fullPath, fileName, size));
            }

            if (problems.Count > 0)
            {
                throw new ArgumentException(
                    "Nothing was attached and no draft was changed - " + parameterName + " has "
                    + problems.Count.ToString(CultureInfo.InvariantCulture) + " unusable entr"
                    + (problems.Count == 1 ? "y" : "ies") + ": " + string.Join("; ", problems)
                    + ". Supply ABSOLUTE paths to existing, readable files (directories cannot be attached).",
                    parameterName);
            }

            if (total > MaxTotalBytes)
            {
                throw new ArgumentException(
                    "The attachment set is " + ByteSize.Text(total) + ", over the "
                    + ByteSize.Text(MaxTotalBytes) + " limit for one call. Attach fewer or smaller files.",
                    parameterName);
            }

            return accepted;
        }

        /// <summary>
        /// Checks update_draft's <c>remove_attachments</c>: file names as read and the draft tools give them. They come
        /// back as they were given, each once, whatever the case: with a space taken off, a name can be another file's.
        /// </summary>
        public static IReadOnlyList<string> ValidateRemoveNames(IReadOnlyList<string>? names, string parameterName = "remove_attachments")
        {
            if (names == null || names.Count == 0)
            {
                return Array.Empty<string>();
            }

            if (names.Count > MaxRemoveNames)
            {
                throw new ArgumentException(
                    parameterName + " holds " + names.Count.ToString(CultureInfo.InvariantCulture)
                    + " names; at most " + MaxRemoveNames.ToString(CultureInfo.InvariantCulture) + " can be removed in one call.",
                    parameterName);
            }

            List<string> wanted = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string raw in names)
            {
                if (string.IsNullOrWhiteSpace(raw))
                {
                    throw new ArgumentException(
                        parameterName + " contains a blank name. Use the attachment file names exactly as read/the draft tools report them.",
                        parameterName);
                }

                if (seen.Add(raw))
                {
                    wanted.Add(raw);
                }
            }

            return wanted;
        }

        public static long TotalBytes(IReadOnlyList<DraftAttachmentFile> files)
        {
            return files == null ? 0 : files.Sum(f => f.SizeBytes);
        }

        /// <summary>
        /// <paramref name="attachments"/> with, for each of the <paramref name="files"/> this call attached, the size
        /// of that file. Opened again from the mailbox, a draft gives every attachment about 3,700 bytes more for what
        /// Outlook stores with it (Office LTSC 2024), and that is not what was attached nor what the recipient gets.
        /// The files of a call come last, so each is looked for from the end; one the draft does not hold changes
        /// nothing.
        /// </summary>
        internal static IReadOnlyList<ComAttachmentInfo> WithFileSizes(
            IReadOnlyList<ComAttachmentInfo> attachments, IReadOnlyList<DraftAttachmentFile> files)
        {
            if (files.Count == 0)
            {
                return attachments;
            }

            List<ComAttachmentInfo> sized = attachments.ToList();
            HashSet<int> done = new HashSet<int>();
            foreach (DraftAttachmentFile file in files.Reverse())
            {
                int at = sized.FindLastIndex(a =>
                    !done.Contains(a.Index) && string.Equals(a.FileName, file.FileName, StringComparison.OrdinalIgnoreCase));
                if (at >= 0)
                {
                    ComAttachmentInfo found = sized[at];
                    _ = done.Add(found.Index);
                    sized[at] = new ComAttachmentInfo(found.Index, found.FileName, file.SizeBytes, found.DisplayName);
                }
            }

            return sized;
        }

        /// <summary>
        /// A path or a file's name without the spaces, tabs and line ends around it. No other white space goes: a name can end in
        /// a wide space (U+3000), and another file can have that name without it.
        /// </summary>
        internal static string PathOnly(string given) => given.Trim(' ', '\t', '\r', '\n');

        /// <summary>Why Outlook cannot be given this file, as words that follow its path; null when it can.</summary>
        internal static string? Describe(string path, out string fullPath, out string fileName, out long size)
        {
            fullPath = string.Empty;
            fileName = string.Empty;
            size = 0;

            try
            {
                if (!Path.IsPathRooted(path))
                {
                    return "not an absolute path (the server has no working directory an agent can rely on)";
                }

                // On the text first, before the disk is asked anything, and again on the full path Windows makes of it,
                // which can be a device: C:\x\NUL becomes \\.\NUL on Windows 11, and C:\x\CON.txt becomes \\.\CON on
                // Windows 10.
                string? refused = RefuseOnItsText(path) ?? NetworkPaths.WhyNotAsked(path);
                if (refused != null)
                {
                    return refused;
                }

                fullPath = Path.GetFullPath(path);
                refused = RefuseOnItsText(fullPath);
                if (refused != null)
                {
                    return refused;
                }
            }
            catch (ArgumentException)
            {
                return "not a usable path (invalid characters)";
            }
            catch (NotSupportedException)
            {
                return "not a usable path";
            }
            catch (PathTooLongException)
            {
                return "path is too long";
            }

            if (fullPath.Length > WindowsFileNames.MaxPathChars)
            {
                return "is " + fullPath.Length.ToString(CultureInfo.InvariantCulture) + " characters long, and Outlook attaches a file "
                    + "only from a path of at most " + WindowsFileNames.MaxPathChars.ToString(CultureInfo.InvariantCulture)
                    + " - copy it to a shorter path with your own file tools, and attach the copy";
            }

            if (Directory.Exists(fullPath))
            {
                return "is a directory - directories cannot be attached, name the individual files";
            }

            if (!File.Exists(fullPath))
            {
                return "no such file";
            }

            try
            {
                FileInfo info = new FileInfo(fullPath);
                size = info.Length;
                fileName = info.Name;
            }
            catch (IOException ex)
            {
                return "could not be inspected (" + ex.GetType().Name + ")";
            }
            catch (UnauthorizedAccessException)
            {
                return "access denied";
            }

            if (size == 0)
            {
                return "is empty (0 bytes) - Outlook drops empty attachments";
            }

            // The file is read to its end, because it can exist and still be denied or locked by another process, a
            // part of it too. Outlook answers such a part with "Cannot find this file" and can no longer save the
            // half-built mail after it (Office LTSC 2021 and 2024). A file over the size limit is refused for that,
            // unread.
            try
            {
                using (FileStream stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                {
                    if (size <= MaxTotalBytes)
                    {
                        stream.CopyTo(Stream.Null);
                    }
                }
            }
            catch (UnauthorizedAccessException)
            {
                return "cannot be read (access denied)";
            }
            catch (IOException ex)
            {
                return "cannot be read (" + ex.GetType().Name + " - it may be locked by another program)";
            }

            return null;
        }

        /// <summary>
        /// Why Outlook cannot be handed <paramref name="path"/>, by its text alone, and what to give instead; null when
        /// nothing in the text is wrong. The summary of the class says what was measured.
        /// </summary>
        internal static string? RefuseOnItsText(string path)
        {
            string onItsDrive = path;
            if (WindowsFileNames.IsDeviceNamespacePath(path))
            {
                // \\?\ and //?/ have the '?' third; \??\ has it second too.
                if (path[2] == '?' && path[1] != '?')
                {
                    string? ordinary = OrdinaryPathOf(path.Substring(4));
                    return @"is a \\?\ path, and Outlook crashes when it attaches a file from one - give the file's ordinary path instead"
                        + (ordinary == null ? @", such as 'C:\folder\file.pdf'" : ", '" + ordinary + "'");
                }

                string rest = path.Substring(4);
                if (!WindowsFileNames.StartsWithDrive(rest))
                {
                    return @"is a device path that names no file on a drive - a pipe, a device, a volume or a share reached through \\.\ "
                        + @"or \??\ - give the file's ordinary path, such as 'C:\folder\file.pdf' or '\\server\share\file.pdf'";
                }

                // \??\ hands the rest to Windows untouched, so it reaches names whose end Windows drops anywhere else;
                // \\.\ is normalized like an ordinary path.
                if (path[1] == '?' && WindowsFileNames.EndsInDotOrSpace(Path.GetFileName(rest)))
                {
                    return @"names a file whose name ends in a dot or a space, which only a device path can reach, and Outlook crashed "
                        + @"attaching such a file from a \\?\ path - copy it under a name without them, with your own file tools, and "
                        + "attach the copy";
                }

                onItsDrive = rest;
            }

            if (WindowsFileNames.HasColonBeyondTheDrive(onItsDrive))
            {
                return "holds a ':' that is not a drive letter's - it names an alternate data stream of a file, which Outlook will not "
                    + "attach, or a path relative to a drive's current folder - give the full path of the file itself, or copy the "
                    + "stream into a file of its own with your own file tools and attach that";
            }

            string name = Path.GetFileName(onItsDrive);
            if (WindowsFileNames.IsReservedDeviceName(name))
            {
                return "is called after a Windows device ('" + name + "'), and Outlook will not attach a file of that name - copy it "
                    + "under another name, such as '_" + name + "', with your own file tools, and attach the copy";
            }

            return null;
        }

        /// <summary>
        /// The ordinary path that the rest of a <c>\\?\</c> path names, <c>C:\...</c> or <c>\\server\share\...</c>, or
        /// null.
        /// </summary>
        private static string? OrdinaryPathOf(string rest)
        {
            if (WindowsFileNames.StartsWithDrive(rest))
            {
                return rest;
            }

            if (rest.Length > 4 && rest.StartsWith("UNC", StringComparison.OrdinalIgnoreCase) && (rest[3] == '\\' || rest[3] == '/'))
            {
                return @"\\" + rest.Substring(4);
            }

            return null;
        }

        /// <summary>
        /// A path in the form it is compared in: a <c>\\.\C:\</c> or <c>\??\C:\</c> path as its ordinary <c>C:\</c>
        /// path.
        /// </summary>
        private static string OnItsDrive(string fullPath)
        {
            return WindowsFileNames.IsDeviceNamespacePath(fullPath) && WindowsFileNames.StartsWithDrive(fullPath.Substring(4))
                ? fullPath.Substring(4)
                : fullPath;
        }
    }
}
