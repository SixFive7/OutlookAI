// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The files of a signature on disk: which there are, the copy that is made of them before a change, and writing and deleting
    /// them. Whoever calls has held the signature's name to <see cref="SignatureManager"/>'s rule for file names.
    /// </summary>
    internal static class SignatureFiles
    {
        /// <summary>The time in the name of a backup folder, UTC.</summary>
        public const string BackupTimestampFormat = "yyyyMMdd'T'HHmmssfff'Z'";

        /// <summary>The signature's HTML file, .htm before .html; null when it has neither.</summary>
        public static string? HtmlFileOf(string root, string name)
        {
            return new[] { ".htm", ".html" }.Select(extension => Path.Combine(root, name + extension)).FirstOrDefault(File.Exists);
        }

        /// <summary>
        /// What a signature has on disk: its .htm, .html, .rtf and .txt, and the picture folders that its own files say
        /// are its (<see cref="SignaturePictureFolder.Own"/>), never one that only looks like it.
        /// </summary>
        public static IReadOnlyList<string> Existing(string directory, string name)
        {
            List<string> entries = new List<string>();
            if (!Directory.Exists(directory))
            {
                return entries;
            }

            foreach (string extension in new[] { ".htm", ".html", ".rtf", ".txt" })
            {
                string path = Path.Combine(directory, name + extension);
                if (File.Exists(path))
                {
                    entries.Add(path);
                }
            }

            entries.AddRange(SignaturePictureFolder.Of(directory, name, HtmlFileOf(directory, name)).Own);
            return entries;
        }

        /// <summary>
        /// Copies a signature's files aside before anything touches them, and gives the folder. When it fails nothing
        /// was changed, and the message names the unfinished backup folder that stays.
        /// </summary>
        public static string Backup(string name, IReadOnlyList<string> existing, string backupRoot, Func<DateTime> utcNow)
        {
            string? created = null;
            try
            {
                string stamp = utcNow().ToString(BackupTimestampFormat, CultureInfo.InvariantCulture);
                // Windows drops a dot at the end of a folder's name and takes no more than 255 characters for one.
                string folderName = stamp + "-" + TextCut.Start(name, SignatureManager.NameMaxChars).TrimEnd('.', ' ');
                string backupPath = Path.Combine(backupRoot, folderName);
                for (int suffix = 2; Directory.Exists(backupPath); suffix++)
                {
                    backupPath = Path.Combine(backupRoot, folderName + "-" + suffix);
                }

                Directory.CreateDirectory(backupPath);

                // Set once the folder is there, so that the message names one only when there is one.
                created = backupPath;
                foreach (string entry in existing)
                {
                    if (Directory.Exists(entry))
                    {
                        CopyDirectory(entry, Path.Combine(backupPath, Path.GetFileName(entry)));
                    }
                    else
                    {
                        File.Copy(entry, Path.Combine(backupPath, Path.GetFileName(entry)));
                    }
                }

                return backupPath;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The automatic backup of signature '" + name + "' failed (" + ex.Message
                    + ") - the operation was ABORTED and your signatures were not modified."
                    + (created != null
                        ? " An INCOMPLETE BACKUP folder was left at " + created + " - delete it if you do not want it."
                        : string.Empty),
                    ex);
            }
        }

        private static void CopyDirectory(string source, string target)
        {
            Directory.CreateDirectory(target);
            foreach (string file in Directory.GetFiles(source))
            {
                File.Copy(file, Path.Combine(target, Path.GetFileName(file)));
            }

            foreach (string sub in Directory.GetDirectories(source))
            {
                CopyDirectory(sub, Path.Combine(target, Path.GetFileName(sub)));
            }
        }

        /// <summary>Deletes a signature's files, and tells in <paramref name="outcome"/> which are gone.</summary>
        public static void Delete(IReadOnlyList<string> existing, ManageSignatureOutcome outcome)
        {
            // Filled as it goes, as in Write.
            List<string> deleted = new List<string>(existing.Count);
            outcome.FilesDeleted = deleted;
            foreach (string entry in existing)
            {
                if (Directory.Exists(entry))
                {
                    Directory.Delete(entry, recursive: true);
                }
                else if (File.Exists(entry))
                {
                    File.Delete(entry);
                }

                deleted.Add(entry);
            }
        }

        /// <summary>
        /// Writes what was planned, and tells in <paramref name="outcome"/> what stands there. Refuses, with nothing written, when a
        /// file is not what the plan was made from: <see cref="SignatureManager.ClaimFolder"/> holds back another OutlookAI of this
        /// PC, and not Outlook, nor an OutlookAI that reaches a shared folder from another PC or by another path.
        /// </summary>
        public static void Write(string root, SignatureContentPlan plan, ManageSignatureOutcome outcome)
        {
            // Filled as it goes: what stands in them when a write fails is what the answer says is done.
            List<string> written = new List<string>();
            List<string> removed = new List<string>();
            outcome.FilesWritten = written;
            outcome.PicturesRemoved = removed;
            string? changed = plan.Files.Keys.Union(plan.Before.Keys)
                .FirstOrDefault(path => !SameBytes(Content(path), plan.Before.TryGetValue(path, out byte[]? before) ? before : null));
            if (changed != null)
            {
                throw new OperationOutcomeException(Com.MutationOutcome.Unchanged,
                    "Another program changed " + Path.GetFileName(changed) + " while this " + outcome.Action + " of signature '" + outcome.Name
                    + "' was being prepared. Nothing was written. Read the signature with list_signatures(name) and call again.");
            }

            Directory.CreateDirectory(root);
            foreach (KeyValuePair<string, byte[]> file in plan.Writes)
            {
                WriteFileSafely(file.Key, file.Value);
                written.Add(file.Key);
            }

            foreach (string picture in plan.PicturesToRemove)
            {
                string path = Path.Combine(plan.PictureDirectory, picture);
                if (File.Exists(path))
                {
                    File.Delete(path);
                }

                removed.Add(picture);
            }

            outcome.FormatsWritten = plan.FormatsWritten.Count > 0 ? plan.FormatsWritten.ToList() : null;
            outcome.FormatsDerived = plan.FormatsDerived.Count > 0 ? plan.FormatsDerived.ToList() : null;
            outcome.PicturesAdded = plan.PicturesAdded.Count > 0 ? plan.PicturesAdded.ToList() : null;
            outcome.PicturesReplaced = plan.PicturesReplaced.Count > 0 ? plan.PicturesReplaced.ToList() : null;
            outcome.PicturesRemoved = removed.Count > 0 ? removed : null;
            outcome.Replacements = plan.Replacements.Count > 0 ? plan.Replacements.ToList() : null;
        }

        /// <summary>
        /// Writes beside the target and swaps it in, so that a reader never sees half a file; where Windows refuses the
        /// swap it copies over the target. The folder is made when it is missing.
        /// <see cref="Com.OutlookSessionRegistry"/> saves through it too.
        /// </summary>
        public static void WriteFileSafely(string path, byte[] content)
        {
            string? directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory))
            {
                _ = Directory.CreateDirectory(directory);
            }

            // A short name of its own: one made from the target's can be longer than Windows allows.
            string temporary = Path.Combine(directory ?? string.Empty, "outlookai-" + Path.GetRandomFileName());
            try
            {
                File.WriteAllBytes(temporary, content);
                try
                {
                    if (File.Exists(path))
                    {
                        File.Replace(temporary, path, destinationBackupFileName: null, ignoreMetadataErrors: true);
                    }
                    else
                    {
                        File.Move(temporary, path);
                    }
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or PlatformNotSupportedException)
                {
                    File.Copy(temporary, path, overwrite: true);
                }
            }
            finally
            {
                TryDelete(temporary);
            }
        }

        /// <summary>Takes away the copy a write is made in; one that will not go says nothing about the write.</summary>
        private static void TryDelete(string temporary)
        {
            try
            {
                File.Delete(temporary);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
            }
        }

        /// <summary>What a file holds; null when it is not there.</summary>
        internal static byte[]? Content(string? path) => File.Exists(path) ? File.ReadAllBytes(path) : null;

        private static bool SameBytes(byte[]? one, byte[]? other)
        {
            return one == null || other == null ? one == other : one.AsSpan().SequenceEqual(other);
        }

        /// <summary>
        /// Whether a file or a folder of the signature folder <paramref name="root"/> is what the backup holds of it - or is not
        /// there, as it was not then either.
        /// </summary>
        public static bool IsAsBackedUp(string path, string root, string? backupPath)
        {
            try
            {
                string? before = backupPath == null ? null : Path.Combine(backupPath, Path.GetRelativePath(root, path));
                if (Directory.Exists(path))
                {
                    return before != null && Directory.Exists(before)
                        && Directory.GetFiles(path, "*", SearchOption.AllDirectories).Length
                            == Directory.GetFiles(before, "*", SearchOption.AllDirectories).Length;
                }

                return SameBytes(Content(path), Content(before));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return false;
            }
        }
    }
}
