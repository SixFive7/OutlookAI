// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// The files of a contact's copy: Outlook's own file of the whole contact, its notes with their formatting, and its
    /// picture. It writes only into the folder of a run (<see cref="ContactCopyFolder"/>), under a plain name, and never over a
    /// file that is there.
    /// </summary>
    internal static class ContactCopyFiles
    {
        internal const string MessageEnding = ".msg";
        internal const string NotesEnding = ".rtf";

        /// <summary><c>OlSaveAsType.olMSGUnicode</c>: every property, attachments and picture included.</summary>
        private const int OlMsgUnicode = 9;

        /// <summary>The endings of the kinds of picture Outlook takes back.</summary>
        private static readonly string[] PhotoEndings = { ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".ico", ".wmf", ".emf" };

        /// <summary>Whether <paramref name="path"/> is a file of a copy: in the folder of a run, under a plain name with this ending.</summary>
        internal static bool IsOfCopy(string? path, string ending)
        {
            int slash = path?.LastIndexOf('\\') ?? -1;
            return slash > 0
                && path!.EndsWith(ending, StringComparison.OrdinalIgnoreCase)
                && ContactCopyFolder.IsOfRun(path.Substring(0, slash))
                && ContactCopyFolder.IsPlainName(path.Substring(slash + 1, path.Length - slash - 1 - ending.Length));
        }

        /// <summary>
        /// STA-side: writes the files of <paramref name="contact"/>, an Outlook item, into <paramref name="directory"/>, which is
        /// made when it is missing.
        /// </summary>
        /// <param name="contact">The contact or contact group.</param>
        /// <param name="notes">Its notes as RTF; null when it has none.</param>
        /// <param name="photo">The attachment that is its picture; null when it has none.</param>
        /// <param name="directory">The folder of the run.</param>
        /// <param name="name">What the files are called, without an ending.</param>
        internal static ComContactCopy Save(object contact, byte[]? notes, object? photo, string directory, string name)
        {
            string message = Path.Combine(directory, name + MessageEnding);
            if (!IsOfCopy(message, MessageEnding))
            {
                throw new ArgumentException("A contact is copied only into the folder of a run, under a plain name.", nameof(directory));
            }

            Directory.CreateDirectory(directory);
            ((dynamic)contact).SaveAs(Free(message), OlMsgUnicode);
            if (!File.Exists(message))
            {
                throw new FileNotFoundException("Outlook wrote no file of the contact.");
            }

            string? notesFile = null;
            if (notes != null)
            {
                notesFile = Path.Combine(directory, name + NotesEnding);
                using (FileStream file = new FileStream(notesFile, FileMode.CreateNew, FileAccess.Write))
                {
                    file.Write(notes, 0, notes.Length);
                }
            }

            string? photoFile = null;
            if (photo != null)
            {
                photoFile = Path.Combine(directory, name + PhotoEnding((string?)((dynamic)photo).FileName));
                ((dynamic)photo).SaveAsFile(Free(photoFile));
            }

            return new ComContactCopy(message, notesFile, photoFile);
        }

        /// <summary>The bytes of a notes file of a copy.</summary>
        internal static byte[] ReadNotes(string path)
        {
            return IsOfCopy(path, NotesEnding) ? File.ReadAllBytes(path) : throw new ArgumentException("This is no notes file of a copy.", nameof(path));
        }

        /// <summary>The ending of a picture's own name when Outlook takes a picture of that kind, else that of the JPEG Outlook makes of one.</summary>
        private static string PhotoEnding(string? fileName)
        {
            return PhotoEndings.FirstOrDefault(e => fileName != null && fileName.EndsWith(e, StringComparison.OrdinalIgnoreCase)) ?? PhotoEndings[0];
        }

        /// <summary>The path, once nothing is there: Outlook writes over a file without a word.</summary>
        private static string Free(string path)
        {
            return File.Exists(path) || Directory.Exists(path) ? throw new IOException("A copy of that name is there already.") : path;
        }
    }
}
