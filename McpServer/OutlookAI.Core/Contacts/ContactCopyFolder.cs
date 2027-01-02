// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// Where a contact is copied to before it is changed: a folder for each run of changes, directly inside
    /// <c>%LOCALAPPDATA%\OutlookAI\contacts</c>. Everything that writes or deletes there asks this class first.
    /// It touches no file itself.
    /// </summary>
    public static class ContactCopyFolder
    {
        /// <summary>
        /// The folder that holds the runs. It is beside the audit log, so a test process that sends its audit lines to a
        /// throwaway folder (<see cref="AuditLog.RedirectThisProcess"/>) has its copies there too.
        /// </summary>
        public static string Root => Path.Combine(AuditLog.EffectiveDirectory, "contacts");

        /// <summary>The folder of one run; <see cref="ArgumentException"/> when <paramref name="run"/> is not a plain name.</summary>
        public static string OfRun(string run)
        {
            return IsPlainName(run)
                ? Path.Combine(Root, run)
                : throw new ArgumentException("A run's name has only letters, digits and dashes.", nameof(run));
        }

        /// <summary>Whether <paramref name="directory"/> is the folder of a run: directly inside <see cref="Root"/>, under a plain name.</summary>
        public static bool IsOfRun(string? directory)
        {
            string run = directory == null ? string.Empty : directory.Substring(directory.LastIndexOf('\\') + 1);
            return IsPlainName(run) && string.Equals(directory, Path.Combine(Root, run), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Whether a name is only ASCII letters, digits and dashes and no name of a device: so it holds no path, no ending
        /// Windows drops, and nothing that means another file.
        /// </summary>
        public static bool IsPlainName(string? name)
        {
            return !string.IsNullOrEmpty(name)
                && name!.All(c => c == '-' || (c >= '0' && c <= '9') || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z'))
                && !WindowsFileNames.IsReservedDeviceName(name!);
        }
    }
}
