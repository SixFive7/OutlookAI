// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Where Outlook keeps the signature files. That is not always <c>%APPDATA%\Microsoft\Signatures</c>: Outlook records the
    /// folder it uses in <c>HKCU\Software\Microsoft\Office\16.0\Common\General</c>, value <c>Signatures</c> (REG_SZ), as a path
    /// relative to <c>%APPDATA%\Microsoft</c>, and every profile of the Windows user shares that one folder. A localized Office
    /// names it in its own language (<c>Handtekeningen</c>, <c>Signaturen</c>), and an administrator can point it anywhere.
    /// <para>
    /// Read the value on every call: Outlook can change it while the server runs, and a folder that was kept would be the
    /// wrong one.
    /// </para>
    /// </summary>
    public static class SignatureFolderLocation
    {
        /// <summary>The subkey of Office's <c>Common</c> key that carries the folder value.</summary>
        public const string GeneralSubKeyName = "General";

        public const string ValueName = "Signatures";

        /// <summary>The folder name when no value is recorded, as an English Outlook makes it.</summary>
        public const string DefaultFolderName = "Signatures";

        /// <summary>HKCU path of the key holding <see cref="ValueName"/>.</summary>
        public const string GeneralKeyPath = OfficeSettingKeys.UserRoot + @"\Common\" + GeneralSubKeyName;

        /// <summary>
        /// The folder a recorded value names, or the default folder when the value is blank or no usable path; an absolute value
        /// stands as it is. <paramref name="fromRecordedValue"/> says which of the two it was.
        /// </summary>
        public static string Resolve(string appDataRoaming, string recordedValue, out bool fromRecordedValue)
        {
            string microsoftDirectory = Path.Combine(appDataRoaming ?? string.Empty, "Microsoft");
            string value = recordedValue == null ? string.Empty : recordedValue.Trim().Trim('\0').Trim();
            if (value.Length > 0 && value.IndexOfAny(Path.GetInvalidPathChars()) < 0)
            {
                try
                {
                    string resolved = Path.GetFullPath(Path.Combine(microsoftDirectory, value));
                    fromRecordedValue = true;
                    return resolved;
                }
                catch (ArgumentException)
                {
                }
                catch (NotSupportedException)
                {
                }
                catch (PathTooLongException)
                {
                }
            }

            fromRecordedValue = false;
            return Path.Combine(microsoftDirectory, DefaultFolderName);
        }
    }
}
