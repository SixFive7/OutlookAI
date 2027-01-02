// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Text;

using Microsoft.Win32;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Reads one value of an Outlook profile section: the account's <c>PR_MAPPING_SIGNATURE</c>, from which Outlook
    /// makes the hash of a cached Exchange store in the index (<see cref="OutlookAI.Core.Mapi.StoreHash"/>).
    /// <para>
    /// Microsoft's own code goes through Extended MAPI: the store's <c>PR_EMSMDB_SECTION_UID</c>, then
    /// <c>IMAPISession::OpenProfileSection</c>. Here it is read from the registry, where Outlook 2013 and later keep
    /// profile sections: <c>HKCU\Software\Microsoft\Office\&lt;major&gt;\Outlook\Profiles\&lt;profile&gt;\&lt;section
    /// uid&gt;</c>, one value per property, named by its tag. Microsoft documents the sections and not that layout, so
    /// a value that does not read only means that this way cannot vouch for the store. Nothing here writes.
    /// </para>
    /// </summary>
    public static class OutlookProfileSections
    {
        /// <summary>The value name a profile section stores <c>PR_MAPPING_SIGNATURE</c> (PT_BINARY 0x0FF8) under.</summary>
        public const string MappingSignatureValueName = "01020ff8";

        /// <summary>
        /// The section's key path relative to HKCU, or null when either part could reach outside the profile: a section
        /// uid is exactly 32 hex digits, and a profile name holds no path separator.
        /// </summary>
        public static string? SectionKeyPath(string outlookRootKeyPath, string? profileName, string? sectionUidHex)
        {
            if (string.IsNullOrEmpty(outlookRootKeyPath) || string.IsNullOrEmpty(profileName)
                || profileName!.IndexOf('\\') >= 0 || profileName.IndexOf('/') >= 0
                || sectionUidHex == null || sectionUidHex.Length != 32 || !Hex.IsAllDigits(sectionUidHex))
            {
                return null;
            }

            return outlookRootKeyPath + "\\" + OutlookProfileRegistry.ProfilesSubKeyName + "\\" + profileName
                + "\\" + sectionUidHex.ToLowerInvariant();
        }

        /// <summary>
        /// The section's <c>PR_MAPPING_SIGNATURE</c> as upper-case hex, or null when the section, the value or the
        /// registry does not answer.
        /// </summary>
        public static string? TryReadMappingSignatureHex(string? profileName, string? sectionUidHex)
        {
            string? path = SectionKeyPath(OutlookProfileRegistry.OutlookRootKeyPath, profileName, sectionUidHex);
            if (path == null)
            {
                return null;
            }

            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(path, writable: false))
                {
                    if (!(key?.GetValue(MappingSignatureValueName) is byte[] bytes) || bytes.Length == 0)
                    {
                        return null;
                    }

                    return Hex.Upper(bytes);
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is UnauthorizedAccessException
                || ex is System.IO.IOException || ex is ArgumentException)
            {
                return null;
            }
        }
    }
}
