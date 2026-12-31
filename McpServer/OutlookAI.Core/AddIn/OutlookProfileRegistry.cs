// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Text;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The Outlook profile registry addresses this product depends on, in one place.
    /// <para>
    /// The accounts GUID subkey in particular was written out three times - twice in the
    /// signature code and once in a live test fixture - as a bare 32-character literal with
    /// no name attached. A typo in one copy is invisible on inspection and produces "no
    /// accounts found" rather than an error, so it exists here instead, named.
    /// </para>
    /// </summary>
    public static class OutlookProfileRegistry
    {
        /// <summary>Where Outlook keeps a user's own settings and profiles, relative to HKEY_CURRENT_USER.</summary>
        public const string OutlookRootKeyPath = OfficeSettingKeys.UserRoot + @"\Outlook";

        /// <summary>Profiles container, relative to <see cref="OutlookRootKeyPath"/>.</summary>
        public const string ProfilesSubKeyName = "Profiles";

        /// <summary>
        /// The per-account container inside a profile. An Outlook-internal GUID, stable
        /// across every Outlook version this product supports, and not documented anywhere
        /// but the profile itself.
        /// </summary>
        public const string AccountsSubKeyName = "9375CFF0413111d3B88A00104B2A6676";

        /// <summary>The key of one profile, relative to HKEY_CURRENT_USER.</summary>
        public static string ProfileKeyPath(string profile) => OutlookRootKeyPath + "\\" + ProfilesSubKeyName + "\\" + profile;

        /// <summary>
        /// The one walk over a key of a profile: every subkey, read now, with the values <paramref name="isRead"/> lets through. An
        /// account's key also holds its sealed password, which nothing here has any business loading. A key that is not there has none.
        /// </summary>
        internal static IReadOnlyList<ProfileRegistryEntry> ReadSubKeys(string keyPath, Func<string, bool> isRead)
        {
            var entries = new List<ProfileRegistryEntry>();
            using RegistryKey? parent = Registry.CurrentUser.OpenSubKey(keyPath);
            foreach (string name in parent?.GetSubKeyNames() ?? Array.Empty<string>())
            {
                using RegistryKey? entry = parent!.OpenSubKey(name);
                if (entry == null)
                {
                    continue;
                }

                var values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                foreach (string valueName in entry.GetValueNames())
                {
                    if (isRead(valueName))
                    {
                        values[valueName] = entry.GetValue(valueName);
                    }
                }

                entries.Add(new ProfileRegistryEntry(keyPath + "\\" + name, values));
            }

            return entries;
        }

        /// <summary>Sets a value of a profile's key that exists; never makes a key.</summary>
        internal static void SetValue(string keyPath, string valueName, object value, RegistryValueKind kind)
        {
            using RegistryKey? entry = Registry.CurrentUser.OpenSubKey(keyPath, writable: true);
            if (entry == null)
            {
                throw new InvalidOperationException("The account's key in the Outlook profile no longer exists: " + keyPath);
            }

            entry.SetValue(valueName, value, kind);
        }

        /// <summary>
        /// A text of the profile: REG_SZ or, by some writers, REG_BINARY - UTF-16LE with a terminating NUL. Null for anything else,
        /// an odd number of bytes included: that is no UTF-16, and half a name is worse than none.
        /// </summary>
        public static string? Text(object? raw)
        {
            string? text = raw as string ?? (raw is byte[] bytes && bytes.Length % 2 == 0 ? Encoding.Unicode.GetString(bytes) : null);
            return text?.TrimEnd('\0');
        }
    }
}
