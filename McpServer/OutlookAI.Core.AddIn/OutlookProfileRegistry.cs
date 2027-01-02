// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Text;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Where Outlook keeps its profiles in the registry, and how their values are read and written.</summary>
    public static class OutlookProfileRegistry
    {
        /// <summary>Where Outlook keeps a user's own settings and profiles, relative to HKEY_CURRENT_USER.</summary>
        public const string OutlookRootKeyPath = OfficeSettingKeys.UserRoot + @"\Outlook";

        /// <summary>The key that holds the profiles, below <see cref="OutlookRootKeyPath"/>.</summary>
        public const string ProfilesSubKeyName = "Profiles";

        /// <summary>
        /// The subkey of a profile that holds its accounts: the same in every Outlook version OutlookAI supports, and not
        /// documented. A wrong character in it reads as a profile without accounts.
        /// </summary>
        public const string AccountsSubKeyName = "9375CFF0413111d3B88A00104B2A6676";

        /// <summary>The key of one profile, relative to HKEY_CURRENT_USER.</summary>
        public static string ProfileKeyPath(string profile) => OutlookRootKeyPath + "\\" + ProfilesSubKeyName + "\\" + profile;

        /// <summary>
        /// Every subkey of a profile's key, read now, with the values <paramref name="isRead"/> lets through: an account's key also
        /// holds its sealed password, which must not be loaded. Empty when the key is not there.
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
        /// A text of the profile: REG_SZ or, by some writers, REG_BINARY in UTF-16LE with a NUL at its end. Null for anything else,
        /// an odd number of bytes included: half a name is worse than none.
        /// </summary>
        public static string? Text(object? raw)
        {
            string? text = raw as string ?? (raw is byte[] bytes && bytes.Length % 2 == 0 ? Encoding.Unicode.GetString(bytes) : null);
            return text?.TrimEnd('\0');
        }
    }
}
