using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;

using Microsoft.Win32;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// What the last look at each folder mail by mail said, for every mail server of this user. Two equal numbers can hide a
    /// mail that is missing beside an entry of one that is gone, and nothing changes them afterwards: so each folder is looked
    /// at once, and one in which that was found is not taken at its numbers by a server that started later.
    /// </summary>
    internal interface ILookedAtFolders
    {
        /// <summary>
        /// By folder (<see cref="NameOf"/>): true when every mail was there and nothing was left over, false when both a mail was
        /// missing and an entry was left over. A folder that was not looked at, or in which only one of the two was found, is not
        /// in it. Never throws.
        /// </summary>
        IReadOnlyDictionary<string, bool> Read();

        /// <summary>Keeps what a look found; null takes away what was kept. Never throws: without it the folder is looked at once more.</summary>
        void Remember(string name, bool? clean);
    }

    /// <summary>The registry of the user this runs as, one value per folder. Its name is a hash, so no name of a folder or a mailbox stands there.</summary>
    internal sealed class LookedAtFoldersRegistry : ILookedAtFolders
    {
        /// <summary>The key under HKEY_CURRENT_USER.</summary>
        internal const string KeyPath = AddInServerContract.AppKeyPath + @"\Search\LookedAt";

        /// <summary>A folder's name in the list, from the key its looks are remembered by.</summary>
        internal static string NameOf(string folder)
        {
            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(folder.ToUpperInvariant())).Substring(0, 32);
        }

        /// <inheritdoc/>
        public IReadOnlyDictionary<string, bool> Read()
        {
            var folders = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(KeyPath))
                {
                    foreach (string name in key?.GetValueNames() ?? Array.Empty<string>())
                    {
                        if (key!.GetValue(name) is int clean)
                        {
                            folders[name] = clean != 0;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("LookedAtFoldersRegistry.Read: " + ex.Message);
            }

            return folders;
        }

        /// <inheritdoc/>
        public void Remember(string name, bool? clean)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(KeyPath))
                {
                    if (clean == null)
                    {
                        key.DeleteValue(name, throwOnMissingValue: false);
                    }
                    else
                    {
                        key.SetValue(name, clean.Value ? 1 : 0, RegistryValueKind.DWord);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("LookedAtFoldersRegistry.Remember: " + ex.Message);
            }
        }
    }
}
