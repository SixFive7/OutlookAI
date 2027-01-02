// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The Windows registry as OutlookAI uses it: the user's own part, HKEY_CURRENT_USER, to read and to write, and the machine's
    /// part to read. A key path is relative to its part. <see cref="WindowsRegistry.Live"/> is the real one; a test has its own.
    /// <para>
    /// Each call throws when Windows refuses it. A key or a value that is not there is no refusal. Whoever goes on without the
    /// answer takes the same call from <see cref="QuietRegistry"/>, which never throws.
    /// </para>
    /// </summary>
    public interface IWindowsRegistry
    {
        /// <summary>
        /// A value as it is stored, read now: an int for a REG_DWORD, a string for a REG_SZ and, filled in, for a REG_EXPAND_SZ, a
        /// string[] for a REG_MULTI_SZ and a byte[] for a REG_BINARY. Null when the key or the value is not there.
        /// </summary>
        object? Read(string keyPath, string valueName);

        /// <summary>The same from HKEY_LOCAL_MACHINE, always from what 64-bit programs see there.</summary>
        object? ReadMachine(string keyPath, string valueName);

        /// <summary>
        /// Writes an int as REG_DWORD, a string as REG_SZ, a string[] as REG_MULTI_SZ or a byte[] as REG_BINARY. Makes the key when
        /// it is not there.
        /// </summary>
        void Write(string keyPath, string valueName, object value);

        /// <summary>The same in a key that is there, for the keys that are Outlook's to make. False when it is not there.</summary>
        bool WriteInExistingKey(string keyPath, string valueName, object value);

        /// <summary>
        /// Deletes a value. Of several callers at the same moment, in one process or in several, true for the one that took it
        /// away; false when it was not there.
        /// </summary>
        bool Delete(string keyPath, string valueName);

        /// <summary>The names of a key's values; none when it is not there.</summary>
        IReadOnlyList<string> ValueNames(string keyPath);

        /// <summary>The names of the keys right below a key; none when it is not there.</summary>
        IReadOnlyList<string> KeyNames(string keyPath);
    }

    /// <summary>
    /// The registry of this PC, for the user this runs as. It needs no administrator rights.
    /// <para>
    /// It refuses a change under OutlookAI's own key while the uninstaller has that key set aside. An Outlook that is open then goes
    /// on, and what it wrote there would be deleted with the key the uninstaller's list names, after the person had heard that it was
    /// saved.
    /// </para>
    /// </summary>
    public sealed class WindowsRegistry : IWindowsRegistry
    {
        private readonly string _settingsKey;
        private readonly string _keptSettingsKey;
        private readonly string _setupMutex;

        private WindowsRegistry() : this(AddInServerContract.AppKeyPath, AddInServerContract.KeptSettingsKeyPath, InstallerRunning.MutexName)
        {
        }

        /// <summary>One with keys and a mutex of its own, as a test has.</summary>
        internal WindowsRegistry(string settingsKey, string keptSettingsKey, string setupMutex)
        {
            _settingsKey = settingsKey;
            _keptSettingsKey = keptSettingsKey;
            _setupMutex = setupMutex;
        }

        /// <summary>The one there is: it keeps nothing, so every read is of this moment.</summary>
        public static IWindowsRegistry Live { get; } = new WindowsRegistry();

        /// <inheritdoc />
        public object? Read(string keyPath, string valueName)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: false))
            {
                return key?.GetValue(valueName);
            }
        }

        /// <inheritdoc />
        public object? ReadMachine(string keyPath, string valueName)
        {
            // By name: a 32-bit Outlook is sent to Wow6432Node otherwise, where neither Office nor .NET writes what is read here.
            using (RegistryKey machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            using (RegistryKey? key = machine.OpenSubKey(keyPath, writable: false))
            {
                return key?.GetValue(valueName);
            }
        }

        /// <inheritdoc />
        public void Write(string keyPath, string valueName, object value)
        {
            RefuseWhileSetAside(keyPath);
            using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(keyPath))
            {
                if (key == null)
                {
                    throw new IOException("Could not open HKCU\\" + keyPath + " for writing.");
                }

                key.SetValue(valueName, value, KindOf(value));
            }
        }

        /// <inheritdoc />
        public bool WriteInExistingKey(string keyPath, string valueName, object value)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: true))
            {
                key?.SetValue(valueName, value, KindOf(value));
                return key != null;
            }
        }

        /// <inheritdoc />
        public bool Delete(string keyPath, string valueName)
        {
            RefuseWhileSetAside(keyPath);
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: true))
            {
                if (key == null)
                {
                    return false;
                }

                try
                {
                    key.DeleteValue(valueName, throwOnMissingValue: true);
                    return true;
                }
                catch (ArgumentException)
                {
                    // What .NET throws for a value that is not there.
                    return false;
                }
            }
        }

        /// <inheritdoc />
        public IReadOnlyList<string> ValueNames(string keyPath)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: false))
            {
                return key?.GetValueNames() ?? Array.Empty<string>();
            }
        }

        /// <inheritdoc />
        public IReadOnlyList<string> KeyNames(string keyPath)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: false))
            {
                return key?.GetSubKeyNames() ?? Array.Empty<string>();
            }
        }

        private void RefuseWhileSetAside(string keyPath)
        {
            if (!(keyPath + "\\").StartsWith(_settingsKey + "\\", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            using (RegistryKey? kept = Registry.CurrentUser.OpenSubKey(_keptSettingsKey, writable: false))
            {
                if (kept != null && InstallerRunning.Now(_setupMutex))
                {
                    throw new IOException("OutlookAI is being uninstalled, and its settings are set aside meanwhile.");
                }
            }
        }

        private static RegistryValueKind KindOf(object value)
        {
            return value switch
            {
                int => RegistryValueKind.DWord,
                string => RegistryValueKind.String,
                string[] => RegistryValueKind.MultiString,
                byte[] => RegistryValueKind.Binary,
                _ => throw new ArgumentException("There is no registry type for this value.", nameof(value)),
            };
        }
    }

    /// <summary>
    /// The registry for whoever goes on when Windows refuses: a read gives nothing then, and a write says that it was not done.
    /// Why, only a debugger hears. Who has to know that a read was refused, and not that there is no value, gives the list
    /// <c>unread</c>, which gets the key.
    /// </summary>
    public static class QuietRegistry
    {
        /// <summary>A value as it is stored; null also when it cannot be read.</summary>
        public static object? TryRead(this IWindowsRegistry registry, string keyPath, string valueName, ICollection<string>? unread = null) =>
            Try(() => registry.Read(keyPath, valueName), null, "read", @"HKCU\" + keyPath, valueName, unread);

        /// <summary>A value of the machine's part; null also when it cannot be read.</summary>
        public static object? TryReadMachine(
            this IWindowsRegistry registry, string keyPath, string valueName, ICollection<string>? unread = null) =>
            Try(() => registry.ReadMachine(keyPath, valueName), null, "read", @"HKLM\" + keyPath, valueName, unread);

        /// <summary>A REG_DWORD; null when there is none, when it is something else and when it cannot be read.</summary>
        public static int? TryReadNumber(this IWindowsRegistry registry, string keyPath, string valueName) =>
            registry.TryRead(keyPath, valueName) as int?;

        /// <summary>
        /// A switch that is on until somebody turns it off: no value, or a number other than 0. What stands there and is no
        /// number is no yes. Throws when it cannot be read: a no that cannot be read is no yes either.
        /// </summary>
        public static bool ReadSwitch(this IWindowsRegistry registry, string keyPath, string valueName)
        {
            object? stored = registry.Read(keyPath, valueName);
            return stored == null || (stored is int number && number != 0);
        }

        /// <summary><see cref="ReadSwitch"/>; null when it cannot be read, which its caller takes for off.</summary>
        public static bool? TryReadSwitch(this IWindowsRegistry registry, string keyPath, string valueName) =>
            Try(() => (bool?)registry.ReadSwitch(keyPath, valueName), null, "read", keyPath, valueName);

        /// <summary>A text; null when there is none, when it is something else and when it cannot be read.</summary>
        public static string? TryReadText(this IWindowsRegistry registry, string keyPath, string valueName) =>
            registry.TryRead(keyPath, valueName) as string;

        /// <summary>Writes a value as <see cref="IWindowsRegistry.Write"/> does; false when it was not written.</summary>
        public static bool TryWrite(this IWindowsRegistry registry, string keyPath, string valueName, object value) =>
            Try(() =>
            {
                registry.Write(keyPath, valueName, value);
                return true;
            }, false, "write", keyPath, valueName);

        /// <summary>Deletes a value; false only when it is still there. One that was not there at all is gone too.</summary>
        public static bool TryDelete(this IWindowsRegistry registry, string keyPath, string valueName) =>
            Try(() =>
            {
                registry.Delete(keyPath, valueName);
                return true;
            }, false, "delete", keyPath, valueName);

        /// <summary>The names of a key's values; none also when they cannot be read.</summary>
        public static IReadOnlyList<string> TryValueNames(this IWindowsRegistry registry, string keyPath) =>
            Try(() => registry.ValueNames(keyPath), Array.Empty<string>(), "list", keyPath, string.Empty);

        /// <summary>The names of the keys right below a key; none also when they cannot be read.</summary>
        public static IReadOnlyList<string> TryKeyNames(this IWindowsRegistry registry, string keyPath) =>
            Try(() => registry.KeyNames(keyPath), Array.Empty<string>(), "list", keyPath, string.Empty);

        private static T Try<T>(
            Func<T> call, T refused, string what, string keyPath, string valueName, ICollection<string>? unread = null)
        {
            try
            {
                return call();
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                Debug.WriteLine("Registry " + what + " of " + keyPath + "\\" + valueName + ": " + ex.Message);
                if (unread?.Contains(keyPath) == false)
                {
                    unread.Add(keyPath);
                }

                return refused;
            }
        }
    }
}
