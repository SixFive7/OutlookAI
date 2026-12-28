using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Text;
using Microsoft.Win32;

// The Office major versions this product supports and the probe that finds the installed one.
// Core's AddIn\OfficeVersions.cs is the add-in's too (Q163 (a), Q167 (a)), so this is not a copy of
// the add-in's list - it is the add-in's list, probed in the add-in's order.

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
    /// <para>
    /// The Office MAJOR in those addresses used to be a hardcoded 16.0, which was the same
    /// defect one level up: on Outlook 2013 (15.0) or a future 17.0 every read landed in a hive
    /// Outlook never writes, so accounts, signature defaults and the Outlook search settings all
    /// came back EMPTY - identical in the payload to a healthy machine with nothing configured,
    /// and with no diagnostic anywhere. It is now detected once per process from the registry,
    /// and <c>outlook_health</c> reports both the version found and the fact that none was.
    /// </para>
    /// </summary>
    public static class OutlookProfileRegistry
    {
        /// <summary>
        /// Office majors this product looks for, NEWEST FIRST - the probe order, so a machine
        /// with two Office versions installed is treated as the newer of them. The same array
        /// the add-in probes and the same one <c>Installer.iss</c>'s resiliency exemptions are
        /// checked against; read-only here, because <c>HealthReporting</c>'s diagnostic names what
        /// it looked for and <c>OfficeVersions.Supported</c> is an array anyone holding it could
        /// change.
        /// </summary>
        public static readonly IReadOnlyList<string> SupportedOfficeVersions =
            new ReadOnlyCollection<string>((string[])OfficeVersions.Supported.Clone());

        /// <summary>
        /// The major whose hives are read when detection finds nothing. Current Outlook, so a
        /// machine whose registry cannot be probed behaves exactly as the server did before
        /// detection existed - it just now says so instead of reporting an empty profile.
        /// </summary>
        public const string FallbackOfficeVersion = OfficeVersions.Fallback;

        /// <summary>
        /// The Office major actually registered on this machine, or null when NONE of
        /// <see cref="SupportedOfficeVersions"/> is. Null is the reportable state the health
        /// report turns into a problem line; every other caller wants
        /// <see cref="OfficeVersion"/>, which substitutes the fallback.
        /// <para>
        /// Detected ONCE per process. Outlook's major does not change under a running server,
        /// and the alternative is a registry open on every signature read.
        /// </para>
        /// </summary>
        public static readonly string? DetectedOfficeVersion;

        /// <summary>
        /// The Office major every registry path below is built from: the detected one, or
        /// <see cref="FallbackOfficeVersion"/> when nothing was detected.
        /// </summary>
        public static readonly string OfficeVersion;

        /// <summary>
        /// HKCU root of Outlook's own settings, for the Office major this machine actually has.
        /// No longer a <c>const</c>: it is computed from <see cref="OfficeVersion"/>, so callers
        /// that used to copy it into a <c>const</c> of their own hold a <c>static readonly</c>
        /// now.
        /// </summary>
        public static readonly string OutlookRootKeyPath;

        static OutlookProfileRegistry()
        {
            string detected;
            bool found = OfficeVersions.TryDetectOutlookVersion(out detected);
            DetectedOfficeVersion = found ? detected : null;
            OfficeVersion = detected;
            OutlookRootKeyPath = BuildOutlookRootKeyPath(detected);
        }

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

        /// <summary>
        /// The HKCU Outlook root for an arbitrary Office major. Pure, so the 15.0 and 17.0
        /// shapes are assertable on a machine that has neither installed.
        /// </summary>
        public static string BuildOutlookRootKeyPath(string officeVersion)
        {
            if (officeVersion == null)
            {
                throw new ArgumentNullException(nameof(officeVersion));
            }

            return OfficeVersions.OutlookKeyPath(officeVersion);
        }

        /// <summary>
        /// Whether an <c>...\Office\&lt;major&gt;\Outlook</c> key with these values and subkeys is
        /// a REAL Outlook hive, or just the shell this product's own installer leaves behind.
        /// <para>
        /// This is not pedantry, it is the whole detection. <c>Installer.iss</c> writes a
        /// resiliency exemption under EVERY supported major, and creating that value creates the
        /// <c>Outlook</c> key above it - so on every machine this product is installed on, all
        /// three keys exist and a bare "does the key exist?" probe answers the FIRST version
        /// tried, 16.0, on a 2013 or 17.0 machine as readily as on a 2016 one. That is the very
        /// defect the detection was added to remove. The rule: at least one value, or at least
        /// one subkey that is not <c>Resiliency</c>.
        /// </para>
        /// </summary>
        public static bool IsOutlookHive(string[] valueNames, string[] subKeyNames)
        {
            return OfficeVersions.IsOutlookHive(valueNames, subKeyNames);
        }

        /// <summary>
        /// The subkey name the rule above discounts, because this product's installer creates it
        /// for majors that are not installed. Public so a test can state the trap by name.
        /// </summary>
        public const string InstallerFootprintSubKeyName = OfficeVersions.InstallerFootprintSubKeyName;

        /// <summary>
        /// Detects the Office major from a caller-supplied "is there a real Outlook hive here?"
        /// predicate (handed the FULL HKCU path), returning null when none of
        /// <see cref="SupportedOfficeVersions"/> qualifies. The pure seam behind
        /// <see cref="DetectedOfficeVersion"/>: this machine has exactly one Office version
        /// really installed, so the 15.0, 17.0 and nothing-found paths are unreachable in a real
        /// registry without a second Outlook installation.
        /// </summary>
        public static string? DetectOfficeVersion(Func<string, bool> outlookKeyExists)
        {
            string detected;
            return OfficeVersions.TryDetectOutlookVersion(outlookKeyExists, out detected) ? detected : null;
        }
    }
}
