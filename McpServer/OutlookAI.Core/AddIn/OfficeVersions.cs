using System;

using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// WHICH OFFICE MAJOR VERSIONS THIS PRODUCT KNOWS ABOUT, IN ONE PLACE.
    ///
    /// Office puts everything per-user under <c>HKCU\Software\Microsoft\Office\&lt;major&gt;\</c>,
    /// and the major is not a number the code can infer - 16.0 is Outlook 2016 through
    /// Microsoft 365, and 17.0 is whatever comes next. Three separate places used
    /// to spell that list out for themselves: the theme probe listed 16/17/15, the installer's
    /// resiliency exemption listed 16/15/17 with a comment claiming it matched "versions checked
    /// elsewhere", and the tuning service silently assumed 16.0 in all four of its registry
    /// paths. The last of those was a real defect rather than untidiness: on a future 17.0 it
    /// wrote its values into a hive Outlook never reads, so the settings dialog showed every
    /// value as pending forever and the user was told to restart Outlook indefinitely.
    ///
    /// <para>
    /// Outlook 2013 (15.0) is not among them since 2026-12-29: Outlook 2016 is the oldest version
    /// OutlookAI supports.
    /// </para>
    ///
    /// <para>
    /// The MCP server had the SAME defect, read-side: its Outlook Search key, that key's Policies
    /// mirror and the whole profile registry (accounts, signature defaults) were hardcoded to
    /// 16.0, so a 17.0 machine got an empty answer that looked exactly like a broken
    /// install. Both use this one class, which is what makes the two halves probe the SAME versions
    /// in the SAME order by construction: it is OutlookAI.Core's, in the add-in namespace the add-in
    /// may use (Q163 (a), Q164 (a)), and the add-in references Core's net48 build (Q167 (a)).
    /// <c>OutlookProfileRegistry</c> re-exports what the server's callers need.
    /// </para>
    ///
    /// <para>
    /// Detection reports "nothing found" as a <c>bool</c> plus an <c>out</c> that is always
    /// assigned rather than a null string: the file was written to compile as C# 7.3 inside the
    /// add-in and nullable-enabled inside Core, before stage S3 of the code-sharing refactor moved
    /// it here. The add-in compiles as C# 15 on .NET Framework 4.8 since Q172 (2026-11-18), so nothing
    /// here may need the modern runtime to call.
    /// </para>
    ///
    /// <para>
    /// <see cref="Supported"/> is also checked against <c>Installer.iss</c>'s resiliency entries
    /// by <c>Tools/Checks/check-pinned-constants.ps1</c> (#4), because the installer is Pascal
    /// and cannot read a C# constant.
    /// </para>
    /// </summary>
    public static class OfficeVersions
    {
        /// <summary>
        /// Office major versions this product supports, in PROBE ORDER: the first one actually
        /// present on the machine wins. 16.0 stands first because every Outlook since 2016 is
        /// 16.0.
        /// </summary>
        public static readonly string[] Supported = { "16.0", "17.0" };

        /// <summary>
        /// The version used when nothing can be detected. Current Outlook, so a machine whose
        /// registry has not been probed successfully behaves exactly as the add-in did before
        /// detection existed. Callers that need to TELL a fallback from a detection - the health
        /// report does, because "the hive is empty" and "there is no such hive" look identical
        /// from the outside - use <see cref="TryDetectOutlookVersion(out string)"/>, whose bool
        /// says which of the two happened.
        /// </summary>
        public const string Fallback = "16.0";

        /// <summary>Where Office keeps a user's own settings under HKEY_CURRENT_USER, a key per major below it.</summary>
        internal const string OfficeRootKeyPath = @"Software\Microsoft\Office\";

        /// <summary>
        /// HKCU path of Outlook's own key for one Office major. One spelling of that hive root,
        /// shared by the probe below and by every path the server builds from the detected
        /// version, so the two cannot drift into reading different hives.
        /// </summary>
        public static string OutlookKeyPath(string version)
        {
            return OfficeRootKeyPath + version + @"\Outlook";
        }

        /// <summary>
        /// HKCU path of Office's shared <c>Common</c> key for one Office major - the SIBLING of
        /// <see cref="OutlookKeyPath"/>, not a child of it. The Office UI theme lives there
        /// (<c>UI Theme</c>), so the add-in's <c>ThemeService</c> builds its path from here and
        /// picks the version the same way everything else does: from the detection, not from
        /// whichever supported major's key happens to open first.
        /// <para>
        /// The sibling relationship is why that old first-key-wins loop was latent rather than
        /// live. <c>Installer.iss</c> manufactures an <c>...\Office\&lt;major&gt;\Outlook</c> key
        /// for EVERY supported major (see <see cref="InstallerFootprintSubKeyName"/>), which is
        /// exactly what made the key-exists probe useless - but it writes nothing under
        /// <c>Common</c>, so our own footprint cannot manufacture a phantom <c>Common</c>.
        /// Measured on this developer machine (2026-08-18): <c>Common</c> existed for 16.0 only,
        /// while a phantom 17.0 <c>Outlook</c> key was present.
        /// </para>
        /// </summary>
        public static string CommonKeyPath(string version)
        {
            return OfficeRootKeyPath + version + @"\Common";
        }

        /// <summary>
        /// The Office major version this Outlook is running as, or <see cref="Fallback"/> when
        /// none is detected. Convenience over <see cref="TryDetectOutlookVersion(out string)"/>
        /// for the callers that only need a hive to write into.
        /// </summary>
        public static string DetectOutlookVersion()
        {
            string version;
            TryDetectOutlookVersion(out version);
            return version;
        }

        /// <summary>
        /// Detects the Office major version from which
        /// <c>HKCU\Software\Microsoft\Office\&lt;major&gt;\Outlook</c> key is a REAL Outlook hive
        /// (<see cref="IsOutlookHive"/>, not merely present), in the order of <see cref="Supported"/>.
        /// Returns false when NONE of <see cref="Supported"/> is present, with
        /// <paramref name="version"/> set to <see cref="Fallback"/> - a reportable state, not an
        /// exception, because a probe that threw would take the health report down with it.
        ///
        /// Registry rather than <c>Application.Version</c> on purpose: the callers are
        /// registry-only services that must stay usable off the UI thread and without COM (the
        /// server has no Outlook object model at all when Outlook is closed), and Outlook writes
        /// this key as soon as it has a profile.
        /// </summary>
        public static bool TryDetectOutlookVersion(out string version)
        {
            return TryDetectOutlookVersion(HasOutlookKey, out version);
        }

        /// <summary>
        /// The subkey this product's OWN installer creates under EVERY supported major, which is
        /// why the mere existence of an <c>...\Office\&lt;major&gt;\Outlook</c> key proves nothing.
        /// <c>Installer.iss</c> writes
        /// <c>...\Office\{16.0,17.0}\Outlook\Resiliency\DoNotDisableAddinList</c> on every
        /// install - deliberately, so the add-in survives a slow start on whichever Outlook is
        /// really there - and creating that value creates the whole path above it. Measured on
        /// this developer machine (2026-08-17): the 17.0 key exists, holding
        /// <c>Resiliency</c> and NOTHING else, while the real 16.0 key holds 31 subkeys and 4
        /// values. A probe that only asked "does the key exist?" would therefore answer 16.0 on
        /// every machine this product is installed on, INCLUDING the 17.0 machines the
        /// detection exists for.
        /// <para>
        /// The add-in's own settings - <c>Search</c>, <c>Cached Mode</c>, <c>PST</c> - are not discounted.
        /// Releases up to 3.1.0.325 wrote them under 16.0 whatever the Outlook, so all they can do is make
        /// 16.0 the answer, and that is the right answer on every PC with an Outlook OutlookAI supports.
        /// </para>
        /// </summary>
        public const string InstallerFootprintSubKeyName = "Resiliency";

        /// <summary>
        /// Whether an <c>...\Office\&lt;major&gt;\Outlook</c> key is a real Outlook hive rather
        /// than the shell our own installer leaves behind: it must carry at least one VALUE, or
        /// at least one subkey that is not <see cref="InstallerFootprintSubKeyName"/>. A used
        /// Outlook has both in quantity (Profiles, Options, Setup, Security, DefaultProfile...);
        /// a version we merely wrote a resiliency exemption for has neither.
        /// <para>
        /// Pure, and public through <c>OutlookProfileRegistry.IsOutlookHive</c>, because this is
        /// the rule that decides the answer and the only way to test it against a hive shape this
        /// machine does not have.
        /// </para>
        /// </summary>
        public static bool IsOutlookHive(string[] valueNames, string[] subKeyNames)
        {
            if (valueNames != null && valueNames.Length > 0)
            {
                return true;
            }

            if (subKeyNames == null)
            {
                return false;
            }

            foreach (string name in subKeyNames)
            {
                if (!string.Equals(name, InstallerFootprintSubKeyName, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// The pure half of the detection above: same list, same order, same fallback, with the
        /// registry replaced by <paramref name="outlookKeyExists"/>, which is handed the FULL key
        /// path (<see cref="OutlookKeyPath"/>) rather than the bare version and answers the
        /// <see cref="IsOutlookHive"/> question rather than a bare key-exists one. This is the
        /// seam tests use - this machine has one Office version really installed, so the 17.0
        /// and nothing-found paths are not otherwise reachable without a second Outlook.
        /// A predicate that throws counts as "not present" and the probe carries on.
        /// </summary>
        public static bool TryDetectOutlookVersion(Func<string, bool> outlookKeyExists, out string version)
        {
            if (outlookKeyExists == null)
            {
                throw new ArgumentNullException(nameof(outlookKeyExists));
            }

            foreach (string candidate in Supported)
            {
                bool present;
                try
                {
                    present = outlookKeyExists(OutlookKeyPath(candidate));
                }
                catch (Exception ex) when (!(ex is OutOfMemoryException))
                {
                    // A key we cannot look at tells us nothing; try the next version.
                    present = false;
                }

                if (present)
                {
                    version = candidate;
                    return true;
                }
            }

            version = Fallback;
            return false;
        }

        /// <summary>
        /// Live registry predicate: is there a REAL Outlook hive at this HKCU path? Deliberately
        /// not a bare key-exists check - see <see cref="InstallerFootprintSubKeyName"/> for why
        /// that answer would be yes for every supported major on every machine we ship to.
        /// <para>
        /// Internal rather than private so a caller that wants the seam-shaped overload above can
        /// hand it the REAL probe (the add-in's <c>ThemeService</c> does) instead of writing a
        /// second live predicate that could drift from this one.
        /// </para>
        /// </summary>
        public static bool HasOutlookKey(string keyPath)
        {
            using (var key = Registry.CurrentUser.OpenSubKey(keyPath))
            {
                if (key == null)
                {
                    return false;
                }

                return IsOutlookHive(key.GetValueNames(), key.GetSubKeyNames());
            }
        }
    }
}
