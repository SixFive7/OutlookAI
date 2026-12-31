// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// THE MAIL SERVER'S .NET RUNTIME (Q172, decided by the maintainer 2026-11-18): which one the server
    /// runs on, where OutlookAI keeps its own copy of it, and whether this machine has a runtime the
    /// server can start on. The one copy of those answers (Q154): setup's helper
    /// (<c>OutlookAI.RuntimeSetup</c>) installs into <see cref="DefaultRoot"/> and checks its work with
    /// <see cref="IsInstalled(string)"/>, and the add-in asks <see cref="IsAvailable()"/> before it registers the
    /// server in the AI apps.
    /// <para>
    /// <b>Where the server finds it.</b> The server and its COM host are framework-dependent .NET 11
    /// executables, and their apphost looks for a runtime in two places, in order
    /// (<c>AppHostDotNetSearch</c> in their project files): <c>..\..\dotnet</c> from the executable's
    /// own folder - <c>%LOCALAPPDATA%\OutlookAI\Setup\McpServer</c> once installed, so this folder - and
    /// then the machine-wide .NET, where a developer's SDK or a user's own install of .NET 11 sits.
    /// Setup puts Microsoft's own runtime package for <see cref="Version"/> in the first, per user and
    /// with no administrator rights, so an update installed silently gets it too.
    /// </para>
    /// <para>
    /// The add-in reaches Core only through this namespace (Q164 (a)): nothing here touches Outlook,
    /// COM or the index - a registry read and a few file probes.
    /// </para>
    /// </summary>
    public static class ServerDotnetRuntime
    {
        /// <summary>
        /// The Microsoft.NETCore.App version setup installs for the server and its COM host. Their
        /// runtimeconfig asks for 11.0.0, which any 11.x satisfies. Its major is the server's target
        /// framework's: Tools/Checks/check-pinned-constants.ps1 holds the two together.
        /// </summary>
        public const string Version = "11.0.1";

        /// <summary>
        /// The private copy's folder, in OutlookAI's per-user folder beside <c>Setup</c>. The server's
        /// project bakes <c>..\..\</c> and this name into its apphost (<c>AppHostRelativeDotNet</c>),
        /// and setup's uninstaller deletes it.
        /// </summary>
        public const string FolderName = "dotnet";

        /// <summary>The major version, "11", that a machine-wide runtime must have.</summary>
        public static string Major => Version.Substring(0, Version.IndexOf('.'));

        /// <summary>%LOCALAPPDATA%\OutlookAI\dotnet, where setup installs the private copy.</summary>
        public static string DefaultRoot()
        {
            return Path.Combine(SharedState.Root, FolderName);
        }

        /// <summary>
        /// Whether setup's work is done: <paramref name="root"/> holds <see cref="Version"/>. A server can start on less,
        /// which is <see cref="IsAvailable()"/>.
        /// </summary>
        public static bool IsInstalled(string? root)
        {
            return VersionsIn(root).Contains(Version);
        }

        /// <summary><see cref="IsInstalled(string)"/> for the folder setup installs into.</summary>
        public static bool IsInstalled()
        {
            return IsInstalled(DefaultRoot());
        }

        /// <summary>
        /// Whether the server can start on this machine: some 11.x is complete in the private folder, the one a move of
        /// <see cref="Version"/> could not replace yet included, or a machine-wide Microsoft.NETCore.App of the same major
        /// is installed, which is where the apphost looks next.
        /// </summary>
        public static bool IsAvailable()
        {
            return IsAvailable(DefaultRoot());
        }

        /// <summary><see cref="IsAvailable()"/> with another private folder.</summary>
        public static bool IsAvailable(string root)
        {
            return VersionsIn(root).Any() || IsMachineWideInstalled();
        }

        /// <summary>
        /// The runtimes of <see cref="Major"/> under <paramref name="root"/> the apphost can start the server on: it loads
        /// the host resolver of a version from <c>host\fxr</c>, and that one loads the shared framework of the same
        /// version from <c>shared</c>.
        /// </summary>
        public static IReadOnlyList<string> VersionsIn(string? root)
        {
            if (string.IsNullOrEmpty(root))
                return Array.Empty<string>();

            return Versions(root!, "host", "fxr")
                .Where(v => File.Exists(HostResolver(root!, v)) && File.Exists(Path.Combine(root!, "shared", "Microsoft.NETCore.App", v, "System.Private.CoreLib.dll")))
                .ToList();
        }

        /// <summary>The host resolver of a version under <paramref name="root"/>, which every server that runs on it holds open.</summary>
        public static string HostResolver(string root, string version)
        {
            return Path.Combine(root, "host", "fxr", version, "hostfxr.dll");
        }

        /// <summary>The names of the folders of <see cref="Major"/> in a folder that has one for each version. None when it cannot be read.</summary>
        private static IReadOnlyList<string> Versions(params string[] folder)
        {
            try
            {
                return Directory.GetDirectories(Path.Combine(folder), Major + ".*").Select(d => Path.GetFileName(d)!).ToList();
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException)
            {
                return Array.Empty<string>();
            }
        }

        /// <summary>
        /// What a person reads while <see cref="IsAvailable"/> is false, in OutlookAI Settings and in outlook_health.
        /// </summary>
        /// <param name="lastTry">What became of the try just made, one sentence (<see cref="RuntimeSetupTool.Run"/>), or null.</param>
        public static string MissingText(string? lastTry = null)
        {
            return "The .NET " + Major + " runtime that OutlookAI's mail server needs is not on this PC, so no AI app can start the server. "
                + (lastTry == null ? "" : lastTry + " ")
                + "OutlookAI fetches it, about 40 MB, at every Outlook start until it is there; running the OutlookAI installer again does so too. "
                + @"The log is %LOCALAPPDATA%\OutlookAI\" + FolderName + SetupLogSuffix + ".";
        }

        /// <summary>What the name of the setup helper's log adds to the runtime folder's: <c>dotnet-setup.log</c>, beside it.</summary>
        public const string SetupLogSuffix = "-setup.log";

        /// <summary>
        /// True when the machine-wide .NET holds some Microsoft.NETCore.App of <see cref="Major"/>:
        /// the server's roll-forward (Minor) takes a newer 11.x but never a 12.x or a 10.x. Probes the
        /// folders, because the <c>sharedfx</c> registry key is absent on machines that do have the
        /// runtime; the <c>x64\sharedhost</c> key, which every x64 .NET installer writes, says where they are.
        /// Without that key there is none the x64 server can use: on an ARM64 PC, Program Files holds the ARM64 one.
        /// </summary>
        public static bool IsMachineWideInstalled()
        {
            try
            {
                // The 64-bit registry view explicitly: Outlook may be a 32-bit process, and under WOW64 the
                // default view would redirect into Wow6432Node.
                using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey? key = hklm.OpenSubKey(@"SOFTWARE\dotnet\Setup\InstalledVersions\x64\sharedhost"))
                    return key?.GetValue("Path") is string path && path.Length > 0 && Versions(path, "shared", "Microsoft.NETCore.App").Any();
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is System.Security.SecurityException)
            {
                System.Diagnostics.Debug.WriteLine("machine-wide runtime probe: " + ex.Message);
                return false;
            }
        }
    }
}
