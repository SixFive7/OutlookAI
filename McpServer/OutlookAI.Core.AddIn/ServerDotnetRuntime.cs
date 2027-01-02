// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The mail server's .NET runtime: which one it is, where OutlookAI keeps its own copy, and whether this PC has one the server can
    /// start on. Setup's helper (<c>OutlookAI.RuntimeSetup</c>) installs it, and the add-in asks before it registers the server in the
    /// AI apps.
    /// <para>
    /// The server looks for a runtime in two places (<c>AppHostDotNetSearch</c> in <c>McpServer/Directory.Build.props</c>):
    /// <c>..\..\dotnet</c> from its own folder, which for an installed server is <see cref="DefaultRoot"/>, and, only when that folder is
    /// not there, the .NET of the whole PC. It has its COM host run on the same one. Setup puts Microsoft's own runtime package in the
    /// first, which needs no administrator, so a silent update can do it too.
    /// </para>
    /// </summary>
    public static class ServerDotnetRuntime
    {
        /// <summary>
        /// The version of Microsoft.NETCore.App that setup installs. The server asks for 11.0.0, which every 11.x satisfies. Its major
        /// is that of the server's target framework, and Tools/Checks/check-pinned-constants.ps1 holds the two together.
        /// </summary>
        public const string Version = "11.0.1";

        /// <summary>
        /// The folder of OutlookAI's own copy, beside <c>Setup</c>. The server's project writes <c>..\..\</c> and this name into the
        /// server's executable (<c>AppHostRelativeDotNet</c>), and the uninstaller deletes the folder.
        /// </summary>
        public const string FolderName = "dotnet";

        /// <summary>The major version, "11".</summary>
        public static string Major => Version.Substring(0, Version.IndexOf('.'));

        /// <summary>%LOCALAPPDATA%\OutlookAI\dotnet, where setup puts OutlookAI's own copy.</summary>
        public static string DefaultRoot()
        {
            return Path.Combine(SharedState.Root, FolderName);
        }

        /// <summary>
        /// Whether <paramref name="root"/> has <see cref="Version"/>, so that setup's work is done. A server can start on less
        /// (<see cref="IsAvailable()"/>).
        /// </summary>
        public static bool IsInstalled(string? root)
        {
            return VersionsIn(root).Contains(Version);
        }

        /// <summary>The same for the folder setup installs into.</summary>
        public static bool IsInstalled()
        {
            return IsInstalled(DefaultRoot());
        }

        /// <summary>
        /// Whether the server can start on this PC: OutlookAI's own copy is whole, also an older 11.x that could not be replaced yet, or,
        /// where there is no such folder, the PC's own .NET has one.
        /// </summary>
        public static bool IsAvailable()
        {
            return IsAvailable(DefaultRoot());
        }

        /// <summary>The same with another folder for OutlookAI's own copy.</summary>
        public static bool IsAvailable(string root)
        {
            return Directory.Exists(root) ? VersionsIn(root).Any() && !HasLostAFile(root) : IsMachineWideInstalled();
        }

        /// <summary>Beside the files of OutlookAI's own copy: how many there are, as setup's helper unpacked them.</summary>
        public const string CountFile = "files-unpacked.txt";

        /// <summary>The number of files under <paramref name="folder"/>.</summary>
        public static int FilesIn(string folder) => Directory.GetFiles(folder, "*", SearchOption.AllDirectories).Length;

        /// <summary>
        /// Whether the copy under <paramref name="root"/> has fewer files than were unpacked. A virus scanner can take one away, and .NET
        /// starts no program without every file of it, while the two files that <see cref="VersionsIn"/> looks at can still be there. False
        /// when that is not known.
        /// </summary>
        public static bool HasLostAFile(string root)
        {
            try
            {
                return int.TryParse(File.ReadAllText(Path.Combine(root, CountFile)), NumberStyles.None, CultureInfo.InvariantCulture, out int unpacked)
                    && FilesIn(root) - 1 < unpacked;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return false;
            }
        }

        /// <summary>
        /// The runtimes of <see cref="Major"/> under <paramref name="root"/> that the server can start on: it loads the host resolver of
        /// a version from <c>host\fxr</c>, and that loads the shared framework of the same version from <c>shared</c>.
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

        /// <summary>
        /// The folders of <see cref="Major"/> in a folder that has one for each version. None when it cannot be read. A preview has a
        /// hyphen in its name, and the server, which asks for a release, does not start on one.
        /// </summary>
        private static IReadOnlyList<string> Versions(params string[] folder)
        {
            try
            {
                return Directory.GetDirectories(Path.Combine(folder), Major + ".*").Select(d => Path.GetFileName(d)!).Where(name => name.IndexOf('-') < 0).ToList();
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException)
            {
                return Array.Empty<string>();
            }
        }

        /// <summary>What a person reads while <see cref="IsAvailable()"/> is false, in OutlookAI Settings and in outlook_health.</summary>
        /// <param name="lastTry">What became of the try just made, one sentence (<see cref="RuntimeSetupTool.Run"/>), or null.</param>
        public static string MissingText(string? lastTry = null)
        {
            return MissingText(lastTry, IsInstalled() && HasLostAFile(DefaultRoot()));
        }

        /// <summary>The same where it is known whether OutlookAI's own copy is there and has lost a file, which only setup puts right.</summary>
        public static string MissingText(string? lastTry, bool lostAFile)
        {
            return (lostAFile
                    ? "The .NET " + Major + " runtime of OutlookAI's mail server has lost a file, as a virus scanner can take one away, so no AI app can start the server. "
                        + "Run the OutlookAI installer again, which puts the runtime there anew. "
                    : "The .NET " + Major + " runtime that OutlookAI's mail server needs is not on this PC, so no AI app can start the server. "
                        + (lastTry == null ? "" : lastTry + " ")
                        + "OutlookAI fetches it, about 40 MB, at every Outlook start until it is there; running the OutlookAI installer again does so too. ")
                + @"The log is %LOCALAPPDATA%\OutlookAI\" + FolderName + SetupLogSuffix + ".";
        }

        /// <summary>What the log of setup's helper is called, after the name of the runtime folder beside it: <c>dotnet-setup.log</c>.</summary>
        public const string SetupLogSuffix = "-setup.log";

        /// <summary>
        /// Whether the .NET of the whole PC has some Microsoft.NETCore.App of <see cref="Major"/>, which the server rolls forward to.
        /// The <c>x64\sharedhost</c> key, which every x64 installer of .NET writes, says where that .NET is, and its folders say what it
        /// has: the <c>sharedfx</c> key can be absent where the runtime is there. Without the key there is none the x64 server can use:
        /// on an ARM64 PC, Program Files holds the ARM64 one.
        /// </summary>
        public static bool IsMachineWideInstalled()
        {
            try
            {
                return WindowsRegistry.Live.ReadMachine(@"SOFTWARE\dotnet\Setup\InstalledVersions\x64\sharedhost", "Path") is string path
                    && path.Length > 0 && Versions(path, "shared", "Microsoft.NETCore.App").Any();
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is System.Security.SecurityException)
            {
                System.Diagnostics.Debug.WriteLine("machine-wide runtime probe: " + ex.Message);
                return false;
            }
        }
    }
}
