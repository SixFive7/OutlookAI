// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The installer an update downloads into the user's temp folder: the name of its file, and the script that runs it once Outlook
    /// has closed. The add-in's <c>UpdateService</c> downloads the file, checks its signature and hands the script to a hidden Windows
    /// PowerShell, which outlives Outlook.
    /// </summary>
    public static class UpdateInstaller
    {
        /// <summary>
        /// How long the script waits after Outlook has gone, so that it sees an Outlook that is opened again at once. One that is opened
        /// later, while setup is at work, is left alone: it starts with the version it finds, or without OutlookAI in the few seconds in
        /// which setup has that switched off.
        /// </summary>
        public const int GraceSeconds = 2;

        /// <summary>
        /// Windows' entry for the installed OutlookAI, with its version: setup writes it and the uninstaller removes it. Its name comes
        /// from <c>AppId</c> in <c>Installer.iss</c>.
        /// </summary>
        public const string UninstallKey = @"HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\{78AF2871-0CEB-4451-B80D-455552E37C91}_is1";

        /// <summary>The name of Outlook's process.</summary>
        public const string OutlookProcess = "outlook";

        private const string Arguments = "/SILENT /SP- /NOCANCEL /NORESTART /NORESTARTAPPLICATIONS";

        /// <summary>A new name for each download, so that nobody can put a file in its place beforehand.</summary>
        public static string NewName()
        {
            return "OutlookAI-" + Path.GetRandomFileName() + ".exe";
        }

        /// <summary>
        /// Whether a file has a name of <see cref="NewName"/>'s: a download that nobody needs once a new one starts. A release's own
        /// installer, <c>OutlookAI-v3.2.0.1900.exe</c>, does not.
        /// </summary>
        public static bool IsName(string fileName)
        {
            return Regex.IsMatch(fileName, @"\AOutlookAI-[a-z0-9]{8}\.[a-z0-9]{3}\.exe\z", RegexOptions.CultureInvariant);
        }

        /// <summary>
        /// The copy of itself that setup leaves beside its folder when a silent update was refused, because a program had OutlookAI's
        /// files open (<c>RefusedCopy</c> in Installer.iss). The next update is made from it, which saves a download of 48 MB.
        /// </summary>
        public static string RefusedCopy => Path.Combine(SharedState.Root, "Setup.update.exe");

        /// <summary>Whether <paramref name="installer"/> is there and says that it installs <paramref name="release"/>.</summary>
        public static bool Installs(string installer, Version release)
        {
            return File.Exists(installer)
                && Version.TryParse((FileVersionInfo.GetVersionInfo(installer).ProductVersion ?? "").Trim(), out Version? version)
                && version == release;
        }

        /// <summary>
        /// Waits for this user's Outlook to close and runs <paramref name="installer"/>. Not when OutlookAI is uninstalled or already as
        /// new, because Outlook can stay open for days after the download and a person can install a newer version meanwhile; not when an
        /// Outlook is open again, whose own updater then takes the update up; and not while setup or the uninstaller is at work. The file
        /// goes in every case.
        /// </summary>
        /// <param name="outlook">The name of Outlook's process. This and the two after it are others in a test.</param>
        public static string Script(string installer, string outlook = OutlookProcess, string uninstallKey = UninstallKey, string setupMutex = InstallerRunning.MutexName)
        {
            string file = Quoted(installer);
            return string.Join("\n",
                "$session = (Get-Process -Id $PID).SessionId",
                "$outlook = { Get-Process -Name " + Quoted(outlook) + " -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session } }",
                "& $outlook | Wait-Process",
                "Start-Sleep -Seconds " + GraceSeconds.ToString(CultureInfo.InvariantCulture),
                "$setup = $null",
                "try { [void][System.Threading.Mutex]::TryOpenExisting(" + Quoted(setupMutex) + ", [ref]$setup) } catch { }",
                // A version that cannot be read counts as none. Inno Setup fills the installer's up with spaces.
                "$old = [string](Get-ItemProperty -LiteralPath " + Quoted(uninstallKey) + " -ErrorAction SilentlyContinue).DisplayVersion -as [version]",
                "$new = (Get-Item -LiteralPath " + file + ").VersionInfo.ProductVersion.Trim() -as [version]",
                "if ($old -and $new -and $old -lt $new -and -not (& $outlook) -and -not $setup) {",
                "    Start-Process " + file + " -ArgumentList " + Quoted(Arguments) + " -Wait",
                "}",
                "Remove-Item -LiteralPath " + file + " -ErrorAction SilentlyContinue");
        }

        /// <summary>A hidden Windows PowerShell with <paramref name="script"/>. It goes on when Outlook ends.</summary>
        public static ProcessStartInfo Launcher(string script)
        {
            return new ProcessStartInfo
            {
                FileName = "powershell.exe",
                Arguments = "-WindowStyle Hidden -ExecutionPolicy Bypass -EncodedCommand " + Convert.ToBase64String(Encoding.Unicode.GetBytes(script)),
                UseShellExecute = false,
                CreateNoWindow = true
            };
        }

        /// <summary>
        /// A text between PowerShell's single quotes, where two of them stand for one. PowerShell takes the four typographic ones for the
        /// same character.
        /// </summary>
        private static string Quoted(string text)
        {
            return "'" + Regex.Replace(text, "['\u2018-\u201B]", "$0$0") + "'";
        }
    }
}
