using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The installer an update downloads into the user's temp folder: the name of its file, and the script that runs it once
    /// Outlook has closed. The add-in's <c>UpdateService</c> downloads the file, checks its signature and hands the script to
    /// a hidden Windows PowerShell, which outlives Outlook.
    /// </summary>
    public static class UpdateInstaller
    {
        /// <summary>
        /// How long the script waits after Outlook has gone: Windows then lets go of the add-in's files, and an Outlook that is
        /// opened again at once is seen. An Outlook opened later than that, while setup starts, is found by setup, which
        /// closes it.
        /// </summary>
        public const int GraceSeconds = 2;

        /// <summary>What marks the add-in as installed: setup writes this key and the uninstaller removes it.</summary>
        public const string AddInKey = @"HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI";

        private const string Arguments = "/SILENT /SP- /NOCANCEL /NORESTART /NORESTARTAPPLICATIONS";

        /// <summary>A new name for each download, so that nobody can put a file in its place beforehand.</summary>
        public static string NewName()
        {
            return "OutlookAI-" + Path.GetRandomFileName() + ".exe";
        }

        /// <summary>
        /// Whether a file has a name of <see cref="NewName"/>'s, and so is a download nobody needs any more once a new one
        /// starts. A release's own installer, <c>OutlookAI-v3.2.0.1900.exe</c>, never has.
        /// </summary>
        public static bool IsName(string fileName)
        {
            return Regex.IsMatch(fileName, @"\AOutlookAI-[a-z0-9]{8}\.[a-z0-9]{3}\.exe\z", RegexOptions.CultureInvariant);
        }

        /// <summary>
        /// The copy of itself that setup leaves beside its folder when a silent update was refused, because a program had
        /// OutlookAI's files open: <c>OwnCopy</c> in Installer.iss. The next update is made from it instead of from a new
        /// download of 48 MB.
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
        /// Waits for this user's Outlook to close and runs <paramref name="installer"/>, unless OutlookAI is no longer
        /// installed, an Outlook is open again, whose own updater then takes the update up, or setup or the uninstaller is at
        /// work. The file goes in every case.
        /// </summary>
        /// <param name="outlook">The name of Outlook's process, and the two after it: other ones in a test.</param>
        public static string Script(string installer, string outlook = "outlook", string addInKey = AddInKey, string setupMutex = InstallerRunning.MutexName)
        {
            string file = Quoted(installer);
            return string.Join("\n",
                "$session = (Get-Process -Id $PID).SessionId",
                "$outlook = { Get-Process -Name " + Quoted(outlook) + " -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session } }",
                "& $outlook | Wait-Process",
                "Start-Sleep -Seconds " + GraceSeconds.ToString(CultureInfo.InvariantCulture),
                "$setup = $null",
                "try { [void][System.Threading.Mutex]::TryOpenExisting(" + Quoted(setupMutex) + ", [ref]$setup) } catch { }",
                "if ((Test-Path " + Quoted(addInKey) + ") -and -not (& $outlook) -and -not $setup) {",
                "    Start-Process " + file + " -ArgumentList " + Quoted(Arguments) + " -Wait",
                "}",
                "Remove-Item -LiteralPath " + file + " -ErrorAction SilentlyContinue");
        }

        /// <summary>
        /// A text between PowerShell's single quotes, where two of them stand for one. PowerShell takes the four typographic
        /// ones for the same character.
        /// </summary>
        private static string Quoted(string text)
        {
            return "'" + Regex.Replace(text, "['\u2018-\u201B]", "$0$0") + "'";
        }
    }
}
