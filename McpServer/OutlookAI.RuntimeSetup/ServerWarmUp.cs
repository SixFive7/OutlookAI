// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using OutlookAI.Core.AddIn;

namespace OutlookAI.RuntimeSetup
{
    /// <summary>
    /// SETUP STARTS THE MAIL SERVER ONCE, beside the registration, so that an AI app's first start of it is a quick one.
    /// Windows' virus scanner reads a program file it has not seen before while the program that loads it waits, and the
    /// server loads its files one after the other: 6 to 12 s for the first start after an update, 16 to 33 s with every
    /// processor busy twice over, and about 1 s for the next, measured on a test machine on 2026-12-29. Claude Code gives a
    /// server 30 s, and a chat whose server came too late has no mail tools until the person starts another one.
    /// <para>
    /// The server gets <see cref="AddInServerContract.WarmUpSwitch"/>, with which it loads its files and ends by itself: it
    /// answers nobody and does none of the work of an ordinary start, because setup may run for another Windows account than
    /// the one that chats. A setup or an uninstall that comes meanwhile ends it as it ends every mail server
    /// (<c>StopRunningMcpServers</c> in <c>Installer.iss</c>).
    /// </para>
    /// </summary>
    public sealed class ServerWarmUp : IDisposable
    {
        /// <summary>
        /// How long setup waits for it once the registration is done. Half of what Claude Code gives a server: a person who
        /// waited this long is better served by setup going on, while the server goes on by itself and ends.
        /// </summary>
        public static readonly TimeSpan WaitAfterTheRest = TimeSpan.FromSeconds(15);

        /// <summary>What every line in setup's log starts with.</summary>
        private const string What = "The mail server's first start, made by setup: ";

        private readonly Stopwatch _clock = Stopwatch.StartNew();
        private readonly Process? _process;
        private readonly string? _notStarted;

        private ServerWarmUp(Process? process, string? notStarted)
        {
            _process = process;
            _notStarted = notStarted;
        }

        /// <summary>Starts it, hidden, and does not wait. Never throws.</summary>
        /// <param name="server">The installed server's executable, by its full path.</param>
        public static ServerWarmUp Start(string server)
        {
            if (!RegisterAiTool.IsProgram(server, Path.GetFileName(McpClientRegistrar.InstalledServerRelativePath)) || !File.Exists(server))
                return new ServerWarmUp(null, "the program is not there.");

            var start = new ProcessStartInfo(server, AddInServerContract.WarmUpSwitch)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = Path.GetDirectoryName(server) ?? "",
            };
            try
            {
                return new ServerWarmUp(Process.Start(start), null);
            }
            catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return new ServerWarmUp(null, ex.Message);
            }
        }

        /// <summary>Waits for it, at most this long, and says for setup's log what came of it.</summary>
        public string Outcome(TimeSpan wait)
        {
            if (_process == null)
                return What + "not made: " + (_notStarted ?? "Windows started nothing.");

            bool ended = _process.WaitForExit((int)wait.TotalMilliseconds);
            string after = _clock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s";
            if (!ended)
                return What + "not done after " + after + ". Setup goes on, and it ends by itself.";
            return _process.ExitCode == 0
                ? What + "done in " + after + "."
                : What + "failed after " + after + ", with code " + _process.ExitCode.ToString(CultureInfo.InvariantCulture) + ".";
        }

        public void Dispose()
        {
            _process?.Dispose();
        }
    }
}
