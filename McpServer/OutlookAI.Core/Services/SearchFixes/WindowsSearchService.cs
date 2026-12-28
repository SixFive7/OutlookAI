using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>What came of asking Windows to restart its search service.</summary>
    internal enum ServiceRestart
    {
        /// <summary>It stopped, and it runs again.</summary>
        Restarted = 0,

        /// <summary>The prompt for administrator rights was refused, or closed by itself: nothing was started.</summary>
        PromptRefused = 1,

        /// <summary>Windows did not start the program: nothing was changed.</summary>
        NotStarted = 2,

        /// <summary>The service is disabled: nothing was changed.</summary>
        Disabled = 3,

        /// <summary>It was asked to stop and did not in time.</summary>
        DidNotStop = 4,

        /// <summary>It stopped and did not run again in time.</summary>
        DidNotStart = 5,

        /// <summary>The program failed, or is still at it: what it did is not known.</summary>
        Unknown = 6,
    }

    /// <summary>The Windows Search service, as the restart needs it. A test replaces it, so that no test asks for administrator rights.</summary>
    internal interface IWindowsSearchService
    {
        /// <summary>Whether somebody has disabled it; null when Windows does not say.</summary>
        bool? IsDisabled();

        /// <summary>
        /// Restarts it: Windows asks the person at the PC for administrator rights, and this returns when that is answered and
        /// the service was stopped and started. <paramref name="detail"/> is Windows' own word on what went wrong.
        /// </summary>
        ServiceRestart Restart(out string? detail);
    }

    /// <summary>
    /// The service of this PC. The program it starts gets nothing from anybody: a constant command for the Windows PowerShell of
    /// System32, which the prompt shows to whoever says yes to it.
    /// </summary>
    internal sealed class WindowsSearchService : IWindowsSearchService
    {
        /// <summary>How long the program may take: the two limits in <see cref="Script"/>, what Windows adds to them, and as long again.</summary>
        private const int FinishesWithinMs = 420_000;

        /// <summary>ERROR_CANCELLED: what ShellExecuteEx answers when the prompt is refused, or closes because nobody answers it.</summary>
        private const int ErrorCancelled = 1223;

        /// <summary>
        /// Stops the service and starts it again, with an exit code for each way that can go. Only calls into .NET: a cmdlet is
        /// looked up in module folders the user can write to, and this runs with administrator rights. A service that hangs does
        /// not answer the request to stop, so both the request and the wait lead to the same code. Whether it runs at the end is
        /// what counts and not whether this started it: a program that asks Windows Search something starts it as well. Windows
        /// stops the services that depend on it first, and those that ran are started again.
        /// </summary>
        private const string Script =
            "try{"
            + "[void][Reflection.Assembly]::Load('System.ServiceProcess, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a');"
            + "$s=[System.ServiceProcess.ServiceController]::new('WSearch');"
            + "if($s.StartType -eq 'Disabled'){exit 12};"
            + "$others=@(foreach($d in $s.DependentServices){if($d.Status -ne 'Stopped'){$d}});"
            + "try{if($s.Status -ne 'Stopped' -and $s.Status -ne 'StopPending'){$s.Stop()};$s.WaitForStatus('Stopped','00:02:00')}catch{exit 10};"
            + "try{$s.Start()}catch{};"
            + "try{$s.WaitForStatus('Running','00:01:00')}catch{exit 11};"
            + "foreach($d in $others){try{$d.Start()}catch{}};"
            + "exit 0"
            + "}catch{exit 1}";

        public bool? IsDisabled()
        {
            int? start = HealthReporting.TryReadWSearchStartValue();
            return start == null ? (bool?)null : start == 4;
        }

        public ServiceRestart Restart(out string? detail)
        {
            detail = null;
            int? before = ProcessId();
            int? exitCode;
            try
            {
                using (Process? process = Process.Start(StartInfo()))
                {
                    if (process == null)
                    {
                        detail = "no program was started";
                        return ServiceRestart.NotStarted;
                    }

                    exitCode = process.WaitForExit(FinishesWithinMs) ? process.ExitCode : (int?)null;
                }
            }
            catch (Win32Exception ex)
            {
                detail = ex.Message;
                return ex.NativeErrorCode == ErrorCancelled ? ServiceRestart.PromptRefused : ServiceRestart.NotStarted;
            }

            ServiceRestart outcome = OutcomeOf(exitCode);
            detail = outcome != ServiceRestart.Unknown ? null : exitCode == null ? "it is still at work" : "it ended with code " + exitCode;

            // A service that was stopped and started between two looks of the program: another process is the proof.
            int? after = ProcessId();
            return (outcome == ServiceRestart.DidNotStop || outcome == ServiceRestart.Unknown) && before != null && after != null && before != after
                ? ServiceRestart.Restarted
                : outcome;
        }

        /// <summary>
        /// The program with its constant arguments: from System32 and started there, asking for administrator rights and with its
        /// window hidden from the start. It is the same for somebody who has those rights already: then Windows does not ask.
        /// </summary>
        internal static ProcessStartInfo StartInfo()
        {
            return new ProcessStartInfo
            {
                FileName = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                Arguments = "-NoLogo -NoProfile -NonInteractive -Command \"" + Script + "\"",
                WorkingDirectory = Environment.SystemDirectory,
                UseShellExecute = true,
                Verb = "runas",
                WindowStyle = ProcessWindowStyle.Hidden,
            };
        }

        /// <summary>What an exit code of <see cref="Script"/> says; null for a program that has not ended. Pure.</summary>
        internal static ServiceRestart OutcomeOf(int? exitCode)
        {
            return exitCode switch
            {
                0 => ServiceRestart.Restarted,
                10 => ServiceRestart.DidNotStop,
                11 => ServiceRestart.DidNotStart,
                12 => ServiceRestart.Disabled,
                _ => ServiceRestart.Unknown,
            };
        }

        /// <summary>The indexer's process; null when there is none or Windows does not say.</summary>
        private static int? ProcessId()
        {
            Process[] processes;
            try
            {
                processes = Process.GetProcessesByName("SearchIndexer");
            }
            catch (InvalidOperationException)
            {
                return null;
            }

            try
            {
                return processes.Length == 1 ? processes[0].Id : (int?)null;
            }
            finally
            {
                foreach (Process process in processes)
                {
                    process.Dispose();
                }
            }
        }
    }
}
