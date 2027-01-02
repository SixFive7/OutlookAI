// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

using OutlookAI.Core.SearchCheck;
using OutlookAI.Testbed.SearchScope;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>What came of asking Windows to restart its search service.</summary>
    internal enum ServiceRestart
    {
        /// <summary>Another process of it runs than before.</summary>
        Restarted = 0,

        /// <summary>The prompt for administrator rights was refused, or closed by itself: nothing was started.</summary>
        PromptRefused = 1,

        /// <summary>Windows did not start the program: nothing was changed.</summary>
        NotStarted = 2,

        /// <summary>The same process runs as before.</summary>
        DidNotStop = 3,

        /// <summary>It does not run now.</summary>
        DidNotStart = 4,
    }

    /// <summary>How a restart ended.</summary>
    internal sealed class ServiceRestartResult
    {
        internal ServiceRestartResult(ServiceRestart came, string? detail = null, IReadOnlyList<string>? stillStopped = null)
        {
            Came = came;
            Detail = detail;
            StillStopped = stillStopped ?? Array.Empty<string>();
        }

        internal ServiceRestart Came { get; }

        /// <summary>Windows' own word on why it did not start.</summary>
        internal string? Detail { get; }

        /// <summary>The services that depend on it, ran before and are not seen to run again.</summary>
        internal IReadOnlyList<string> StillStopped { get; }
    }

    /// <summary>The Windows Search service, as the restart needs it. A test replaces it, so that no test asks for administrator rights.</summary>
    internal interface IWindowsSearchService
    {
        /// <summary>
        /// Starts a service that does not run, by asking Windows Search something, which took a second when it was
        /// measured and needs no administrator rights. Gives whether it runs then.
        /// </summary>
        bool StartByAsking();

        /// <summary>
        /// Stops it and starts it again, or without <paramref name="stopFirst"/> only starts it. Windows can ask the person at the PC for
        /// administrator rights, and this returns when that is answered and it was done.
        /// </summary>
        ServiceRestartResult Restart(bool stopFirst);
    }

    /// <summary>
    /// The service of this PC. What runs with administrator rights is Windows' own and nothing else: the command processor,
    /// net.exe and taskkill.exe, all from System32, native programs that load nothing a user can put in their way. A .NET program, Windows
    /// PowerShell among them, takes over the user's environment, and a profiler named there would run with those rights.
    /// </summary>
    internal sealed class WindowsSearchService : IWindowsSearchService
    {
        private const string ServiceName = "WSearch";

        /// <summary>
        /// How long the program may take. net.exe gives a service up by itself when it does not move, so this only ends the wait for
        /// one that never does; what became of the service is read from the service either way.
        /// </summary>
        private const int FinishesWithinMs = 300_000;

        /// <summary>How long after the program a new process is waited for: a service that net.exe gave up on can still be stopping.</summary>
        private const int RunsAgainWithinMs = 30_000;

        /// <summary>
        /// How long a service that does not run gets to start once it was asked something. The start itself was measured
        /// at a second.
        /// </summary>
        private const int StartsWithinMs = 10_000;

        /// <summary>
        /// ERROR_CANCELLED: what ShellExecuteEx answers when the prompt is refused, or closes because nobody answers
        /// it, after two minutes.
        /// </summary>
        private const int ErrorCancelled = 1223;

        public bool StartByAsking() => WaitForAnotherThan(null, StartsWithinMs) != null;

        public ServiceRestartResult Restart(bool stopFirst)
        {
            int? before = stopFirst ? HealthReporting.TryProcessId(LiveWindowsSearch.IndexerProcessName) : null;
            IReadOnlyList<string> dependants;
            try
            {
                dependants = RunningDependants();
            }
            catch (Win32Exception ex)
            {
                return new ServiceRestartResult(ServiceRestart.NotStarted, "the services that depend on it could not be listed: " + ex.Message);
            }

            try
            {
                using (Process? process = Process.Start(StartInfo(dependants, before, stopFirst)))
                {
                    if (process == null)
                    {
                        return new ServiceRestartResult(ServiceRestart.NotStarted, "no program was started");
                    }

                    _ = process.WaitForExit(FinishesWithinMs);
                }
            }
            catch (Win32Exception ex)
            {
                return new ServiceRestartResult(ex.NativeErrorCode == ErrorCancelled ? ServiceRestart.PromptRefused : ServiceRestart.NotStarted, ex.Message);
            }

            int? after = WaitForAnotherThan(before, RunsAgainWithinMs);
            return new ServiceRestartResult(
                after == null ? ServiceRestart.DidNotStart : after == before ? ServiceRestart.DidNotStop : ServiceRestart.Restarted, null, NotAmongTheRunning(dependants));
        }

        /// <summary>
        /// The program and what it does: stop the service with those that depend on it, end its program where it still
        /// runs, start the service, and start those that ran - each step whatever became of the one before, so that no
        /// way it can go leaves out a start. While a program that reads mail for it stands still, the service does not
        /// stop, and net.exe gave it up within 102 s when it was measured. A shutdown of the PC ends it the same way. It
        /// is ended by its process, <paramref name="indexer"/>, and not by what net.exe said of the stop: so a new one
        /// is never ended. First with the programs it started, and then alone, because taskkill leaves a program
        /// running when one it started cannot be ended. /d keeps the user's own AutoRun command out. The window is
        /// hidden from the start. It is the same for somebody who has administrator rights already: then Windows does
        /// not ask. Without <paramref name="stopFirst"/> nothing is stopped or ended, so a service that started by itself meanwhile runs on.
        /// </summary>
        internal static ProcessStartInfo StartInfo(IReadOnlyList<string> dependants, int? indexer, bool stopFirst)
        {
            string net = Quoted("net.exe");
            string end = Quoted("taskkill.exe") + "/f /fi \"PID eq " + indexer?.ToString(CultureInfo.InvariantCulture) + "\" /im " + LiveWindowsSearch.IndexerProcessName + ".exe";
            IEnumerable<string> steps = (stopFirst ? new[] { net + "stop " + ServiceName + " /y" } : Array.Empty<string>())
                .Concat(indexer == null ? Array.Empty<string>() : new[] { end + " /t", end })
                .Concat(new[] { net + "start " + ServiceName })
                .Concat(dependants.Where(IsPlainName).Select(name => net + "start \"" + name + "\""));
            return new ProcessStartInfo
            {
                FileName = Path.Combine(Environment.SystemDirectory, "cmd.exe"),
                Arguments = "/d /s /c \"" + string.Join(" & ", steps) + "\"",
                WorkingDirectory = Environment.SystemDirectory,
                UseShellExecute = true,
                Verb = "runas",
                WindowStyle = ProcessWindowStyle.Hidden,
            };
        }

        private static string Quoted(string program) => "\"" + Path.Combine(Environment.SystemDirectory, program) + "\" ";

        /// <summary>
        /// Whether a service's name goes into the command. Only an administrator gives a service its name; all the same nothing goes
        /// in that the command processor could read as anything else. One that is left out is named as still stopped.
        /// </summary>
        private static bool IsPlainName(string name) => name.All(c => c < 128 && (char.IsLetterOrDigit(c) || c == '_' || c == '-' || c == '.' || c == ' '));

        /// <summary>
        /// Waits for an indexer that is another process than <paramref name="before"/>, and gives the one that runs at the end. While
        /// there is none, Windows Search is asked something, once, which starts it.
        /// </summary>
        private static int? WaitForAnotherThan(int? before, int withinMs)
        {
            Stopwatch waited = Stopwatch.StartNew();
            Task? asked = null;
            while (true)
            {
                int? now = HealthReporting.TryProcessId(LiveWindowsSearch.IndexerProcessName);
                if ((now != null && now != before) || waited.ElapsedMilliseconds > withinMs)
                {
                    return now;
                }

                if (now == null)
                {
                    asked ??= Task.Run(AskSomething);
                }

                Thread.Sleep(250);
            }
        }

        private static void AskSomething()
        {
            try
            {
                _ = CrawlScope.ReadCounters();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // Whether it runs is what counts, and that is looked at.
                Debug.WriteLine("WindowsSearchService.AskSomething: " + ex.Message);
            }
        }

        private static IReadOnlyList<string> NotAmongTheRunning(IReadOnlyList<string> dependants)
        {
            if (dependants.Count == 0)
            {
                return dependants;
            }

            try
            {
                return dependants.Except(RunningDependants(), StringComparer.OrdinalIgnoreCase).ToList();
            }
            catch (Win32Exception)
            {
                return dependants;
            }
        }

        /// <summary>
        /// The services that depend on it and run now, in the order they are started in. Every user may ask that; when Windows does not
        /// say it, a restart could stop one without a word about it, so this throws.
        /// </summary>
        private static IReadOnlyList<string> RunningDependants()
        {
            IntPtr manager = NativeMethods.OpenSCManager(null, null, NativeMethods.ScManagerConnect);
            IntPtr service = IntPtr.Zero;
            IntPtr buffer = IntPtr.Zero;
            try
            {
                service = manager == IntPtr.Zero ? IntPtr.Zero : NativeMethods.OpenService(manager, ServiceName, NativeMethods.ServiceEnumerateDependents);
                if (service == IntPtr.Zero)
                {
                    throw new Win32Exception();
                }

                int size = 0;
                int count;
                while (!NativeMethods.EnumDependentServices(service, NativeMethods.ServiceActive, buffer, size, out int needed, out count))
                {
                    int error = Marshal.GetLastWin32Error();
                    if (error != NativeMethods.ErrorMoreData || needed <= size)
                    {
                        throw new Win32Exception(error);
                    }

                    Marshal.FreeHGlobal(buffer);
                    buffer = Marshal.AllocHGlobal(needed);
                    size = needed;
                }

                // Windows gives the one that is stopped first at the front.
                int each = Marshal.SizeOf<NativeMethods.EnumServiceStatus>();
                IntPtr list = buffer;
                return Enumerable.Range(0, count)
                    .Select(i => Marshal.PtrToStringUni(Marshal.PtrToStructure<NativeMethods.EnumServiceStatus>(IntPtr.Add(list, i * each)).ServiceName))
                    .OfType<string>()
                    .Reverse()
                    .ToList();
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
                if (service != IntPtr.Zero)
                {
                    _ = NativeMethods.CloseServiceHandle(service);
                }

                if (manager != IntPtr.Zero)
                {
                    _ = NativeMethods.CloseServiceHandle(manager);
                }
            }
        }

        private static class NativeMethods
        {
            internal const uint ScManagerConnect = 0x0001;
            internal const uint ServiceEnumerateDependents = 0x0008;
            internal const uint ServiceActive = 0x0001;
            internal const int ErrorMoreData = 234;

            [DllImport("advapi32.dll", EntryPoint = "OpenSCManagerW", CharSet = CharSet.Unicode, SetLastError = true)]
            internal static extern IntPtr OpenSCManager(string? machineName, string? databaseName, uint desiredAccess);

            [DllImport("advapi32.dll", EntryPoint = "OpenServiceW", CharSet = CharSet.Unicode, SetLastError = true)]
            internal static extern IntPtr OpenService(IntPtr manager, string serviceName, uint desiredAccess);

            [DllImport("advapi32.dll", EntryPoint = "EnumDependentServicesW", CharSet = CharSet.Unicode, SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool EnumDependentServices(
                IntPtr service, uint serviceState, IntPtr services, int bufferSize, out int bytesNeeded, out int servicesReturned);

            [DllImport("advapi32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool CloseServiceHandle(IntPtr handle);

            /// <summary>ENUM_SERVICE_STATUS with its SERVICE_STATUS, of which only the name is read.</summary>
            [StructLayout(LayoutKind.Sequential)]
            internal struct EnumServiceStatus
            {
                internal IntPtr ServiceName;
                internal IntPtr DisplayName;
                internal int ServiceType;
                internal int CurrentState;
                internal int ControlsAccepted;
                internal int Win32ExitCode;
                internal int ServiceSpecificExitCode;
                internal int CheckPoint;
                internal int WaitHint;
            }
        }
    }
}
