// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;

using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

// These are the add-in's own constants, not copies of them.
using Contract = global::OutlookAI.Core.AddIn.AddInServerContract;
using AddInServerContract = global::OutlookAI.Core.AddIn.AddInServerContract;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What outlook_health reads and how it says it. Everything that reads the machine catches its own errors, because
    /// outlook_health always has to answer.
    /// </summary>
    public static class HealthReporting
    {
        public const string TuningKeyPath = Contract.TuningKeyPath;

        public const string DisableServerAssistedSearchValueName =
            Contract.DisableServerAssistedSearchValueName;

        /// <summary>
        /// The keys Outlook takes DisableServerAssistedSearch from. OutlookAI Settings writes the user's own; a policy
        /// goes before it, and without it a PC whose organization turned local search off would be reported as tuned.
        /// </summary>
        public static readonly OfficeSettingKeys OutlookSearchKeys = OfficeSettingKeys.OutlookSearch();

        /// <summary>Outlook's own search box asks the index of this PC, the one the search tool asks.</summary>
        public const string UiSearchBackendLocal = "local";

        /// <summary>
        /// Outlook's own search box asks the Exchange server, which limits and orders its results in another way.
        /// </summary>
        public const string UiSearchBackendServerAssisted = "server-assisted";

        private const string WSearchServiceKeyPath = @"SYSTEM\CurrentControlSet\Services\WSearch";
        private const string OutlookAppPathKeyPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE";

        /// <summary>The name of a Windows service's Start value.</summary>
        public static string DescribeServiceStartMode(int? startValue)
        {
            switch (startValue)
            {
                case 2:
                    return "automatic";
                case 3:
                    return "manual";
                case 4:
                    return "disabled";
                case null:
                    return "unknown";
                default:
                    return "other(" + startValue.Value.ToString(CultureInfo.InvariantCulture) + ")";
            }
        }

        /// <summary>
        /// The tuning summary, from a function that reads one value. Without an Initialized value the add-in never set
        /// anything on this PC.
        /// </summary>
        public static TuningHealthView ReadTuningState(Func<string, object?> readValue)
        {
            if (readValue == null)
            {
                throw new ArgumentNullException(nameof(readValue));
            }

            if (AsBool(readValue(Contract.TuningInitializedValueName)) != true)
            {
                return new TuningHealthView { Managed = false };
            }

            string? conflicts = readValue(Contract.TuningPolicyConflictsValueName) as string;
            string? needsAdministrator = readValue(Contract.TuningNeedsAdministratorValueName) as string;
            return new TuningHealthView
            {
                Managed = true,
                Enabled = AsBool(readValue(Contract.TuningEnabledValueName)),
                SearchEnabled = AsBool(readValue(Contract.TuningSearchEnabledValueName)),
                CachingEnabled = AsBool(readValue(Contract.TuningCachingEnabledValueName)),
                OstEnabled = AsBool(readValue(Contract.TuningOstEnabledValueName)),
                RestartNeeded = AsBool(readValue(Contract.TuningRestartNeededValueName)),
                PolicyConflicts = string.IsNullOrWhiteSpace(conflicts) ? null : conflicts,
                NeedsAdministrator = string.IsNullOrWhiteSpace(needsAdministrator) ? null : needsAdministrator,
                LastReconcileUtc = readValue(Contract.TuningLastReconcileUtcValueName) as string,
            };
        }

        /// <summary>
        /// The tuning summary from the registry. Which search Outlook's search box uses is in it also when the add-in
        /// never set anything here.
        /// </summary>
        public static TuningHealthView ReadTuningStateFromRegistry()
        {
            TuningHealthView view;
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(TuningKeyPath, writable: false))
                {
                    view = key == null
                        ? new TuningHealthView { Managed = false }
                        : ReadTuningState(name => key.GetValue(name));
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                view = new TuningHealthView { Managed = false };
            }

            view.UiSearchBackend = ReadUiSearchBackendFromRegistry();
            return view;
        }

        /// <summary>
        /// Which search Outlook's own search box uses: <see cref="UiSearchBackendLocal"/> while
        /// DisableServerAssistedSearch is in force, and <see cref="UiSearchBackendServerAssisted"/> when it is absent
        /// or 0, which is Outlook's default. <paramref name="readDword"/> reads a number by key and value name.
        /// </summary>
        public static string ReadUiSearchBackend(Func<string, string, int?> readDword)
        {
            return (OutlookSearchKeys.Effective(readDword, Contract.DisableServerAssistedSearchValueName) ?? 0) != 0
                ? UiSearchBackendLocal
                : UiSearchBackendServerAssisted;
        }

        /// <summary>The same from the live registry. Never throws.</summary>
        public static string ReadUiSearchBackendFromRegistry() => ReadUiSearchBackend(TryReadCurrentUserDword);

        /// <summary>A DWORD under HKCU; null when it is absent, of another type or cannot be read.</summary>
        private static int? TryReadCurrentUserDword(string keyPath, string valueName)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: false))
                {
                    return key?.GetValue(valueName) as int?;
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }

        /// <summary>The Start value of the Windows Search service; null when it is absent or cannot be read.</summary>
        public static int? TryReadWSearchStartValue()
        {
            try
            {
                using (RegistryKey? key = Registry.LocalMachine.OpenSubKey(WSearchServiceKeyPath, writable: false))
                {
                    return key?.GetValue("Start") as int?;
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }

        /// <summary>Whether a process with this name (without .exe) runs; null when Windows did not say.</summary>
        public static bool? TryIsProcessRunning(string processName) => TryProcessIds(processName) is int[] ids ? ids.Length > 0 : (bool?)null;

        /// <summary>
        /// The process with this name (without .exe); null when there is none or more than one, or Windows did not say.
        /// </summary>
        public static int? TryProcessId(string processName) => TryProcessIds(processName) is int[] ids && ids.Length == 1 ? ids[0] : (int?)null;

        /// <summary>
        /// The ids of the processes with this name (without .exe), in every session; null when Windows did not say.
        /// </summary>
        internal static int[]? TryProcessIds(string processName)
        {
            try
            {
                Process[] processes = Process.GetProcessesByName(processName);
                try
                {
                    return processes.Select(p => p.Id).ToArray();
                }
                finally
                {
                    foreach (Process process in processes)
                    {
                        process.Dispose();
                    }
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }

        /// <summary>
        /// Whether the running Outlook has no main window and is in the tray only, as when OutlookAI started it. Null
        /// when Outlook does not run or Windows did not say.
        /// </summary>
        public static bool? TryGetOutlookHeadless()
        {
            try
            {
                Process[] processes = OutlookProcesses.InThisSession();
                try
                {
                    if (processes.Length == 0)
                    {
                        return null;
                    }

                    return processes[0].MainWindowHandle == IntPtr.Zero;
                }
                finally
                {
                    foreach (Process process in processes)
                    {
                        process.Dispose();
                    }
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }

        /// <summary>
        /// outlook_health's sessions block: the sessions whose process <paramref name="isRunning"/> still finds and
        /// that are attached to <paramref name="runningOutlook"/>. Null when Outlook does not run.
        /// <paramref name="comHostPid"/> marks this server's own session, and <paramref name="startedNote"/> tells who
        /// started Outlook (<see cref="OutlookStartRecord.StarterOf"/>, as in the start block).
        /// <paramref name="problem"/> is set when a hidden window holds Outlook open and no session is left to close
        /// it.
        /// </summary>
        public static OutlookSessionsHealthView? DescribeOutlookSessions(
            SessionRegistryState? state,
            ProcessStamp? runningOutlook,
            bool outlookShowsAWindow,
            Func<ProcessStamp, bool> isRunning,
            int? comHostPid,
            OutlookProcessNote? startedNote,
            out string? problem)
        {
            problem = null;
            if (isRunning == null)
            {
                throw new ArgumentNullException(nameof(isRunning));
            }

            if (runningOutlook == null)
            {
                return null;
            }

            ProcessStamp outlook = runningOutlook.Value;
            RegisteredOutlook? record = state?.Find(outlook);
            OutlookProcessNote? starter = OutlookStartRecord.StarterOf(
                startedNote, outlook.Pid, new DateTime(outlook.StartedUtcTicks, DateTimeKind.Utc));
            List<OutlookSessionHealthRow> attached = new List<OutlookSessionHealthRow>();
            if (state != null)
            {
                foreach (RegisteredSession session in state.Sessions)
                {
                    if (session.Outlook != outlook || !isRunning(session.Process))
                    {
                        continue;
                    }

                    attached.Add(new OutlookSessionHealthRow
                    {
                        Pid = session.Process.Pid,
                        SinceUtc = new DateTime(Math.Max(0, session.SinceUtcTicks), DateTimeKind.Utc),
                        StartedOutlook = starter != null && starter.HostProcessId == session.Process.Pid,
                        ThisServer = comHostPid.HasValue && session.Process.Pid == comHostPid.Value,
                    });
                }
            }

            attached.Sort((a, b) => a.SinceUtc.CompareTo(b.SinceUtc));
            OutlookSessionsHealthView view = new OutlookSessionsHealthView
            {
                Attached = attached,
                StartedByOutlookAI = starter != null ? true : (bool?)null,
                PromotedUtc = record == null || record.PromotedUtcTicks == 0 ? (DateTime?)null : new DateTime(record.PromotedUtcTicks, DateTimeKind.Utc),
                NextDraftPromotes = record == null ? (bool?)null : record.DirectRefused,
                WhatEndsOutlook = SessionRegistryRules.DescribeWhatEndsOutlook(true, outlookShowsAWindow, record, attached.Count),
            };

            if (record != null && record.PinWindow != 0)
            {
                view.PinWindow = "0x" + record.PinWindow.ToString("X", CultureInfo.InvariantCulture);
                view.PinSinceUtc = record.PinSinceUtcTicks == 0 ? (DateTime?)null : new DateTime(record.PinSinceUtcTicks, DateTimeKind.Utc);
                string? maker = record.PinMadeBy;
                int makerPid = 0;
                if (maker != null)
                {
                    int dot = maker.IndexOf('.');
                    _ = int.TryParse(dot > 0 ? maker.Substring(0, dot) : maker, NumberStyles.None, CultureInfo.InvariantCulture, out makerPid);
                }

                view.PinMadeByPid = makerPid > 0 ? makerPid : (int?)null;
                view.PinMakerAttached = maker != null && state!.Sessions.Any(s => s.Key == maker && s.Outlook == outlook && isRunning(s.Process));
                if (attached.Count == 0 && !outlookShowsAWindow)
                {
                    problem = "Outlook is held open by a hidden OutlookAI window that no OutlookAI session is attached to any more "
                        + "(its session ended without closing it). The next OutlookAI session to start takes it over and closes it "
                        + "when it ends; File > Exit in Outlook ends Outlook now.";
                }
            }

            return view;
        }

        /// <summary>The running Outlook; null when none runs or its start time cannot be read.</summary>
        public static ProcessStamp? TryGetRunningOutlook()
        {
            try
            {
                Process[] processes = OutlookProcesses.InThisSession();
                try
                {
                    return processes.Length == 0 ? null : ProcessStamp.Of(processes[0]);
                }
                finally
                {
                    foreach (Process process in processes)
                    {
                        process.Dispose();
                    }
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }

        /// <summary>True for a DWORD other than zero, false for zero, null for anything else.</summary>
        private static bool? AsBool(object? value)
        {
            if (value is int number)
            {
                return number != 0;
            }

            return null;
        }

        /// <summary>
        /// The version of the installed classic Outlook, from its program file, so that it works while Outlook is
        /// closed. Null when it is not installed or cannot be read.
        /// </summary>
        public static string? TryGetOutlookVersion()
        {
            try
            {
                string? exePath;
                using (RegistryKey? key = Registry.LocalMachine.OpenSubKey(OutlookAppPathKeyPath, writable: false))
                {
                    exePath = key?.GetValue(null) as string;
                }

                if (string.IsNullOrWhiteSpace(exePath))
                {
                    return null;
                }

                exePath = exePath!.Trim('"');
                if (!File.Exists(exePath))
                {
                    return null;
                }

                return FileVersionInfo.GetVersionInfo(exePath).FileVersion;
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }

        /// <summary>
        /// The <c>problems</c> line for an Outlook older than OutlookAI supports; null for one it supports, and when
        /// the version could not be read. Outlook 2013 keeps its accounts, signatures and settings where OutlookAI does
        /// not look, so answers about them would be empty without a word.
        /// </summary>
        public static string? UnsupportedOutlook(string? version)
        {
            return Version.TryParse(version, out Version? read) && read < new Version(OfficeSettingKeys.OfficeVersion)
                ? "OutlookAI does not support this Outlook, version " + version + ": Outlook 2016 (16.0) is the oldest it supports. What "
                    + "OutlookAI says about accounts, signatures and Outlook's settings can be empty or wrong."
                : null;
        }

        // ===== The registration in the AI apps =====

        /// <summary>
        /// The registration.registerAi block: the apps a person switched off in OutlookAI Settings, what every app that
        /// RegisterAI knows holds under OutlookAI's name, and each app's last check.
        /// <para>
        /// It never waits for RegisterAI, which starts programs of the apps: outlook_health has to answer within
        /// seconds. What the apps hold comes from <see cref="McpClientStatusCache"/>, which every process of the user
        /// shares. When that is older than <see cref="McpClientStatusCache.MaxAge"/> or there is none, a reading starts
        /// in the background, the block says so, and the next call has it. The install folder is the one setup
        /// recorded, or else the one this server runs from.
        /// </para>
        /// </summary>
        public static RegisterAiHealthView ReadRegisterAi(string? runningFrom)
        {
            string? installDir = McpClientRegistrar.InstalledDirectory() ?? InstallDirOf(runningFrom);
            McpClientStatusSnapshot? snapshot = installDir == null ? null : StatusCacheFor(installDir).Current();
            return ReadRegisterAi(
                installDir,
                installDir == null ? null : RegisterAiTool.PathUnder(installDir),
                snapshot,
                McpClientSettingsStore.Read(),
                McpClientRecord.ReadAll(),
                McpClientRecord.ReadProblem());
        }

        /// <summary>
        /// What outlook_health says while the .NET runtime that the installed mail server needs is not on this PC, or
        /// null. The server that answers can be another one than the installed one, or run on a .NET of its own.
        /// </summary>
        /// <param name="installDir">The install folder setup recorded, or null.</param>
        public static string? MissingRuntime(string? installDir, Func<bool> runtimeAvailable)
        {
            return installDir == null || !File.Exists(McpClientRegistrar.ServerPathUnder(installDir)) || runtimeAvailable()
                ? null
                : ServerDotnetRuntime.MissingText();
        }

        private static readonly object StatusCacheGate = new object();
        private static string? _statusCacheDir;
        private static McpClientStatusCache? _statusCache;

        /// <summary>This process's cache for an install folder: one, so that one reading is taken at a time.</summary>
        private static McpClientStatusCache StatusCacheFor(string installDir)
        {
            lock (StatusCacheGate)
            {
                if (_statusCache == null || !string.Equals(_statusCacheDir, installDir, StringComparison.OrdinalIgnoreCase))
                {
                    _statusCache = McpClientStatusCache.ForInstall(installDir);
                    _statusCacheDir = installDir;
                }

                return _statusCache;
            }
        }

        /// <summary>The block, from what was read.</summary>
        public static RegisterAiHealthView ReadRegisterAi(
            string? installDir,
            string? registerAiPath,
            McpClientStatusSnapshot? snapshot,
            McpClientSettings settings,
            IReadOnlyList<McpClientPassReport> lastPasses,
            McpClientPassReport? lastProblem)
        {
            var view = new RegisterAiHealthView
            {
                InstallDir = installDir,
                SwitchedOff = settings.SwitchedOff.Count > 0 ? settings.SwitchedOff : null,
                ToolApproval = settings.ToolApprovalWord,
                LastPasses = lastPasses.Count > 0 ? lastPasses.Select(PassView).ToList() : null,
                LastProblem = lastProblem == null ? null : PassView(lastProblem),
            };

            if (installDir == null || snapshot == null)
            {
                view.Problem = "no installed OutlookAI was found (setup records its folder as InstallDir under HKCU\\"
                    + Contract.AppKeyPath + "), so RegisterAI was not asked";
                return view;
            }

            view.Path = registerAiPath;
            view.ReadUtc = snapshot.ReadUtc.HasValue ? DateTime.SpecifyKind(snapshot.ReadUtc.Value, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture) : null;
            view.Refreshing = snapshot.Refreshing ? true : (bool?)null;
            McpClientStatusReading? reading = snapshot.Fresh ? snapshot.Reading : null;
            if (reading == null)
            {
                view.Problem = (snapshot.ReadUtc.HasValue
                        ? "the last reading of what each app holds is older than " + McpClientStatusCache.MaxAge.TotalMinutes.ToString("F0", CultureInfo.InvariantCulture) + " minutes"
                        : "what each app holds has not been read yet")
                    + (snapshot.Refreshing
                        ? "; a reading is being taken in the background, and the next outlook_health shows it"
                        : "; no reading could be started");
                return view;
            }

            view.Answered = reading.Document != null;
            view.Problem = reading.Log;
            view.Clients = reading.Document?.Results
                .Select(r => new RegisterAiClientHealthView
                {
                    Client = r.Harness,
                    Name = r.Name,
                    State = r.After.State,
                    Command = r.After.Command,
                    ResolvesTo = r.After.ResolvesTo,
                    ClientPath = r.Path,
                    ToolApproval = r.After.ToolApproval,
                    Error = r.Error,
                    Advice = r.Advice.Count > 0 ? r.Advice.Select(a => a.Text).ToList() : null,
                })
                .ToList();
            return view;
        }

        private static RegisterAiPassHealthView PassView(McpClientPassReport last)
        {
            return new RegisterAiPassHealthView
            {
                Client = last.Client.Length > 0 ? last.Client : null,
                Name = last.Name.Length > 0 ? last.Name : null,
                Pass = McpClientPassReport.Word(last.Pass),
                Outcome = McpClientPassReport.Word(last.Outcome),
                Action = last.Action,
                Detail = last.Log,
                Command = last.Command,
                Utc = last.Utc == default(DateTime) ? null : DateTime.SpecifyKind(last.Utc, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture),
            };
        }

        /// <summary>
        /// The install folder a server path is in: <c>{app}</c> for <c>{app}\McpServer\OutlookAI.McpServer.exe</c>, and
        /// null for a server anywhere else, such as a build's output.
        /// </summary>
        public static string? InstallDirOf(string? serverPath)
        {
            if (string.IsNullOrWhiteSpace(serverPath))
                return null;
            try
            {
                string? folder = Path.GetDirectoryName(serverPath);
                if (folder == null || !string.Equals(Path.GetFileName(folder), "McpServer", StringComparison.OrdinalIgnoreCase))
                    return null;
                return Path.GetDirectoryName(folder);
            }
            catch (ArgumentException)
            {
                return null;
            }
        }

        /// <summary>
        /// The program this process runs from. Not Environment.ProcessPath, which .NET Framework 4.8 does not have and
        /// Core is built for too.
        /// </summary>
        public static string? CurrentProcessPath()
        {
            try
            {
                using (Process process = Process.GetCurrentProcess())
                {
                    return process.MainModule?.FileName;
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return null;
            }
        }
    }
}
