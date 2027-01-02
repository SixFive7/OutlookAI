# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    On an offline Outlook guest: does to Windows Search what the live tests may not do, because they do not run elevated. It
    stops it, and freezes or ends the processes that fetch mail for it, one request at a time, from files the tests write.

.DESCRIPTION
    For the live tests of what OutlookAI does when Windows Search fails. Testbed/host/Invoke-LiveTierOnGuest.ps1
    -SearchServiceRequests starts it before the suite, and the checkpoint that is restored at the end of the run undoes
    everything it did.

    -Start registers and starts a scheduled task of the SYSTEM account that runs this file with -Serve, and says SERVING.
    -Serve answers each <name>.request in -Folder with a file <name>.answer, for -Minutes minutes. The requests:
      stop          stops the WSearch service, and waits for it
      hang-protocol-once   freezes the first SearchProtocolHost, which fetches mails, as soon as it exists, like a reader
                    that hangs, until hang-off
      end-protocol-often   ends one SearchProtocolHost after another, each once it is at work (0.1 s of processor after the
                    request), like a reader that crashes, up to twelve, until hang-off
      hang-off      freezes and ends no more, lets go of what is still frozen and says what was done to which process
      ask-for-rights, give-rights   whether Windows asks the person at the PC when a program wants administrator rights, as on a
                    new PC, or gives them without a question, as Set-SearchRepairTestState.ps1 leaves it

    Windows PowerShell 5.1. It refuses every computer but the two offline Outlook guests and their clones.

.PARAMETER Start
    Register and start the task, and wait until it answers requests.

.PARAMETER Serve
    Answer requests. What the task runs.

.PARAMETER Folder
    Where the requests and the answers are.

.PARAMETER Minutes
    How long -Serve answers requests.
#>
[CmdletBinding()]
param(
    [switch] $Start,
    [switch] $Serve,
    [string] $Folder = 'C:\OutlookAI-Q5\search-requests',
    [int]    $Minutes = 150
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# -Start runs as the guest's own user, -Serve as SYSTEM, whose name is the computer's: there the computer name decides.
$ExpectedUser = @('vmadmin')
if ([System.Security.Principal.WindowsIdentity]::GetCurrent().IsSystem) { $ExpectedUser = @($env:USERNAME) }
$ExpectedComputerNamePrefix = 'OAI-'
Assert-TestbedGuestIdentity -Why 'This script stops Windows Search, freezes and ends its processes, and changes how Windows asks for administrator rights.'
if ($env:COMPUTERNAME -notin @('OAI-INDEXED', 'OAI-UNINDEXED')) {
    throw "REFUSING TO RUN: '$env:COMPUTERNAME' is not an Outlook test guest."
}

$TaskName = 'OutlookAI-SearchServiceRequests'

if ($Start) {
    New-Item -ItemType Directory -Force -Path $Folder | Out-Null
    # What an earlier start left would answer for this one.
    Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath (Join-Path $Folder 'serving') -Force -ErrorAction SilentlyContinue
    $action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Serve -Folder `"$Folder`" -Minutes $Minutes"
    $principal = New-ScheduledTaskPrincipal -UserId 'S-1-5-18' -LogonType ServiceAccount -RunLevel Highest
    Register-ScheduledTask -TaskName $TaskName -Action $action -Principal $principal -Force | Out-Null
    Start-ScheduledTask -TaskName $TaskName
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not (Test-Path -LiteralPath (Join-Path $Folder 'serving')) -and $waited.Elapsed.TotalSeconds -lt 60) { Start-Sleep -Milliseconds 500 }
    if (Test-Path -LiteralPath (Join-Path $Folder 'serving')) { 'SERVING' } else { 'NOT SERVING'; exit 1 }
    exit 0
}

if (-not $Serve) { throw 'Give -Start or -Serve.' }

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;

namespace OutlookAI.Testbed
{
    /// <summary>
    /// Freezes the first process of a name the moment it exists, as one that hangs would be, and notes when it ended; or
    /// ends one after another, each the moment it is at work.
    /// </summary>
    public static class Freezer
    {
        [DllImport("ntdll.dll")] private static extern int NtSuspendProcess(IntPtr process);
        [DllImport("ntdll.dll")] private static extern int NtResumeProcess(IntPtr process);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern IntPtr OpenProcess(uint access, bool inherit, int id);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);

        private static readonly object Gate = new object();
        private static readonly List<string> Notes = new List<string>();
        private static readonly Dictionary<int, Stopwatch> Held = new Dictionary<int, Stopwatch>();
        private static Thread _thread;
        private static volatile bool _run;

        public static void Start(string name)
        {
            Stop();
            Process.EnterDebugMode();
            _run = true;
            _thread = new Thread(delegate() { Loop(name); });
            _thread.IsBackground = true;
            _thread.Start();
        }

        private static void Loop(string name)
        {
            bool any = false;
            while (_run)
            {
                Process[] all = Process.GetProcessesByName(name);
                lock (Gate)
                {
                    HashSet<int> alive = new HashSet<int>();
                    foreach (Process p in all)
                    {
                        alive.Add(p.Id);
                        if (Held.ContainsKey(p.Id) || any) { continue; }
                        int answer = Send(p.Id, true);
                        Held[p.Id] = Stopwatch.StartNew();
                        any = true;
                        Notes.Add(Now() + " froze " + name + " " + p.Id + (answer == 0 ? "" : " REFUSED 0x" + answer.ToString("X8")));
                    }

                    foreach (int id in new List<int>(Held.Keys))
                    {
                        if (!alive.Contains(id))
                        {
                            Notes.Add(Now() + " " + id + " was ended after " + Held[id].Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s frozen");
                            Held.Remove(id);
                        }
                    }
                }

                foreach (Process p in all) { p.Dispose(); }
                Thread.Sleep(10);
            }
        }

        public static void EndAtWork(string name, int times)
        {
            Stop();
            Process.EnterDebugMode();
            _run = true;
            _thread = new Thread(delegate() { WaitAndEnd(name, times); });
            _thread.IsBackground = true;
            _thread.Start();
        }

        private static void WaitAndEnd(string name, int times)
        {
            // What a process had used before the request does not count: one that is idle since the last mail still exists.
            Dictionary<int, double> before = new Dictionary<int, double>();
            bool first = true;
            int ended = 0;
            while (_run && ended < times)
            {
                double most = 0;
                foreach (Process p in Process.GetProcessesByName(name))
                {
                    try
                    {
                        double used = p.TotalProcessorTime.TotalMilliseconds;
                        if (!before.ContainsKey(p.Id)) { before[p.Id] = first ? used : 0; }
                        most = Math.Max(most, used - before[p.Id]);
                    }
                    catch (InvalidOperationException) { }
                    catch (System.ComponentModel.Win32Exception) { }
                    p.Dispose();
                }

                first = false;
                if (most < 100) { Thread.Sleep(5); continue; }
                string note = Now() + " " + name + " was at work, " + most.ToString("0", CultureInfo.InvariantCulture) + " ms of processor since the request";
                foreach (Process p in Process.GetProcessesByName(name))
                {
                    try { p.Kill(); note += ", ended " + name + " " + p.Id; }
                    catch (InvalidOperationException) { note += ", " + name + " " + p.Id + " had ended"; }
                    catch (System.ComponentModel.Win32Exception ex) { note += ", " + name + " " + p.Id + " REFUSED " + ex.NativeErrorCode; }
                    p.Dispose();
                }

                lock (Gate) { Notes.Add(note); }
                ended++;
                // One that was ended is still listed for a moment, and is not ended twice.
                Thread.Sleep(200);
            }

            if (ended == 0) lock (Gate) { Notes.Add(Now() + " " + name + " was never at work: NOTHING was ended"); }
        }

        public static string Stop()
        {
            _run = false;
            if (_thread != null) { _thread.Join(5000); _thread = null; }
            lock (Gate)
            {
                foreach (KeyValuePair<int, Stopwatch> one in Held)
                {
                    Send(one.Key, false);
                    Notes.Add(Now() + " let go of " + one.Key + " after " + one.Value.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s frozen");
                }

                Held.Clear();
                string text = Notes.Count == 0 ? "nothing was frozen or ended" : string.Join("; ", Notes.ToArray());
                Notes.Clear();
                return text;
            }
        }

        private static string Now() { return DateTime.Now.ToString("HH:mm:ss.f", CultureInfo.InvariantCulture); }

        private static int Send(int id, bool freeze)
        {
            // 0x0800 is PROCESS_SUSPEND_RESUME.
            IntPtr handle = OpenProcess(0x0800, false, id);
            if (handle == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
            try { return freeze ? NtSuspendProcess(handle) : NtResumeProcess(handle); }
            finally { CloseHandle(handle); }
        }
    }
}
'@

function Invoke-Request([string] $Verb) {
    switch ($Verb) {
        'stop' { Stop-Service WSearch -Force; (Get-Service WSearch).WaitForStatus('Stopped', '00:02:00'); return 'stopped' }
        'hang-protocol-once' { [OutlookAI.Testbed.Freezer]::Start('SearchProtocolHost'); return 'freezing the first SearchProtocolHost' }
        'end-protocol-often' { [OutlookAI.Testbed.Freezer]::EndAtWork('SearchProtocolHost', 12); return 'ending one SearchProtocolHost after another, each once it is at work' }
        'hang-off' { return [OutlookAI.Testbed.Freezer]::Stop() }
        { $_ -in 'ask-for-rights', 'give-rights' } {
            $system = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System'
            Set-ItemProperty -LiteralPath $system -Name 'ConsentPromptBehaviorAdmin' -Value $(if ($Verb -eq 'give-rights') { 0 } else { 5 }) -Type DWord
            $now = Get-ItemProperty -LiteralPath $system
            return "ConsentPromptBehaviorAdmin $($now.ConsentPromptBehaviorAdmin), EnableLUA $($now.EnableLUA), PromptOnSecureDesktop $($now.PromptOnSecureDesktop)"
        }
        default { return "unknown request '$Verb'" }
    }
}

[System.IO.File]::WriteAllText((Join-Path $Folder 'serving'), 'yes')
$served = [System.Diagnostics.Stopwatch]::StartNew()
while ($served.Elapsed.TotalMinutes -lt $Minutes) {
    foreach ($request in @(Get-ChildItem -LiteralPath $Folder -Filter '*.request' | Sort-Object Name)) {
        $verb = [System.IO.File]::ReadAllText($request.FullName).Trim()
        Move-Item -LiteralPath $request.FullName ([System.IO.Path]::ChangeExtension($request.FullName, '.taken')) -Force
        try { $answer = Invoke-Request $verb } catch { $answer = "FAILED: $($_.Exception.Message)" }
        $done = [System.IO.Path]::ChangeExtension($request.FullName, '.answer')
        [System.IO.File]::WriteAllText("$done.tmp", $answer)
        Move-Item -LiteralPath "$done.tmp" $done -Force
    }
    Start-Sleep -Milliseconds 200
}
