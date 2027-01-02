# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    On an offline Outlook guest: does to Windows Search what the live tests may not do, because they do not run elevated. It
    stops, starts, ends, freezes and resets it, and traces what it is asked, one request at a time, from files the tests write.

.DESCRIPTION
    For the live tests of what OutlookAI does when Windows Search fails. Testbed/host/Invoke-LiveTierOnGuest.ps1
    -SearchServiceRequests starts it before the suite, and the checkpoint that is restored at the end of the run undoes
    everything it did.

    -Start registers and starts a scheduled task of the SYSTEM account that runs this file with -Serve, and says SERVING.
    -Serve answers each <name>.request in -Folder with a file <name>.answer, for -Minutes minutes. The requests:
      state         the service's status and what it accepts
      stop, start   the WSearch service, waited for
      pause         what the service answers to a pause
      kill          ends SearchIndexer.exe, as a crash would
      reset         throws the index away, as Indexing Options > Rebuild does (ISearchCatalogManager::Reset)
      gather        the newest lines of the indexer's own log that carry a failure code
      hang-filter, hang-protocol             freezes every SearchFilterHost (reads a mail's text) or SearchProtocolHost
                    (fetches mails) as soon as it exists, like a reader that hangs, until hang-off
      hang-filter-once, hang-protocol-once   freezes the first one only
      end-filter, end-protocol               ends the first SearchFilterHost or SearchProtocolHost that is at work (0.1 s of
                    processor after the request), like a reader that crashes
      end-protocol-often   ends one SearchProtocolHost after another, each once it is at work, up to twelve, until hang-off
      end-all       ends the indexer and both of them while a mail's text is read, as when the power goes
      end-service   stops the service while a mail's text is read, as when Windows shuts down
      hang-off      freezes and ends no more, lets go of what is still frozen and says what was done to which process
      fill-disk     makes a file that leaves 500 MB free on C:. The indexer's own setting asks for 1,024 MB, and it goes on
                    all the same
      free-disk     takes that file away
      ask-for-rights, give-rights   whether Windows asks the person at the PC when a program wants administrator rights, as on a
                    new PC, or gives them without a question, as Set-SearchRepairTestState.ps1 leaves it
      trace-start   an ETW session of Windows Search's own providers
      trace-stop    ends it and writes the queries it saw to trace.txt in -Folder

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
Assert-TestbedGuestIdentity -Why 'This script stops, ends and resets Windows Search, freezes its processes and fills the disk.'
if ($env:COMPUTERNAME -notin @('OAI-INDEXED', 'OAI-UNINDEXED')) {
    throw "REFUSING TO RUN: '$env:COMPUTERNAME' is not an Outlook test guest."
}

$TaskName = 'OutlookAI-SearchServiceRequests'
$TraceName = 'OutlookAISearchTrace'

if ($Start) {
    New-Item -ItemType Directory -Force -Path $Folder | Out-Null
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

# The compiler of Windows PowerShell 5.1 refuses the file's '#nullable' line.
Add-Type -TypeDefinition ([System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'SearchCrawlScope.cs')) -replace '(?m)^#nullable.*$', '')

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
    /// Freezes processes by name the moment they exist, as one that hangs would be, and notes when each ended; or ends
    /// some the moment one of them is at work.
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

        public static void Start(string name, bool once)
        {
            Stop();
            Process.EnterDebugMode();
            _run = true;
            _thread = new Thread(delegate() { Loop(name, once); });
            _thread.IsBackground = true;
            _thread.Start();
        }

        private static void Loop(string name, bool once)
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
                        if (Held.ContainsKey(p.Id) || (once && any)) { continue; }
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

        public static void EndAtWork(string watched, string[] toEnd, bool stopService, int times)
        {
            Stop();
            Process.EnterDebugMode();
            _run = true;
            _thread = new Thread(delegate() { WaitAndEnd(watched, toEnd, stopService, times); });
            _thread.IsBackground = true;
            _thread.Start();
        }

        private static void WaitAndEnd(string watched, string[] toEnd, bool stopService, int times)
        {
            // What a process had used before the request does not count: one that is idle since the last mail still exists.
            Dictionary<int, double> before = new Dictionary<int, double>();
            bool first = true;
            int ended = 0;
            while (_run && ended < times)
            {
                double most = 0;
                foreach (Process p in Process.GetProcessesByName(watched))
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
                string note = Now() + " " + watched + " was at work, " + most.ToString("0", CultureInfo.InvariantCulture) + " ms of processor since the request";
                foreach (string name in toEnd)
                {
                    foreach (Process p in Process.GetProcessesByName(name))
                    {
                        try { p.Kill(); note += ", ended " + name + " " + p.Id; }
                        catch (InvalidOperationException) { note += ", " + name + " " + p.Id + " had ended"; }
                        catch (System.ComponentModel.Win32Exception ex) { note += ", " + name + " " + p.Id + " REFUSED " + ex.NativeErrorCode; }
                        p.Dispose();
                    }
                }

                if (stopService)
                {
                    ProcessStartInfo stop = new ProcessStartInfo("sc.exe", "stop WSearch");
                    stop.UseShellExecute = false;
                    stop.CreateNoWindow = true;
                    using (Process p = Process.Start(stop)) { p.WaitForExit(30000); note += ", asked the service to stop, sc.exe " + (p.HasExited ? p.ExitCode.ToString() : "still runs"); }
                }

                lock (Gate) { Notes.Add(note); }
                ended++;
                // One that was ended is still listed for a moment, and is not ended twice.
                Thread.Sleep(200);
            }

            if (ended == 0) lock (Gate) { Notes.Add(Now() + " " + watched + " was never at work: NOTHING was ended"); }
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
        'state' {
            $s = Get-Service WSearch
            return "status $($s.Status), start type $($s.StartType), can pause $($s.CanPauseAndContinue), can stop $($s.CanStop)"
        }
        'stop' { Stop-Service WSearch -Force; (Get-Service WSearch).WaitForStatus('Stopped', '00:02:00'); return 'stopped' }
        'start' { Start-Service WSearch; (Get-Service WSearch).WaitForStatus('Running', '00:02:00'); return 'running' }
        'pause' { return ((Invoke-NativeCommand { & sc.exe pause WSearch 2>&1 } | Out-String).Trim() -replace '\s+', ' ') }
        'kill' { $p = @(Get-Process SearchIndexer -ErrorAction SilentlyContinue); $p | Stop-Process -Force; return "ended $($p.Count) SearchIndexer.exe" }
        'reset' { [OutlookAI.Testbed.SearchScope.CrawlScope]::ResetCatalog(); return 'reset' }
        'hang-filter' { [OutlookAI.Testbed.Freezer]::Start('SearchFilterHost', $false); return 'freezing every SearchFilterHost' }
        'hang-filter-once' { [OutlookAI.Testbed.Freezer]::Start('SearchFilterHost', $true); return 'freezing the first SearchFilterHost' }
        'hang-protocol' { [OutlookAI.Testbed.Freezer]::Start('SearchProtocolHost', $false); return 'freezing every SearchProtocolHost' }
        'hang-protocol-once' { [OutlookAI.Testbed.Freezer]::Start('SearchProtocolHost', $true); return 'freezing the first SearchProtocolHost' }
        'end-filter' { [OutlookAI.Testbed.Freezer]::EndAtWork('SearchFilterHost', @('SearchFilterHost'), $false, 1); return 'ending the first SearchFilterHost at work' }
        'end-protocol' { [OutlookAI.Testbed.Freezer]::EndAtWork('SearchProtocolHost', @('SearchProtocolHost'), $false, 1); return 'ending the first SearchProtocolHost at work' }
        'end-protocol-often' { [OutlookAI.Testbed.Freezer]::EndAtWork('SearchProtocolHost', @('SearchProtocolHost'), $false, 12); return 'ending one SearchProtocolHost after another, each once it is at work' }
        'end-all' { [OutlookAI.Testbed.Freezer]::EndAtWork('SearchFilterHost', @('SearchIndexer', 'SearchProtocolHost', 'SearchFilterHost'), $false, 1); return 'ending the indexer and both hosts once a text is read' }
        'end-service' { [OutlookAI.Testbed.Freezer]::EndAtWork('SearchFilterHost', @(), $true, 1); return 'stopping the service once a text is read' }
        'hang-off' { return [OutlookAI.Testbed.Freezer]::Stop() }
        'fill-disk' {
            $free = (Get-PSDrive C).Free
            $o = Invoke-NativeCommand { & fsutil.exe file createnew (Join-Path $Folder 'fill.bin') ($free - 500MB) 2>&1 } | Out-String
            return "$($o.Trim() -replace '\s+', ' '); free now $([math]::Round((Get-PSDrive C).Free / 1MB)) MB, before $([math]::Round($free / 1MB)) MB"
        }
        'free-disk' { Remove-Item -LiteralPath (Join-Path $Folder 'fill.bin') -Force -ErrorAction SilentlyContinue; return "free now $([math]::Round((Get-PSDrive C).Free / 1MB)) MB" }
        { $_ -in 'ask-for-rights', 'give-rights' } {
            $system = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System'
            Set-ItemProperty -LiteralPath $system -Name 'ConsentPromptBehaviorAdmin' -Value $(if ($Verb -eq 'give-rights') { 0 } else { 5 }) -Type DWord
            $now = Get-ItemProperty -LiteralPath $system
            return "ConsentPromptBehaviorAdmin $($now.ConsentPromptBehaviorAdmin), EnableLUA $($now.EnableLUA), PromptOnSecureDesktop $($now.PromptOnSecureDesktop)"
        }
        'gather' {
            $logs = @(Get-ChildItem 'C:\ProgramData\Microsoft\Search\Data\Applications\Windows\GatherLogs\SystemIndex' -Filter '*.gthr' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 2)
            $lines = foreach ($log in $logs) {
                $stream = [System.IO.File]::Open($log.FullName, 'Open', 'Read', 'ReadWrite')
                $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::Unicode, $true)
                try { "== $($log.Name)"; ($reader.ReadToEnd() -split "`r?`n") | Where-Object { $_ -match 'mapi16' -and $_ -match '\b8[0-9a-f]{7}\b' } | Select-Object -Last 25 } finally { $reader.Dispose() }
            }
            return ($lines -join "`r`n")
        }
        'trace-start' {
            $providers = @(Invoke-NativeCommand { & logman.exe query providers } | Where-Object { $_ -match 'Microsoft-Windows-Search|Windows-SearchCore|Windows Search' } | ForEach-Object { ([regex]::Match($_, '\{[0-9A-Fa-f-]{36}\}')).Value } | Where-Object { $_ } | Select-Object -Unique)
            $list = Join-Path $Folder 'providers.txt'
            [System.IO.File]::WriteAllLines($list, @($providers | ForEach-Object { "$_ 0xffffffffffffffff 0xff" }))
            $etl = Join-Path $Folder 'trace.etl'
            if (Test-Path -LiteralPath $etl) { Move-Item -LiteralPath $etl "$etl.$([DateTime]::Now.Ticks)" }
            $o = Invoke-NativeCommand { & logman.exe start $TraceName -pf $list -o $etl -bs 1024 -nb 64 256 -ets 2>&1 } | Out-String
            return "$($providers.Count) providers: $($o.Trim() -replace '\s+', ' ')"
        }
        'trace-stop' {
            $o = Invoke-NativeCommand { & logman.exe stop $TraceName -ets 2>&1 } | Out-String
            $xml = Join-Path $Folder 'trace.xml'
            Invoke-NativeCommand { & tracerpt.exe (Join-Path $Folder 'trace.etl') -o $xml -of XML -y 2>&1 } | Out-Null
            $text = [System.IO.File]::ReadAllText($xml)
            $queries = @([regex]::Matches($text, '(?is)<Event .*?</Event>') | ForEach-Object { $_.Value } | Where-Object { $_ -match 'SELECT|CONTAINS' })
            [System.IO.File]::WriteAllLines((Join-Path $Folder 'trace.txt'), @($queries | ForEach-Object { $_ -replace '\s+', ' ' }))
            return "$($o.Trim() -replace '\s+', ' '); $($text.Length) characters, $($queries.Count) events with a query"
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
