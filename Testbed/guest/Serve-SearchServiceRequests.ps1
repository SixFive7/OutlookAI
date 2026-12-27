#Requires -Version 5.1
<#
.SYNOPSIS
    On a test guest: does to Windows Search what the live suite, which runs NOT elevated, may not - stops, starts, ends
    and resets it, and traces what it is asked - one named request at a time, from files the suite writes.

.DESCRIPTION
    For the measurements of question 260 (Docs/research/q260-search-truth/), which put Windows Search into states on
    purpose while a live test watches it from the outside, as OutlookAI would. The live runner starts it before the
    suite when it is given -SearchServiceRequests (Testbed/host/Invoke-LiveTierOnGuest.ps1); the checkpoint restored at
    the end of the run takes everything it did away again.

    -Start registers and starts a scheduled task of the guest's SYSTEM account that runs this file with -Serve, and says
    SERVING. -Serve answers each <name>.request in -Folder with a <name>.answer of the same name, for -Minutes minutes:
      state         the service's status and what it accepts
      stop, start   the WSearch service, waited for
      pause         what the service answers to a pause
      kill          ends SearchIndexer.exe, as a crash would
      reset         throws the index away, as Indexing Options > Rebuild does (ISearchCatalogManager::Reset)
      gather        the newest lines of the indexer's own log that carry a failure code
      hang-filter, hang-protocol             freezes every SearchFilterHost (reads a mail's text) or SearchProtocolHost
                    (fetches mails) the moment it exists, as a reader that hangs would be, until hang-off
      hang-filter-once, hang-protocol-once   freezes the first one only
      hang-off      freezes no more, lets go of what is still frozen and says how long each was, and how it ended
      fill-disk     a file that leaves 500 MB on C:, under the 1,024 MB at which the indexer stops
      free-disk     takes that file away
      trace-start   an ETW session of Windows Search's own providers
      trace-stop    ends it and writes the queries it saw to trace.txt in -Folder

    WINDOWS POWERSHELL 5.1. Never on the maintainer's workstation: it refuses a computer whose name is not a test guest's.
#>
[CmdletBinding()]
param(
    [switch] $Start,
    [switch] $Serve,
    [string] $Folder = 'C:\OutlookAI-Q5\search-requests',
    [int]    $Minutes = 150
)

$ErrorActionPreference = 'Stop'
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
    $deadline = (Get-Date).AddSeconds(60)
    while (-not (Test-Path -LiteralPath (Join-Path $Folder 'serving')) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 500 }
    if (Test-Path -LiteralPath (Join-Path $Folder 'serving')) { 'SERVING' } else { 'NOT SERVING'; exit 1 }
    exit 0
}

if (-not $Serve) { throw 'Give -Start or -Serve.' }

# Windows PowerShell 5.1's compiler rejects the file's '#nullable' line (Set-OutlookIndexingDisabled.ps1 strips it too).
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
    /// <summary>Freezes processes by name the moment they exist, as one that hangs would be, and notes when each ended.</summary>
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
                string text = Notes.Count == 0 ? "nothing was frozen" : string.Join("; ", Notes.ToArray());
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
        'pause' { return ((& sc.exe pause WSearch 2>&1 | Out-String).Trim() -replace '\s+', ' ') }
        'kill' { $p = @(Get-Process SearchIndexer -ErrorAction SilentlyContinue); $p | Stop-Process -Force; return "ended $($p.Count) SearchIndexer.exe" }
        'reset' { [OutlookAI.Testbed.SearchScope.CrawlScope]::ResetCatalog(); return 'reset' }
        'hang-filter' { [OutlookAI.Testbed.Freezer]::Start('SearchFilterHost', $false); return 'freezing every SearchFilterHost' }
        'hang-filter-once' { [OutlookAI.Testbed.Freezer]::Start('SearchFilterHost', $true); return 'freezing the first SearchFilterHost' }
        'hang-protocol' { [OutlookAI.Testbed.Freezer]::Start('SearchProtocolHost', $false); return 'freezing every SearchProtocolHost' }
        'hang-protocol-once' { [OutlookAI.Testbed.Freezer]::Start('SearchProtocolHost', $true); return 'freezing the first SearchProtocolHost' }
        'hang-off' { return [OutlookAI.Testbed.Freezer]::Stop() }
        'fill-disk' {
            $free = (Get-PSDrive C).Free
            $o = & fsutil.exe file createnew (Join-Path $Folder 'fill.bin') ($free - 500MB) 2>&1 | Out-String
            return "$($o.Trim() -replace '\s+', ' '); free now $([math]::Round((Get-PSDrive C).Free / 1MB)) MB, before $([math]::Round($free / 1MB)) MB"
        }
        'free-disk' { Remove-Item -LiteralPath (Join-Path $Folder 'fill.bin') -Force; return "free now $([math]::Round((Get-PSDrive C).Free / 1MB)) MB" }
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
            $providers = @(& logman.exe query providers | Where-Object { $_ -match 'Microsoft-Windows-Search|Windows-SearchCore|Windows Search' } | ForEach-Object { ([regex]::Match($_, '\{[0-9A-Fa-f-]{36}\}')).Value } | Where-Object { $_ } | Select-Object -Unique)
            $list = Join-Path $Folder 'providers.txt'
            [System.IO.File]::WriteAllLines($list, @($providers | ForEach-Object { "$_ 0xffffffffffffffff 0xff" }))
            $etl = Join-Path $Folder 'trace.etl'
            if (Test-Path -LiteralPath $etl) { Move-Item -LiteralPath $etl "$etl.$([DateTime]::Now.Ticks)" }
            $o = & logman.exe start $TraceName -pf $list -o $etl -bs 1024 -nb 64 256 -ets 2>&1 | Out-String
            return "$($providers.Count) providers: $($o.Trim() -replace '\s+', ' ')"
        }
        'trace-stop' {
            $o = & logman.exe stop $TraceName -ets 2>&1 | Out-String
            $xml = Join-Path $Folder 'trace.xml'
            & tracerpt.exe (Join-Path $Folder 'trace.etl') -o $xml -of XML -y 2>&1 | Out-Null
            $text = [System.IO.File]::ReadAllText($xml)
            $queries = @([regex]::Matches($text, '(?is)<Event .*?</Event>') | ForEach-Object { $_.Value } | Where-Object { $_ -match 'SELECT|CONTAINS' })
            [System.IO.File]::WriteAllLines((Join-Path $Folder 'trace.txt'), @($queries | ForEach-Object { $_ -replace '\s+', ' ' }))
            return "$($o.Trim() -replace '\s+', ' '); $($text.Length) characters, $($queries.Count) events with a query"
        }
        default { return "unknown request '$Verb'" }
    }
}

[System.IO.File]::WriteAllText((Join-Path $Folder 'serving'), 'yes')
$end = (Get-Date).AddMinutes($Minutes)
while ((Get-Date) -lt $end) {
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
