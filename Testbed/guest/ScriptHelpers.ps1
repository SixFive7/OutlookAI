# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The helpers that the scripts of this repository share. Not run on its own: dot-sourced by every script that uses one.

.DESCRIPTION
    A script dot-sources this file:

        Testbed/guest/*.ps1    . (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
        Testbed/host/*.ps1     . (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
        Tools/*.ps1            . (Join-Path $PSScriptRoot '..\Testbed\guest\ScriptHelpers.ps1')
        Tools/Checks/*.ps1     . (Join-Path $PSScriptRoot '..\..\Testbed\guest\ScriptHelpers.ps1')

    It stands in Testbed/guest/ because every way to bring the guest scripts to a test machine brings that whole folder.

    A script that has to reach a machine on its own, marked "# travels-alone: <how>", keeps copies of what it needs there.
    Its self-test runs in a whole checkout and dot-sources this file. Tools/Checks/check-powershell-51.ps1 fails when such a
    copy differs from the one here, comments inside the function included.

    It is a .ps1 and no module, because a script block that a module's function runs does not see the 'Continue' that
    Invoke-NativeCommand sets: Windows PowerShell 5.1 then ends the script on the first line a program writes to stderr.
    PowerShell 7 does not.

    Dot-sourcing defines functions and runs nothing else. The file takes no parameters: a param() block would overwrite the
    caller's own -SelfTest switch. ASCII only, so Windows PowerShell 5.1 reads it without a byte order mark.
#>

# Runs a native program so that what it writes to stderr does not end the script. Under 'Stop', Windows PowerShell 5.1 turns
# the first line a program writes to a redirected stderr (2>$null, 2>&1, *>) into a terminating NativeCommandError, before
# the exit code can be read. In a remoting host, or when the script itself runs redirected, that happens without a
# redirection too. PowerShell 7 does not do it.
#   * 'Continue' holds inside this function only; the caller's 'Stop' stays as it is.
#   * The try is needed. Without it 'Continue' also turns a program that cannot be found into a printed message, and the
#     caller goes on with an old $LASTEXITCODE.
#   * Lines of stderr come back as plain strings. 5.1 would write a position block around each ErrorRecord.
#   * The exit code is in $LASTEXITCODE, and the caller checks it.
# Tools/Checks/check-powershell-51.ps1 refuses a native call that does not go through a function like this one.
function Invoke-NativeCommand {
    param([Parameter(Mandatory = $true)] [scriptblock] $NativeCommand)

    $ErrorActionPreference = 'Continue'
    try {
        & $NativeCommand | ForEach-Object {
            if ($_ -is [System.Management.Automation.ErrorRecord]) { $_.Exception.Message } else { $_ }
        }
    }
    catch {
        throw
    }
}

# A duration as a person reads it: "45 s", or "4 m 05 s" from one minute on. Rounded down, so that the seconds never read 60.
function Format-Seconds {
    param([double] $Seconds)
    $whole = [int][Math]::Floor($Seconds)
    if ($whole -lt 60) { return ('{0} s' -f $whole) }
    return ('{0} m {1:00} s' -f [int][Math]::Floor($whole / 60), ($whole % 60))
}

# A long-running program with a deadline, its output written straight to files. Through a pipe, a child that the program
# leaves behind could hold the pipe open, and the deadline would never fire. Start-Process -PassThru loses the exit code
# unless .Handle is read before the wait. The arguments are joined with spaces as they are: quote one with Format-Argument.
# Returns the exit code (-1 after a timeout, when the program is killed), whether it timed out, and its two logs,
# <LogStem>.out.txt and <LogStem>.err.txt.
function Invoke-Logged {
    param(
        [Parameter(Mandatory = $true)] [string] $FilePath,
        [Parameter(Mandatory = $true)] [string[]] $ArgumentList,
        [Parameter(Mandatory = $true)] [string] $LogStem,
        [int] $TimeoutMinutes = 20,
        [string] $WorkingDirectory
    )
    $out = "$LogStem.out.txt"
    $err = "$LogStem.err.txt"
    foreach ($f in @($out, $err)) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
    $startArgs = @{
        FilePath               = $FilePath
        ArgumentList           = ($ArgumentList -join ' ')
        RedirectStandardOutput = $out
        RedirectStandardError  = $err
        NoNewWindow            = $true
        PassThru               = $true
    }
    if ($WorkingDirectory) { $startArgs['WorkingDirectory'] = $WorkingDirectory }
    $p = Start-Process @startArgs
    $null = $p.Handle
    $exited = $p.WaitForExit($TimeoutMinutes * 60 * 1000)
    if ($exited) { $p.WaitForExit() }
    if (-not $exited) {
        try { $p.Kill() } catch { }
        return [pscustomobject]@{ ExitCode = -1; TimedOut = $true; Out = $out; Err = $err }
    }
    return [pscustomobject]@{ ExitCode = $p.ExitCode; TimedOut = $false; Out = $out; Err = $err }
}

# The last lines of a log Invoke-Logged wrote, indented under the step that failed.
function Show-LogTail([string] $Path, [int] $Lines = 30) {
    if ($Path -and (Test-Path -LiteralPath $Path)) {
        foreach ($l in (Get-Content -LiteralPath $Path -Tail $Lines)) { Write-Host "      | $l" }
    }
}

# One argument for Start-Process's joined command line: quoted when it holds white space.
function Format-Argument([string] $Value) {
    if ($Value -match '\s') { return '"' + $Value + '"' }
    return $Value
}

# The values of a list parameter, one each. "pwsh -File" hands a list written 'a','b' over as the one string "a,b".
function Split-CommaList {
    param([string[]] $Values)
    return @($Values | ForEach-Object { ([string]$_) -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

# Why a script that builds into $OutDir must not start, or ''. It empties the folders $Clears under it, known by nothing
# but names as common as 'source'. Under .work they are a build's own. Anywhere else one that is there may be anybody's.
function Get-BuildFolderRefusal([string] $OutDir, [string[]] $Clears) {
    if (($OutDir -split '[\\/]') -contains '.work') { return '' }
    $there = @($Clears | Where-Object { Test-Path -LiteralPath (Join-Path $OutDir $_) })
    if ($there.Count -eq 0) { return '' }
    return "$OutDir already holds '$($there -join "', '")', which this script empties, and it stands outside .work, so it may be somebody's. Give a new folder, or move it away first. Nothing was changed."
}

# Whether this process runs elevated - as a member of Administrators with its full token.
function Test-IsElevated {
    $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $p = New-Object System.Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

# Whether another process runs elevated, by its id: 1 elevated, 0 not, -1 when it cannot be read (no such process, or no
# right to it). C# 5, which the Add-Type of Windows PowerShell 5.1 compiles. A job, or a session on another machine, cannot
# dot-source this file: give it the function's text and run [scriptblock]::Create($text) with -ProcessId.
function Get-ProcessElevation {
    param([Parameter(Mandatory = $true)] [int] $ProcessId)
    if (-not ('OaiProcessToken' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class OaiProcessToken {
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool GetTokenInformation(IntPtr token, int infoClass, out int info, int length, out int returned);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    public static int Elevation(int pid) {
        IntPtr process = OpenProcess(0x1000, false, pid);
        if (process == IntPtr.Zero) return -1;
        try {
            IntPtr token;
            if (!OpenProcessToken(process, 0x0008, out token)) return -1;
            try {
                int elevated; int returned;
                if (!GetTokenInformation(token, 20, out elevated, 4, out returned)) return -1;
                return elevated != 0 ? 1 : 0;
            } finally { CloseHandle(token); }
        } finally { CloseHandle(process); }
    }
}
'@
    }
    return [OaiProcessToken]::Elevation($ProcessId)
}

# For a script whose work needs an administrator: returns in an elevated session, else throws a refusal with -Why, which
# says what the script writes and what a run without the rights would leave half done.
function Assert-Elevated([string] $Why) {
    if (Test-IsElevated) { return }
    throw "REFUSING TO RUN: this session is not elevated.`n`n$Why"
}

# For a script that needs a 64-bit PowerShell, for x64 Outlook or for the Windows Search provider, which only an x64 process
# loads: returns in one, else throws a refusal with -Why.
function Assert-Bitness([string] $Why) {
    if ([Environment]::Is64BitProcess) { return }
    throw "REFUSING TO RUN: this is a 32-bit PowerShell.`n`n$Why`n`nStart Windows PowerShell from C:\Windows\System32\WindowsPowerShell\v1.0."
}

# For a script that must not run while Outlook does: returns when no OUTLOOK.EXE runs, else throws a refusal with -Why, which
# says what a running Outlook would undo or break. It never closes Outlook itself. Never end OUTLOOK.EXE with taskkill: that
# can damage its data files.
function Assert-OutlookNotRunning([string] $Why) {
    $running = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)
    if ($running.Count -eq 0) { return }
    throw ("REFUSING TO RUN: OUTLOOK.EXE is running (pid {0}).`n`n{1}`n`nQuit Outlook gracefully and run this again. DO NOT taskkill it: mailbox-safety rule 7 forbids that outright." -f (($running | ForEach-Object { $_.Id }) -join ', '), $Why)
}

# A line of progress with the time, on the console and, when the calling script keeps a log at $LogPath, in that file. It is
# read as $script:LogPath, so that it is the calling script's own: read plainly, a script that keeps no log and is started
# with & would find the $LogPath of the script that started it and write there. A log that cannot be written does not stop the
# work.
function Say([string] $m) {
    $line = "[{0:HH:mm:ss}] {1}" -f (Get-Date), $m
    Write-Host $line
    $log = $script:LogPath
    if ($log) {
        try {
            $dir = Split-Path -Parent $log
            if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            Add-Content -LiteralPath $log -Value $line -Encoding UTF8
        }
        catch {
            # A log that cannot be written must not stop the work it was recording.
        }
    }
}

# A line of a report that the calling script writes out at its end: printed, and kept in the script's own list $ReportLines.
function Write-ReportLine([string] $Text = '') {
    Write-Host $Text
    [void] $ReportLines.Add($Text)
}

# A line without a time, printed and added to the calling script's own log, $script:LogPath. A log that cannot be written is
# passed over.
function Write-LogLine([string] $Text) {
    Write-Host $Text
    $log = $script:LogPath
    if ($log) { Add-Content -LiteralPath $log -Value $Text -ErrorAction SilentlyContinue }
}

# A refusal before anything was touched: says it and ends the script with 4, which every runner here uses for a refusal.
function Stop-Refused([string] $Why) {
    Say "REFUSED: $Why"
    exit 4
}

# The name of a run's folder: when the run started, a label where the runner gives one, and the first 12 characters of the
# commit. Two runs of one commit that start in the same second get the same name; New-RunDirectory tells them apart.
function New-RunId {
    param([DateTime] $When, [string] $Sha, [string] $Label = '')
    if ($Sha -notmatch '^[0-9a-f]{12,40}$') { throw "Not a commit id: '$Sha'." }
    if ($Label) { return ('{0:yyyyMMdd-HHmmss}-{1}-{2}' -f $When, $Label, $Sha.Substring(0, 12)) }
    return ('{0:yyyyMMdd-HHmmss}-{1}' -f $When, $Sha.Substring(0, 12))
}

# A run's own folder under -Parent, which no other run can have. It is made under a name that nobody else uses and then
# renamed to -RunId, because a rename fails when the name is taken and New-Item -Force does not. A taken name gets -2, then
# -3 and so on. Two runs in one folder would write one log and delete each other's files. Returns RunId, the name the run
# goes by from here on, and Path. -MaxTries 1 takes that one name or refuses.
function New-RunDirectory {
    param([Parameter(Mandatory = $true)] [string] $Parent, [Parameter(Mandatory = $true)] [string] $RunId, [int] $MaxTries = 99)
    if ($RunId -notmatch '^[A-Za-z0-9][A-Za-z0-9._-]*$') { throw "Not a run id: '$RunId'." }
    if (-not (Test-Path -LiteralPath $Parent)) { New-Item -ItemType Directory -Force -Path $Parent | Out-Null }
    $parentFull = (Resolve-Path -LiteralPath $Parent).ProviderPath
    $claim = Join-Path $parentFull ('.claim-' + [guid]::NewGuid().ToString('N'))
    [void][System.IO.Directory]::CreateDirectory($claim)
    try {
        for ($n = 1; $n -le $MaxTries; $n++) {
            $id = $RunId
            if ($n -gt 1) { $id = '{0}-{1}' -f $RunId, $n }
            $path = Join-Path $parentFull $id
            try {
                [System.IO.Directory]::Move($claim, $path)
                return [pscustomobject]@{ RunId = $id; Path = $path }
            }
            catch {
                # Taken: the name is there. Anything else - the parent gone, no access - is no reason to
                # try the next name.
                if (-not (Test-Path -LiteralPath $path)) { throw }
            }
        }
        if ($MaxTries -le 1) { throw "REFUSING: $RunId is already taken under $parentFull." }
        throw "REFUSING: $RunId and -2 to -$MaxTries are all taken under $parentFull."
    }
    finally {
        if (Test-Path -LiteralPath $claim) { Remove-Item -LiteralPath $claim -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# What a passed test wrote when it did not do its work, or only part of it: a line that begins with NOT RUN or PROVED
# NOTHING, bare or after a measurement's time stamp. A test that wrote both did not run. $null when it wrote neither.
function Get-TestWorkLine {
    param([string] $Output)
    $found = $null
    foreach ($m in [regex]::Matches($Output, '(?m)^[ \t]*(?:q149 \d\d:\d\d:\d\d\.\d{3}: )?((NOT RUN|PROVED NOTHING)\b[^\r\n]*)')) {
        if ($null -eq $found -or ($found.Kind -ceq 'PROVED NOTHING' -and $m.Groups[2].Value -ceq 'NOT RUN')) { $found = [pscustomobject]@{ Kind = $m.Groups[2].Value; Said = $m.Groups[1].Value.Trim() } }
    }
    return $found
}

# What a TRX file says. Outcomes are counted from the results; the counters that the file itself gives stand beside them
# (Declared), so that a difference shows. NotExecuted is how a test that xUnit skips arrives. Failed has the first line of
# each message; NotDone the passed tests that said they did not do their work.
function ConvertFrom-TrxText {
    param([string] $Text)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($Text)
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('t', 'http://microsoft.com/schemas/VisualStudio/TeamTest/2010')
    $results = @($doc.SelectNodes('//t:Results/t:UnitTestResult', $ns))
    $counts = [ordered]@{ total = $results.Count; passed = 0; failed = 0; skipped = 0; other = 0 }
    $failed = @()
    $skipped = @()
    $notDone = New-Object System.Collections.Generic.List[object]
    foreach ($r in $results) {
        $outcome = $r.GetAttribute('outcome')
        if ($outcome -eq 'Passed') {
            $counts['passed']++
            $node = $r.SelectSingleNode('t:Output/t:StdOut', $ns)
            if ($null -ne $node) {
                $line = Get-TestWorkLine $node.InnerText
                if ($null -ne $line) { $notDone.Add([pscustomobject]@{ name = $r.GetAttribute('testName'); kind = $line.Kind; said = $line.Said }) }
            }
        }
        elseif ($outcome -eq 'Failed') {
            $counts['failed']++
            $message = ''
            $node = $r.SelectSingleNode('t:Output/t:ErrorInfo/t:Message', $ns)
            if ($null -ne $node) { $message = (($node.InnerText -split "`r?`n") | Where-Object { $_.Trim() } | Select-Object -First 1) }
            $failed += [pscustomobject]@{ name = $r.GetAttribute('testName'); message = [string]$message }
        }
        elseif ($outcome -eq 'NotExecuted') { $counts['skipped']++; $skipped += $r.GetAttribute('testName') }
        else { $counts['other']++; $failed += [pscustomobject]@{ name = $r.GetAttribute('testName'); message = "outcome $outcome" } }
    }
    $counters = $doc.SelectSingleNode('//t:ResultSummary/t:Counters', $ns)
    $declared = $null
    if ($null -ne $counters) {
        $declared = [ordered]@{
            total       = [int]$counters.GetAttribute('total')
            passed      = [int]$counters.GetAttribute('passed')
            failed      = [int]$counters.GetAttribute('failed')
            notExecuted = [int]$counters.GetAttribute('notExecuted')
        }
    }
    return [pscustomobject]@{ Counts = $counts; Declared = $declared; Failed = $failed; Skipped = $skipped; NotDone = $notDone.ToArray() }
}

# Several TRX files as one result, such as the two halves of the suite on the build VM: the counts summed, and each test
# named with the label of its file when that has one. Declared is summed when every file has it, else $null.
function Merge-TrxResults {
    param([object[]] $Files) # each: Label, Result (ConvertFrom-TrxText's)
    $counts = [ordered]@{ total = 0; passed = 0; failed = 0; skipped = 0; other = 0 }
    $declared = [ordered]@{ total = 0; passed = 0; failed = 0; notExecuted = 0 }
    $allDeclared = @($Files).Count -gt 0
    $failed = @()
    $skipped = @()
    $notDone = New-Object System.Collections.Generic.List[object]
    foreach ($f in @($Files)) {
        $from = ''
        if ($f.Label) { $from = "[$($f.Label)] " }
        foreach ($k in @($counts.Keys)) { $counts[$k] += [int]$f.Result.Counts[$k] }
        if ($null -eq $f.Result.Declared) { $allDeclared = $false }
        else { foreach ($k in @($declared.Keys)) { $declared[$k] += [int]$f.Result.Declared[$k] } }
        foreach ($x in @($f.Result.Failed)) { $failed += [pscustomobject]@{ name = "$from$($x.name)"; message = $x.message } }
        foreach ($s in @($f.Result.Skipped)) { $skipped += "$from$s" }
        foreach ($d in @($f.Result.NotDone)) { if ($null -ne $d) { $notDone.Add([pscustomobject]@{ name = "$from$($d.name)"; kind = $d.kind; said = $d.said }) } }
    }
    if (-not $allDeclared) { $declared = $null }
    return [pscustomobject]@{ Counts = $counts; Declared = $declared; Failed = $failed; Skipped = $skipped; NotDone = $notDone.ToArray() }
}

# What a caller may do with a test VM that has this lease, as Set-TestbedLease.ps1 writes it: 'free' when there is none, it
# has expired or its end cannot be read; 'ours' when its reason is exactly the caller's and this process took it, or no
# process stands for its holder; 'gone' when the process that took it has ended, so that it may be taken over; else
# 'theirs', which is never taken over. A reason alone does not make a lease the caller's: two checkouts can give two runs
# one run id, and so one reason. $IsAlive says whether a holder's process runs (Test-TestbedTicketAlive in
# Testbed/host/TestbedPool.ps1). Without it every holder counts as alive.
function Get-LeaseDecision {
    param([object] $Lease, [string] $Reason, [long] $NowUnix, [scriptblock] $IsAlive = $null, [string] $ComputerName = $env:COMPUTERNAME)
    if ($null -eq $Lease) { return 'free' }
    $expires = 0L
    try { $expires = [long]$Lease.expiresUnix } catch { return 'free' }
    if ($expires -le $NowUnix) { return 'free' }
    $holder = Get-LeaseHolderState -Lease $Lease -ComputerName $ComputerName -IsAlive $IsAlive
    if (([string]$Lease.reason) -ceq $Reason -and ($holder -eq 'byHand' -or $holder -eq 'noProcess' -or ($holder -eq 'alive' -and [int]$Lease.holderPid -eq $PID))) { return 'ours' }
    if ($holder -eq 'gone') { return 'gone' }
    return 'theirs'
}

# Who holds a live lease: 'byHand', taken from a prompt, so that no process stands for its holder and only its end or a
# release ends it; 'noProcess', it names none; 'elsewhere', a process of another computer, which this one cannot ask about;
# 'alive' or 'gone', by $IsAlive. Without $IsAlive a process counts as alive.
function Get-LeaseHolderState {
    param([object] $Lease, [string] $ComputerName, [scriptblock] $IsAlive)
    if ($Lease.byHand -eq $true) { return 'byHand' }
    $holderPid = 0
    [void][int]::TryParse([string]$Lease.holderPid, [ref]$holderPid)
    if ($holderPid -le 0) { return 'noProcess' }
    $holderHost = [string]$Lease.holderHost
    if ($holderHost -and -not [string]::Equals($holderHost, $ComputerName, [System.StringComparison]::OrdinalIgnoreCase)) { return 'elsewhere' }
    if ($null -eq $IsAlive) { return 'alive' }
    if (& $IsAlive ([pscustomobject]@{ pid = $holderPid; processStartUnix = $Lease.holderStartUnix })) { return 'alive' }
    return 'gone'
}

# The exit code of work on a guest, from the line 'RUN-REGISTER-EXIT: <code>' that the runner writes after its call of
# Register-InteractiveTask.ps1. $null when there is no such line.
function Get-TaskExit([string] $Text) {
    $m = [regex]::Match($Text, 'RUN-REGISTER-EXIT: (-?\d+)')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    return $null
}

# What a VM's heartbeat reads, in the words of Get-VMIntegrationService (OK, No Contact, Lost Communication), or 'absent'
# when the VM has no heartbeat service. To wait for OK, use Test-TestbedHeartbeat in Testbed/host/TestbedPool.ps1: one small
# query instead of the 23 WMI operations this costs.
function Get-VmHeartbeatStatus([string] $VMName) {
    $hb = Get-VMIntegrationService -VMName $VMName -Name 'Heartbeat' -ErrorAction SilentlyContinue
    if (-not $hb) { return 'absent' }
    return [string]$hb.PrimaryStatusDescription
}

# Whether a session is a test guest's: one of -Users is logged on, and the computer name starts with -Prefix. A guest gets
# both from its answer file (Testbed/host/New-AnswerFile.ps1). An empty prefix matches nothing.
function Test-GuestIdentity {
    param([string] $UserName, [string] $ComputerName, [string[]] $Users, [string] $Prefix)
    $userOk = $false
    foreach ($u in $Users) { if ($UserName -eq $u) { $userOk = $true } }
    $machineOk = [bool]($Prefix -and $ComputerName -and $ComputerName.StartsWith($Prefix, [System.StringComparison]::OrdinalIgnoreCase))
    return ($userOk -and $machineOk)
}

# The guest guard: returns on a test guest, else throws a refusal that says who is logged on where, and -Why. It goes by the
# script's own $ExpectedUser and $ExpectedComputerNamePrefix, and by 'OAI-' in a script without the second: every guest is
# named so. Every guest script that writes has to call it before its first write, which
# Tools/Checks/check-testbed-references.ps1 checks. No switch turns it off. For a guest with another user, name that user;
# a wider default would be no guard.
function Assert-TestbedGuestIdentity {
    param([string] $Why = 'This script changes Outlook or Windows on the machine it runs on. On a PC that somebody uses, that would be a real profile with real mail.')
    $users = @($script:ExpectedUser)
    $prefix = $script:ExpectedComputerNamePrefix
    if ($null -eq $prefix) { $prefix = 'OAI-' }
    if (Test-GuestIdentity -UserName $env:USERNAME -ComputerName $env:COMPUTERNAME -Users $users -Prefix $prefix) { return }
    throw ("REFUSING TO RUN.`n`n  logged on as : '{0}'          (allowed: {1})`n  computer name: '{2}'      (must start with: '{3}')`n`n{4}" -f $env:USERNAME, ($users -join ', '), $env:COMPUTERNAME, $prefix, $Why)
}

# ---- Attaching to Outlook.

# Whether an OUTLOOK.EXE runs in this process's own session. The Running Object Table cannot say: an Outlook that has not
# lost the focus yet is not in it.
function Test-OutlookInThisSession {
    $session = (Get-Process -Id $PID).SessionId
    return (@(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session }).Count -gt 0)
}

# The Application object of the Outlook that already runs in this process's own session. It starts none.
# First through the Running Object Table. Office registers there only after its window has first lost the focus
# (MK_E_UNAVAILABLE before that), and PowerShell 7 has no GetActiveObject, so then through the class factory: Outlook runs as
# one instance, and its class gives the running one. The factory would start an Outlook when none runs, so an OUTLOOK.EXE has
# to be seen in this session first.
# Returns App ($null when it did not attach), Via ('RunningObjectTable' or 'ClassFactory'), Running
# (whether an OUTLOOK.EXE runs in this session) and Why, what stopped it, or $null.
function Connect-RunningOutlook {
    if (-not (Test-OutlookInThisSession)) {
        return [pscustomobject]@{ App = $null; Via = $null; Running = $false; Why = "no OUTLOOK.EXE runs in this session ($((Get-Process -Id $PID).SessionId)), and none is started" }
    }
    $rot = ''
    try { return [pscustomobject]@{ App = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application'); Via = 'RunningObjectTable'; Running = $true; Why = $null } }
    catch { $rot = $_.Exception.Message }
    try { return [pscustomobject]@{ App = (New-Object -ComObject Outlook.Application); Via = 'ClassFactory'; Running = $true; Why = $null } }
    catch { return [pscustomobject]@{ App = $null; Via = $null; Running = $true; Why = "neither the Running Object Table ($rot) nor the class factory ($($_.Exception.Message)) gave the running Outlook" } }
}

# Both functions above as text, for a process or a job that has no file to dot-source them from: a helper that is started
# with -EncodedCommand puts its own lines after this text. Such a helper gives Outlook the commands that open a modal dialog,
# because they return only when the dialog closes.
function Get-RunningOutlookAttachText {
    return "function Test-OutlookInThisSession {`n" + ${function:Test-OutlookInThisSession} + "`n}`nfunction Connect-RunningOutlook {`n" + ${function:Connect-RunningOutlook} + "`n}`n"
}

# ---- The window calls of OutlookAI.Core, for the scripts that look at windows.

# The text of NativeWindows.cs from OutlookAI.Core (EnumWindows, GetClassNameW and the rest; C# 5, its usings inside its
# namespace), for a script to compile after a C# source of its own in one Add-Type. On a guest it is staged beside the
# scripts; check-pinned-constants.ps1 holds every way of staging to that. A process can compile it only once: a second
# Add-Type of another source that carries it fails with TYPE_ALREADY_EXISTS. So each script compiles it only when its own
# type is not there yet, and no two of them run in one process.
function Get-NativeWindowsSource {
    foreach ($candidate in @((Join-Path $PSScriptRoot 'NativeWindows.cs'), (Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.Core.AddIn\NativeWindows.cs'))) {
        if (Test-Path -LiteralPath $candidate) { return [System.IO.File]::ReadAllText($candidate) }
    }
    throw "NativeWindows.cs is neither beside $PSScriptRoot nor in this checkout's McpServer\OutlookAI.Core.AddIn: stage it with the guest scripts, as Invoke-LiveTierOnGuest.ps1 does."
}

# The SHA-256 of a text's UTF-8 bytes, in lower case.
function Get-TextSha256([string] $Text) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return (($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text)) | ForEach-Object { $_.ToString('x2') }) -join '') }
    finally { $sha.Dispose() }
}

# The source of one C# type as one text: <Type>.cs and every <Type>.*.cs beside it. A script that looks for
# something in the product's or the tests' source asks here for the type's main file, so that a type can be divided
# over more files. Throws when there is none: a check that reads nothing proves nothing.
function Get-TypeSource([string] $MainFile) {
    $name = [System.IO.Path]::GetFileNameWithoutExtension($MainFile)
    $files = @()
    if (Test-Path -LiteralPath (Split-Path -Parent $MainFile)) {
        $files = @(Get-ChildItem -LiteralPath (Split-Path -Parent $MainFile) -Filter '*.cs' -File |
                Where-Object { $_.Name.Split('.')[0] -ceq $name } | Sort-Object { $_.Name -cne "$name.cs" }, Name)
    }
    if ($files.Count -eq 0) { throw "there is no source of ${name}: no $MainFile and no $name.*.cs beside it." }
    return (@($files | ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) }) -join "`n")
}

# The whole screen as a PNG file, taken by a process in the session that shows it. Throws when the session shows none. It
# calls nothing else of this file, because the live runner sends its text to a guest whose copy of this file may be older.
function Save-ScreenPicture([string] $Path) {
    Add-Type -AssemblyName System.Drawing, System.Windows.Forms
    $b = New-Object System.Drawing.Rectangle([System.Drawing.Point]::Empty, [System.Windows.Forms.SystemInformation]::PrimaryMonitorSize)
    $bmp = New-Object System.Drawing.Bitmap($b.Width, $b.Height)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try { $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size); $bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png) }
    finally { $g.Dispose(); $bmp.Dispose() }
}

# ---- For the self-tests.

# A value as a self-test prints and compares it: '<null>' for $null, an array as [a, b], and anything else as its string, so
# that $null, '' and an empty array never read alike.
function ConvertTo-SelfTestText {
    param($Value)

    if ($null -eq $Value) { return '<null>' }
    if ($Value -is [System.Array]) {
        $parts = @()
        foreach ($item in $Value) { $parts += (ConvertTo-SelfTestText $item) }
        return '[' + ($parts -join ', ') + ']'
    }
    return [string] $Value
}

# The assertions. A self-test calls Start-SelfTest, then Assert-SelfTestEqual, Assert-SelfTestTrue and
# Assert-SelfTestThrows, and exits with what Complete-SelfTest returns. The tally is in the calling script's scope. What the
# three decide stands in the three Get-SelfTest...Mismatch functions, which count nothing, so that the self-test of
# Tools/Install-GitHooks.ps1 can check them.

# The type of a value, or of an item of an array, whose text does not show what it holds (a dictionary, a list that is no
# array, an XML node): two different ones would read alike. $null when every value reads as what it is.
function Get-SelfTestUnreadableType {
    param($Value)

    if ($null -eq $Value -or $Value -is [string]) { return $null }
    if ($Value -is [System.Array]) {
        foreach ($item in $Value) {
            $type = Get-SelfTestUnreadableType $item
            if ($null -ne $type) { return $type }
        }
        return $null
    }
    if ($Value -is [System.Collections.IEnumerable]) { return $Value.GetType().ToString() }
    return $null
}

# Whether two values are the same: both $null, two arrays of one length with the same items, or two scalars with the same
# text. So $null, '' and an empty array differ, and an array of one item is not that item. Compared character for character:
# -ceq compares as a language does and takes 'ab' with a soft hyphen in it for 'ab'. A scalar counts by its text, so 3 and
# '3' are the same, and so are $true and 'True'.
function Test-SelfTestSame {
    param($Expected, $Actual)

    if ($null -eq $Expected -or $null -eq $Actual) { return ($null -eq $Expected -and $null -eq $Actual) }
    $expectedIsArray = $Expected -is [System.Array]
    $actualIsArray = $Actual -is [System.Array]
    if ($expectedIsArray -or $actualIsArray) {
        if (-not ($expectedIsArray -and $actualIsArray) -or $Expected.Length -ne $Actual.Length) { return $false }
        for ($i = 0; $i -lt $Expected.Length; $i++) {
            if (-not (Test-SelfTestSame $Expected[$i] $Actual[$i])) { return $false }
        }
        return $true
    }
    return [string]::Equals([string] $Expected, [string] $Actual, [System.StringComparison]::Ordinal)
}

# $null when two values are the same, else how they differ. A value whose text does not show what it holds is not compared:
# the assertion has to name its items or its count.
function Get-SelfTestMismatch {
    param($Expected, $Actual)

    $type = Get-SelfTestUnreadableType $Expected
    if ($null -ne $type) { return "the expected value holds a $type, whose text does not show what it holds: compare its items, or its count" }
    $type = Get-SelfTestUnreadableType $Actual
    if ($null -ne $type) { return "the actual value holds a $type, whose text does not show what it holds: compare its items, or its count" }
    if (Test-SelfTestSame $Expected $Actual) { return $null }

    $expectedText = ConvertTo-SelfTestText $Expected
    $actualText = ConvertTo-SelfTestText $Actual
    if ($expectedText -eq '') { $expectedText = "''" }
    if ($actualText -eq '') { $actualText = "''" }
    $mismatch = "expected $expectedText, got $actualText"
    if ([string]::Equals($expectedText, $actualText, [System.StringComparison]::Ordinal)) {
        $mismatch += ' - written alike, but not the same value: $null, a string and an array never are, and an array is compared item by item'
    }
    return $mismatch
}

# $null for a [bool] $true, else why not. Anything that is no [bool] fails, so that a string or an array never counts as true.
function Get-SelfTestConditionMismatch {
    param($Condition)

    if ($Condition -is [bool]) {
        if ($Condition) { return $null }
        return 'expected True, got False'
    }
    $kind = 'nothing'
    if ($null -ne $Condition) { $kind = 'a ' + $Condition.GetType().ToString() }
    return "expected True, got $kind, which is no bool: a condition is a comparison or a test that gives one"
}

# $null when a script block throws and its message holds $Needle character for character (any message when $Needle is empty),
# else why not.
function Get-SelfTestRefusalMismatch {
    param([scriptblock] $Block, [string] $Needle)

    $message = $null
    try { & $Block | Out-Null } catch { $message = $_.Exception.Message }
    $wanted = 'a refusal'
    if ($Needle) { $wanted = "a refusal containing [$Needle]" }
    if ($null -eq $message) { return "expected $wanted, got none" }
    if ($Needle -and -not $message.Contains($Needle)) { return "expected $wanted, got [$message]" }
    return $null
}

# One function of a script, to dot-source, for a self-test that calls what stands below the point where its script stops.
function Get-ScriptFunction([string] $Path, [string] $Name) {
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref] $null, [ref] $null)
    $found = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true))
    if ($found.Count -ne 1) { throw "$Path defines $($found.Count) functions named $Name, not one" }
    return [scriptblock]::Create($found[0].Extent.Text)
}

function Start-SelfTest {
    $script:SelfTestChecks = 0
    $script:SelfTestFailures = @()
}

# Counts one assertion and prints it: OK when $Mismatch is $null, else FAIL with it.
function Write-SelfTestResult {
    param([string] $What, $Mismatch)

    $script:SelfTestChecks++
    if ($null -eq $Mismatch) {
        Write-Host ('  OK   {0}' -f $What)
        return
    }
    $script:SelfTestFailures += "$What : $Mismatch"
    Write-Host ('  FAIL {0} - {1}' -f $What, $Mismatch)
}

function Assert-SelfTestEqual {
    param([string] $What, $Expected, $Actual)
    Write-SelfTestResult $What (Get-SelfTestMismatch $Expected $Actual)
}

function Assert-SelfTestTrue {
    param([string] $What, $Condition)
    Write-SelfTestResult $What (Get-SelfTestConditionMismatch $Condition)
}

# $Block has to throw, with $Needle in its message.
function Assert-SelfTestThrows {
    param([string] $What, [scriptblock] $Block, [string] $Needle)
    Write-SelfTestResult $What (Get-SelfTestRefusalMismatch $Block $Needle)
}

# Ends a self-test: prints the tally with -Note after it, and every failure again. Returns 0 when every assertion held, and 1
# when one did not, when none ran or when the tally was never started, because then nothing was proved.
function Complete-SelfTest {
    param([string] $Note)

    $failures = @()
    if ($null -ne $script:SelfTestFailures) { $failures = @($script:SelfTestFailures) }
    $checks = 0
    if ($null -ne $script:SelfTestChecks) { $checks = [int] $script:SelfTestChecks }
    if ($null -eq $script:SelfTestChecks) { $failures += 'the self-test never started its tally (Start-SelfTest)' }
    elseif ($checks -eq 0) { $failures += 'no assertion ran' }

    $line = '{0} assertion(s), {1} failure(s)' -f $checks, $failures.Count
    if ($Note) { $line += '; ' + $Note }
    Write-Host ''
    Write-Host ($line + '.')
    foreach ($failure in $failures) { Write-Host ('  FAILED: {0}' -f $failure) }
    if ($failures.Count -gt 0) { return 1 }
    return 0
}

# ---- For the scripts that make or read Outlook profiles.

# The key that holds a user's Outlook settings and profiles. Every Outlook that OutlookAI supports uses 16.0, and no later
# version comes. Throws when the key is not there, because nothing would read what a script wrote.
function Get-OutlookKeyPath {
    $path = 'HKCU:\Software\Microsoft\Office\16.0\Outlook'
    if (-not (Test-Path -LiteralPath $path)) {
        throw "REFUSING: there is no $path. Classic Outlook is not installed, or this user has never started it."
    }
    return $path
}

# The names of the profiles: the subkeys of <hive>\Profiles.
function Get-OutlookProfileName {
    param([string] $ProfilesKeyPath)

    if (-not (Test-Path -LiteralPath $ProfilesKeyPath)) { return , @() }
    $names = @(Get-ChildItem -LiteralPath $ProfilesKeyPath -ErrorAction SilentlyContinue |
            ForEach-Object { $_.PSChildName })
    return , $names
}

# The text of a .prf made from a template: every {{PLACE}} filled with its value. One that stays open is refused, because
# Outlook would take it for a value. ASCII and CRLF, without a byte order mark: the form Outlook is known to import.
function Get-FilledPrf {
    param([string] $Template, [hashtable] $Values)

    $text = $Template
    foreach ($k in $Values.Keys) { $text = $text.Replace($k, [string]$Values[$k]) }
    $open = @([regex]::Matches($text, '\{\{[A-Z0-9_]+\}\}') | ForEach-Object { $_.Value } | Sort-Object -Unique)
    if ($open.Count -gt 0) { throw "The .prf template has places that no value was given for: $($open -join ', ')" }
    if ($text -match '[^\x00-\x7F]') { throw 'The .prf would hold text that is not ASCII.' }
    return (($text -replace "`r`n", "`n") -replace "`n", "`r`n")
}

# The ProfileName= in the text of a .prf. Outlook reads it from the [General] section, so only that one counts, and the first
# there wins. $null when there is none.
function Get-PrfProfileName {
    param([string] $Text)

    if ([string]::IsNullOrEmpty($Text)) { return $null }
    $section = ''
    foreach ($raw in ($Text -split "`r?`n")) {
        $line = $raw.Trim()
        if ($line.StartsWith(';')) { continue }
        if ($line.StartsWith('[') -and $line.EndsWith(']')) {
            $section = $line.Substring(1, $line.Length - 2).Trim()
            continue
        }
        if ($section -eq 'General' -and $line.StartsWith('ProfileName=', [System.StringComparison]::OrdinalIgnoreCase)) {
            $value = $line.Substring('ProfileName='.Length).Trim()
            if ($value.Length -gt 0) { return $value }
            return $null
        }
    }
    return $null
}

# What -Verify of New-OutlookProfile.ps1 and New-TierProfile.ps1 does about ImportPRF. Pure: the script gathers five facts and
# acts on the answer.
#
# Outlook reads ImportPRF when it starts. Both .prf files say OverwriteProfile=Yes, so a value that is left behind makes a
# later start build the profile again, and that detaches every store that was attached or filled since. Taken away before
# Outlook has read it, the import never happens, without a word.
#
# Two facts tell those apart. Outlook removes ImportPRF by itself within 5 s of the start that imports it, so a value that is
# still set was not acted on. And Outlook ignores ImportPRF while First-Run or FirstRun exists; -Execute deletes both, and
# Outlook writes First-Run back once a start has finished its first run (a start that stops at the account wizard does not).
#
#   NotSet       ImportPRF is not there.
#   Clear        It names this profile's .prf, the profile exists and First-Run is back: the import is done, and what is left
#                is the danger of a second one. The only case in which the value is removed.
#   KeepPending  It names this profile's .prf and First-Run is not back: Outlook has not started since -Execute, and -Verify
#                came too early.
#   KeepFailed   It names this profile's .prf, First-Run is back and the profile is not there: the import did not take. Left
#                as evidence; Outlook ignores it while First-Run exists.
#   KeepOther    It names another profile's .prf, or a file whose profile name cannot be read: that import may still be to
#                come. Build-Corpus.ps1 refuses while ImportPRF is set.
function Resolve-ImportPrfClearance {
    param(
        [string] $ImportPrfValue,
        [string] $PrfProfileName,
        [Parameter(Mandatory = $true)] [string] $ProfileName,
        [bool] $ProfileExists,
        [bool] $FirstRunPresent
    )

    if ([string]::IsNullOrEmpty($ImportPrfValue)) {
        return [pscustomobject]@{
            Decision = 'NotSet'
            Message  = 'ImportPRF is not set, so no Outlook start can re-import. (Outlook removes it itself once it has imported the file.)'
        }
    }

    if ([string]::IsNullOrEmpty($PrfProfileName) -or $PrfProfileName -ne $ProfileName) {
        $whose = "a file whose profile name could not be read"
        if (-not [string]::IsNullOrEmpty($PrfProfileName)) { $whose = "the .prf for profile '$PrfProfileName'" }
        return [pscustomobject]@{
            Decision = 'KeepOther'
            Message  = "ImportPRF is set to '$ImportPrfValue' - $whose, not '$ProfileName'. Left alone: another import may still be pending, and removing the value would cancel it without a word. Build-Corpus.ps1 refuses to build while ImportPRF is set. To remove it anyway: .\New-OutlookProfile.ps1 -ClearImportPrf -Execute"
        }
    }

    if (-not $FirstRunPresent) {
        return [pscustomobject]@{
            Decision = 'KeepPending'
            Message  = "ImportPRF still names this profile's .prf and neither First-Run nor FirstRun is back, so Outlook has NOT started since -Execute - the import has not happened yet. Removing the value now would cancel it, so it is left in place. Start Outlook once, let it settle, and run -Verify again."
        }
    }

    if (-not $ProfileExists) {
        return [pscustomobject]@{
            Decision = 'KeepFailed'
            Message  = "ImportPRF still names this profile's .prf, Outlook HAS started since -Execute (First-Run is back), and there is no profile named '$ProfileName': the import did not take. Left in place as evidence; while First-Run exists Outlook does not act on it."
        }
    }

    return [pscustomobject]@{
        Decision = 'Clear'
        Message  = "ImportPRF still names this profile's .prf after the import has run. Removing it: left in place, it is a rebuild waiting for the next start that finds First-Run gone - and a rebuild detaches whatever was attached or filled since."
    }
}

# Whether one entry of a profile's account-manager key is a mail account. Outlook lists every MAPI service there and wraps
# data files and address books under one CLSID ({ED475414-...}); a POP3 account is {ED475411-...}. Only a wrapper of a data
# file or an address book is left out. Anything else counts, such as Exchange or an unreadable entry, so that a shape nobody
# knows refuses. The service names are those that the .prf files beside this script map.
function Test-IsMailAccountEntry {
    param([string] $Clsid, [string] $ServiceName)

    if ($Clsid -eq '{ED475414-B0D6-11D2-8C3B-00104B2A6676}' -and @('MSUPST MS', 'MSPST MS', 'CONTAB', 'EMABLT', 'MSPST AB') -contains $ServiceName) { return $false }
    return $true
}

# ---- The add-in's VSTO trust and its payload: for Install-OutlookAIAddIn.ps1, Tools/Switch-AddInBuild.ps1 and
# Testbed/host/Publish-AddInPayload.ps1.

# The address under which the VSTO runtime keeps a trust entry, from the registered Manifest value: without "|vstolocal",
# with forward slashes and file:/// in front. Spaces stay as they are, as the runtime writes them.
function ConvertTo-InclusionUrl {
    param([string] $ManifestValue)
    if (-not $ManifestValue) { return $null }
    $v = $ManifestValue.Trim()
    $bar = $v.IndexOf('|')
    if ($bar -ge 0) { $v = $v.Substring(0, $bar) }
    if ($v.StartsWith('file:///', [System.StringComparison]::OrdinalIgnoreCase)) { $v = $v.Substring(8) }
    elseif ($v.StartsWith('file://', [System.StringComparison]::OrdinalIgnoreCase)) { $v = $v.Substring(7) }
    $v = $v.Replace('\', '/')
    return 'file:///' + $v
}

# The runtime compares entries as URIs, and for a path on a drive that ignores case.
function Test-SameInclusionUrl {
    param([string] $A, [string] $B)
    $x = ConvertTo-InclusionUrl $A
    $y = ConvertTo-InclusionUrl $B
    if (-not $x -or -not $y) { return $false }
    return [string]::Equals($x, $y, [System.StringComparison]::OrdinalIgnoreCase)
}

# A key as the <RSAKeyValue> string a trust entry's PublicKey holds, from its two base64 numbers.
function ConvertTo-RsaKeyValueXml {
    param([Parameter(Mandatory = $true)] [string] $ModulusBase64, [Parameter(Mandatory = $true)] [string] $ExponentBase64)
    $m = ($ModulusBase64 -replace '\s', '')
    $e = ($ExponentBase64 -replace '\s', '')
    return "<RSAKeyValue><Modulus>$m</Modulus><Exponent>$e</Exponent></RSAKeyValue>"
}

# The key that a signed manifest (.vsto or .dll.manifest) is signed with, as the <RSAKeyValue> string a trust entry holds.
# Throws when the manifest names two different keys.
function Get-ManifestSigningKeyXml {
    param([Parameter(Mandatory = $true)] [string] $ManifestXml)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($ManifestXml)
    $nodes = $doc.SelectNodes("//*[local-name()='RSAKeyValue']")
    if ($null -eq $nodes -or $nodes.Count -eq 0) { throw 'The manifest carries no RSAKeyValue - it is not signed.' }
    $keys = @()
    foreach ($n in $nodes) {
        $mod = $n.SelectSingleNode("*[local-name()='Modulus']")
        $exp = $n.SelectSingleNode("*[local-name()='Exponent']")
        if ($null -eq $mod -or $null -eq $exp) { throw 'An RSAKeyValue in the manifest has no Modulus or no Exponent.' }
        $keys += (ConvertTo-RsaKeyValueXml -ModulusBase64 $mod.InnerText -ExponentBase64 $exp.InnerText)
    }
    $distinct = @($keys | Sort-Object -Unique)
    if ($distinct.Count -ne 1) { throw "The manifest is signed with $($distinct.Count) different keys; expected one." }
    return $distinct[0]
}

# A key as two hex strings without leading zero bytes, so that two keys compare by their numbers, as the VSTO runtime does.
function ConvertFrom-RsaKeyXml {
    param([string] $Xml)
    if (-not $Xml) { throw 'empty key' }
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($Xml)
    $mod = $doc.SelectSingleNode("//*[local-name()='Modulus']")
    $exp = $doc.SelectSingleNode("//*[local-name()='Exponent']")
    if ($null -eq $mod -or $null -eq $exp) { throw 'not an RSAKeyValue: Modulus or Exponent missing' }
    $out = @{}
    foreach ($pair in @(@('Modulus', $mod.InnerText), @('Exponent', $exp.InnerText))) {
        $bytes = [Convert]::FromBase64String(($pair[1] -replace '\s', ''))
        $start = 0
        while ($start -lt ($bytes.Length - 1) -and $bytes[$start] -eq 0) { $start++ }
        $hex = New-Object System.Text.StringBuilder
        for ($i = $start; $i -lt $bytes.Length; $i++) { [void]$hex.Append($bytes[$i].ToString('X2')) }
        $out[$pair[0]] = $hex.ToString()
    }
    return $out
}

# Whether two <RSAKeyValue> strings are the same key; a string that is not one is no key at all.
function Test-SameRsaKey {
    param([string] $A, [string] $B)
    try {
        $x = ConvertFrom-RsaKeyXml $A
        $y = ConvertFrom-RsaKeyXml $B
        return ($x.Modulus -eq $y.Modulus -and $x.Exponent -eq $y.Exponent)
    }
    catch {
        return $false
    }
}

# Every VSTO trust entry under HKCU\<InclusionKey>. Only reads; none when the key is not there.
function Get-InclusionEntries {
    param([string] $InclusionKey)
    $entries = @()
    $root = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($InclusionKey, $false)
    if ($null -eq $root) { return $entries }
    try {
        foreach ($name in $root.GetSubKeyNames()) {
            $k = $root.OpenSubKey($name, $false)
            if ($null -eq $k) { continue }
            try { $entries += [pscustomobject]@{ Name = $name; Url = [string]$k.GetValue('Url'); PublicKey = [string]$k.GetValue('PublicKey') } }
            finally { $k.Close() }
        }
    }
    finally { $root.Close() }
    return $entries
}

# Outlook's list of add-ins that it switched off holds UTF-16 blobs with the add-in's path or name.
function Test-DisabledItemsMention {
    param([object[]] $Blobs)
    foreach ($b in @($Blobs)) {
        if ($null -eq $b) { continue }
        $text = [System.Text.Encoding]::Unicode.GetString([byte[]]$b)
        if ($text.ToLowerInvariant().Contains('outlookai')) { return $true }
    }
    return $false
}

# The payload manifest's text forms: an upper-case SHA-256, a full lower-case commit id, and a
# four-part version with every part 0 to 65535.
function Test-Sha256Text { param([string] $Value) return [bool]($Value -match '^[0-9A-F]{64}$') }
function Test-CommitText { param([string] $Value) return [bool]($Value -match '^[0-9a-f]{40}$') }
function Test-FourPartVersion {
    param([string] $Value)
    if (-not $Value) { return $false }
    if ($Value -notmatch '^\d{1,5}\.\d{1,5}\.\d{1,5}\.\d{1,5}$') { return $false }
    foreach ($part in $Value.Split('.')) { if ([int]$part -gt 65535) { return $false } }
    return $true
}

# What is wrong with an add-in payload manifest (addin-payload.json), as a list; empty when it is whole. Its writer,
# Publish-AddInPayload.ps1, also gives the SHA-256 of the VSTO runtime and the contract files, and then those have to be in
# it. The guest's installer gives neither: it compares the contract files itself and reports a difference as a finding.
function Test-PayloadManifestShape {
    param($Manifest, [string] $VstoRuntimeSha256, [string[]] $ContractFiles)
    $problems = @()
    if ($null -eq $Manifest) { return @('no manifest at all') }
    if (-not (Test-CommitText ([string]$Manifest.commit))) { $problems += 'commit: not a 40-character lower-case hex id' }
    if (-not (Test-FourPartVersion ([string]$Manifest.version))) { $problems += 'version: not a four-part version' }
    if ($null -eq $Manifest.installer -or -not $Manifest.installer.file) { $problems += 'installer.file: missing' }
    elseif (-not (Test-Sha256Text ([string]$Manifest.installer.sha256))) { $problems += 'installer.sha256: not an upper-case SHA-256' }
    foreach ($f in @('OutlookAI.dll', 'OutlookAI.vsto', 'OutlookAI.dll.manifest')) {
        if ($null -eq $Manifest.addin -or -not (Test-Sha256Text ([string]$Manifest.addin.$f))) { $problems += "addin.${f}: not an upper-case SHA-256" }
    }
    if ($null -eq $Manifest.signing -or -not ([string]$Manifest.signing.publicKeyXml).StartsWith('<RSAKeyValue><Modulus>')) {
        $problems += 'signing.publicKeyXml: not an <RSAKeyValue> string'
    }
    if ($VstoRuntimeSha256 -and ($null -eq $Manifest.vstoRuntime -or ([string]$Manifest.vstoRuntime.sha256) -ne $VstoRuntimeSha256)) {
        $problems += 'vstoRuntime.sha256: not the pinned redistributable'
    }
    foreach ($rel in @($ContractFiles | Where-Object { $_ })) {
        if ($null -eq $Manifest.contract -or -not (Test-Sha256Text ([string]$Manifest.contract.$rel))) { $problems += "contract.${rel}: not an upper-case SHA-256" }
    }
    return $problems
}
