# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

<#
.SYNOPSIS
    Runs a script in the guest's interactive session and brings its output and exit code back. Everything that touches
    Outlook on a guest goes this way.

.DESCRIPTION
    Runs on a test guest, under Windows PowerShell 5.1. It needs ScriptHelpers.ps1 beside it.

    The host reaches a guest with PowerShell Direct (Invoke-Command -VMName), which lands in session 0. Outlook never finishes
    starting there, and a call hangs until something times out. A scheduled task with LogonType Interactive runs in the
    session of the user who is logged on, where Outlook works. What a task writes does not come back to whoever started it,
    so the work goes through files:

        <JobRoot>\<jobId>\cmd.ps1     what the task runs: it runs the script of -ScriptPath, or work.ps1
        <JobRoot>\<jobId>\work.ps1    the text of -Script, as a script of its own
        <JobRoot>\<jobId>\out.txt     everything the work wrote, stdout and stderr together
        <JobRoot>\<jobId>\exit.txt    the exit code, written last: the work has ended when this file exists

    The exit code is the work's own "exit N"; 1 when it ended on an error or does not parse; else that of the last native
    program it ran; else 0. This script ends with that code, or with 3 when exit.txt did not come within -TimeoutSeconds.
    The work may then still be running.

    The run level matters. Outlook that runs elevated does not use Windows Search, so nothing it holds is ever indexed, and
    COM does not connect programs that run at different levels. So everything that starts or talks to Outlook runs at
    -RunLevel Limited, as the live tests do (Testbed/README.md section 4c), and an installer at Highest. Work at Limited that
    finds itself elevated all the same, with UAC off for one, runs nothing and ends with 4. When an Outlook already runs at
    the other level, this script warns and says how to close it.

    No window shows on the guest's screen. Never use Start-Process -Verb RunAs for work like this: elevation takes the
    keyboard focus even when the window is hidden.

    It refuses every machine but a guest, because on another one the task would run with the rights of whoever is logged on.

.PARAMETER ScriptPath
    A .ps1 on the guest to run in session 1.

.PARAMETER Script
    Inline script text, as an alternative to -ScriptPath.

.PARAMETER TaskName
    Scheduled task name. Each call registers it anew. One call at a time has the task, from its first look to the end of its
    wait: a call that comes meanwhile refuses. So does one whose task still runs: the work of an earlier call that ended
    with 3 may be in it.

.PARAMETER JobRoot
    The folder that holds the job folders.

.PARAMETER UserId
    The user the work runs as. Default: the current one, which over PowerShell Direct is the user who is logged on.

.PARAMETER TimeoutSeconds
    How long to wait for the work to end. Building a corpus takes about 13 minutes.

.PARAMETER ExpectedUser
    Who may register the task (Assert-TestbedGuestIdentity in ScriptHelpers.ps1). Who the work runs as is -UserId.

.PARAMETER RunLevel
    Highest (the default): the work runs elevated, which installers need. Limited: it runs as a program does that a person
    starts, which Outlook and the live tests need.

.PARAMETER KeepJob
    Keep the job folder after a job that ended with 0. Any other job's folder is always kept.

.EXAMPLE
    .\Register-InteractiveTask.ps1 -RunLevel Limited -Script "& 'C:\OutlookAI-Q5\Set-DefaultOutlookProfile.ps1' -ListOnly"
    .\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 7200 -Script "<the live tests' lines of Testbed/README.md section 4c>"
#>
[CmdletBinding(DefaultParameterSetName = 'Path')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Path')] [string] $ScriptPath,
    [Parameter(Mandatory = $true, ParameterSetName = 'Inline')] [string] $Script,
    [string] $TaskName = 'OutlookAI-Interactive',
    [string] $JobRoot = 'C:\OutlookAI-Q5\jobs',
    [string] $UserId,
    [int]    $TimeoutSeconds = 2400,
    [string[]] $ExpectedUser = @('vmadmin'),
    [ValidateSet('Highest', 'Limited')] [string] $RunLevel = 'Highest',
    [switch] $KeepJob
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# Before the job folder, the files and the task.
Assert-TestbedGuestIdentity

if (-not $UserId) { $UserId = "$env:USERDOMAIN\$env:USERNAME" }

# COM does not connect programs at different levels, so a job that talks to an Outlook at the other level fails on every call.
# A warning and no refusal, because not every job touches Outlook.
$outlookNow = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
if ($outlookNow.Count -gt 0) {
    $workElevated = ($RunLevel -eq 'Highest')
    foreach ($o in $outlookNow) {
        $e = Get-ProcessElevation -ProcessId $o.Id
        if ($e -lt 0) {
            Write-Warning "OUTLOOK.EXE pid $($o.Id) is running and its token could not be read, so whether it is at this job's level (RunLevel $RunLevel) is unknown."
        }
        elseif (($e -eq 1) -ne $workElevated) {
            $outlookLevel = 'NOT elevated'
            if ($e -eq 1) { $outlookLevel = 'ELEVATED' }
            Write-Warning ("OUTLOOK.EXE pid {0} (session {1}) is running {2}, and this job runs at RunLevel {3}. COM does not attach across that difference: anything this job does to Outlook will fail. Close Outlook first - Testbed/host/Restart-Guest.ps1 -VMName <guest> -Execute - and the work starts its own at its own level." -f $o.Id, $o.SessionId, $outlookLevel, $RunLevel)
        }
    }
}

# Writes the job's scripts and returns its four paths. It takes everything it needs as a parameter, so that it can also be
# lifted out and run on its own where the guard above refuses.
function Write-InteractiveTaskJob {
    param(
        [Parameter(Mandatory = $true)] [string] $JobDir,
        [Parameter(Mandatory = $true)] [string] $RunLevel,
        [string] $ScriptPath,
        [string] $Script
    )

    $paths = [pscustomobject]@{
        Cmd  = (Join-Path $JobDir 'cmd.ps1')
        Work = (Join-Path $JobDir 'work.ps1')
        Out  = (Join-Path $JobDir 'out.txt')
        Exit = (Join-Path $JobDir 'exit.txt')
    }
    $outPath = $paths.Out
    $exitPath = $paths.Exit

    if ($ScriptPath) {
        if (-not (Test-Path -LiteralPath $ScriptPath)) { throw "Not found on the guest: $ScriptPath" }
        $body = "& '" + ($ScriptPath -replace "'", "''") + "'"
    }
    else {
        # As a script of its own: pasted into cmd.ps1, the text's own exit would end the wrapper with 0 in exit.txt, and a
        # text that does not parse would leave no exit.txt at all. With a byte order mark, so that Windows PowerShell 5.1 reads
        # it as UTF-8.
        [System.IO.File]::WriteAllText($paths.Work, $Script, (New-Object System.Text.UTF8Encoding($true)))
        $body = "& '" + ($paths.Work -replace "'", "''") + "'"
    }

    # For Limited only, and before the work. An elevated run would look like a normal one.
    $levelCheck = ''
    if ($RunLevel -eq 'Limited') {
        $levelCheck = @"
    `$levelPrincipal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (`$levelPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        'REFUSED: this job was registered at RunLevel Limited and its token is ELEVATED anyway, so none of the work ran. Is UAC off (EnableLUA)? An elevated Outlook never feeds Windows Search, and COM will not attach across integrity levels.' | Out-File -FilePath '$outPath' -Encoding utf8 -Append
        `$code = 4
    }
    else {
        'run level: Limited - this token is NOT elevated (read before the work ran)' | Out-File -FilePath '$outPath' -Encoding utf8 -Append
    }
"@
    }

    # The wrapper sees to three things: all output reaches out.txt, an error gives an exit code too, and exit.txt comes last.
    $wrapper = @"
`$ErrorActionPreference = 'Continue'
`$code = 0
try {
$levelCheck
    if (`$code -eq 0) {
    & {
$body
    } *>&1 | Out-File -FilePath '$outPath' -Encoding utf8 -Append
    if (`$LASTEXITCODE -ne `$null) { `$code = `$LASTEXITCODE }
    }
}
catch {
    `$code = 1
    "WRAPPER CAUGHT: `$(`$_.Exception.GetType().Name): `$(`$_.Exception.Message)" | Out-File -FilePath '$outPath' -Encoding utf8 -Append
}
finally {
    # Whole or not there: who waits for it reads it the moment it is there.
    "`$code" | Out-File -FilePath '$exitPath.new' -Encoding utf8
    Move-Item -LiteralPath '$exitPath.new' -Destination '$exitPath' -Force
}
"@
    Set-Content -LiteralPath $paths.Cmd -Value $wrapper -Encoding UTF8
    return $paths
}

# Waits until a task no longer runs, and says whether that came. A task whose work has just ended still reads Running for a
# moment.
function Wait-TaskEnd([scriptblock] $ReadState, [int] $Seconds) {
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    # ps51-native-stderr-ok: a script block that reads the task's state, no program
    while ([string](& $ReadState) -eq 'Running') {
        if ($waited.Elapsed.TotalSeconds -ge $Seconds) { return $false }
        Start-Sleep -Milliseconds 500
    }
    return $true
}

# The task is this call's alone, in every session of the guest, until it is disposed of. Without that two calls could each
# see it idle, and the second's registration would be what the first then starts. $null when another call has it for
# -Seconds. A call that ended without giving it back has no hold on it.
function Enter-TaskTurn([string] $Name, [int] $Seconds) {
    $turn = New-Object System.Threading.Mutex($false, "Global\OutlookAI-Task-$Name")
    $mine = $false
    try { $mine = $turn.WaitOne($Seconds * 1000) } catch [System.Threading.AbandonedMutexException] { $mine = $true }
    if ($mine) { return $turn }
    $turn.Dispose()
    return $null
}

# The exit code exit.txt holds. Anything else in it is no answer, and a call without an answer is never taken for a 0.
function Read-TaskExit([string] $Path) {
    $text = ([string](Get-Content -LiteralPath $Path -Raw)).Trim()
    if ($text -notmatch '^-?\d+$') { throw "$Path holds no exit code: '$text'" }
    return [int]$text
}

$turn = Enter-TaskTurn $TaskName 30
if ($null -eq $turn) { throw "REFUSING: another call has the task '$TaskName' and waits for its work. Wait for it, or give this one a -TaskName of its own." }
try {
    # Work that an earlier call stopped waiting for still runs. A second piece beside it would share one Outlook with it, and
    # taking its task away does not end it.
    $existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($existing -and -not (Wait-TaskEnd { (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue).State } 30)) {
        throw "REFUSING: the work of an earlier call still runs in the task '$TaskName'. Wait for it, or end it with Stop-ScheduledTask -TaskName '$TaskName'. Windows ends it itself five minutes after the time that call was willing to wait."
    }

    $jobId = [guid]::NewGuid().ToString('N')
    $jobDir = Join-Path $JobRoot $jobId
    New-Item -ItemType Directory -Force -Path $jobDir | Out-Null

    if ($PSCmdlet.ParameterSetName -eq 'Path') { $job = Write-InteractiveTaskJob -JobDir $jobDir -RunLevel $RunLevel -ScriptPath $ScriptPath }
    else { $job = Write-InteractiveTaskJob -JobDir $jobDir -RunLevel $RunLevel -Script $Script }
    $cmdPath = $job.Cmd
    $outPath = $job.Out
    $exitPath = $job.Exit

    if ($existing) { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false }

    # powershell.exe hides its own console with -WindowStyle Hidden. Inside an -ArgumentList for Start-Process the same words do
    # nothing.
    $action = New-ScheduledTaskAction -Execute 'powershell.exe' `
        -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$cmdPath`""

    # Interactive puts the work in the session of the user who is logged on. Highest asks nobody for consent, because a task gets
    # its rights when it is registered.
    $principal = New-ScheduledTaskPrincipal -UserId $UserId -LogonType Interactive -RunLevel $RunLevel

    $settings = New-ScheduledTaskSettingsSet -Hidden `
        -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
        -ExecutionTimeLimit ([TimeSpan]::FromSeconds([Math]::Max($TimeoutSeconds, 60) + 300)) `
        -MultipleInstances IgnoreNew

    Register-ScheduledTask -TaskName $TaskName -Action $action -Principal $principal -Settings $settings | Out-Null

    Write-Host "job $jobId -> $jobDir"
    if ($RunLevel -ne 'Highest') { Write-Host "run level: $RunLevel - the work runs NOT elevated, and refuses (exit 4) if its token is elevated anyway" }
    Start-ScheduledTask -TaskName $TaskName

    # A stopwatch and not the clock: the clock of an offline Outlook guest can jump ahead in the middle of a run, and the wait
    # would then end while the work still runs.
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $TimeoutSeconds) {
        if (Test-Path -LiteralPath $exitPath) { break }
        Start-Sleep -Seconds 2
    }
}
finally { $turn.ReleaseMutex(); $turn.Dispose() }

if (-not (Test-Path -LiteralPath $exitPath)) {
    $state = 'unknown'
    $info = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($info) { $state = $info.State }
    Write-Warning "No exit.txt after $TimeoutSeconds s. Task state: $state. Job kept at $jobDir."
    if (Test-Path -LiteralPath $outPath) {
        Write-Host '--- partial output ---'
        Get-Content -LiteralPath $outPath
    }
    else {
        Write-Warning 'out.txt does not exist either, so the work never started writing. Check that the'
        Write-Warning 'guest has an interactive session at all: Get-Process explorer, or query user.'
    }
    exit 3
}

$code = Read-TaskExit $exitPath
if (Test-Path -LiteralPath $outPath) { Get-Content -LiteralPath $outPath }

Write-Host ''
Write-Host "exit $code   (job $jobId)"

if (-not $KeepJob -and $code -eq 0) {
    Remove-Item -LiteralPath $jobDir -Recurse -Force -ErrorAction SilentlyContinue
}
else {
    Write-Host "job directory kept at $jobDir"
}

exit $code
