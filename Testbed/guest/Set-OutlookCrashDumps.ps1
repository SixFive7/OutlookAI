# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Makes a test guest keep a full crash dump of OUTLOOK.EXE and WINWORD.EXE in one folder,
    C:\OutlookAI-Q5\crash-dumps, through the LocalDumps key of Windows Error Reporting.

.DESCRIPTION
    Runs on a test guest, in Windows PowerShell 5.1.

    Without this, a guest keeps only the one-line "Application Error" event of a crash, which is not enough to find the
    cause. With the LocalDumps key set, WerFault.exe writes the crashing process's whole memory to a folder before the
    process goes.

    What it writes, under HKLM\SOFTWARE\Microsoft\Windows\Windows Error Reporting\LocalDumps\<program>:
      DumpFolder  REG_EXPAND_SZ  the folder (-DumpFolder)
      DumpType    REG_DWORD      2, a full dump: every committed page, the heap included
      DumpCount   REG_DWORD      10: Windows keeps the newest ten in the folder and deletes older ones
    for three programs: OUTLOOK.EXE; WINWORD.EXE, in case Word runs as its own process (the editor of a compose window is
    Word inside OUTLOOK.EXE, so a crash of that editor gives a dump of OUTLOOK.EXE); and OutlookAI.CrashDumpProbe.exe,
    the program -Prove crashes. It also makes the folder and lets Authenticated Users write there: Outlook runs not
    elevated, so a folder only administrators may write to would get no dump.

    Testbed/host/Invoke-LiveTierOnGuest.ps1 runs -Execute and -Verify in every run, after it has restored the guest's
    checkpoint, so no checkpoint has to hold these keys.

    Without a switch it is a dry run: it says what it would write and what is there now, and changes nothing.

    Exit codes: 0 ARMED, PROVEN or an armed dry run; 1 NOT-ARMED or NOT-PROVEN, or a refusal away from a test guest (it
    throws); 4 -Execute without elevation.

.PARAMETER Execute
    Writes the keys and the folder, then checks them. Needs an elevated session, which one over PowerShell Direct is.

.PARAMETER Verify
    Changes nothing. Says ARMED and exits 0, or says NOT-ARMED, names each missing part and exits 1. A missing part is a
    value of a key, the folder, or Windows Error Reporting itself when it is disabled (by its Disabled value, by policy
    or by its service WerSvc).

.PARAMETER Prove
    Shows that a crash gives a full dump, without touching Outlook. It copies rundll32.exe to
    OutlookAI.CrashDumpProbe.exe, runs that on kernel32's DebugBreak, which Windows handles as a crash, and waits for a
    full dump of it: PROVEN, exit 0, or NOT-PROVEN, exit 1. Run it after -Execute and as Outlook runs: in session 1, not
    elevated (Register-InteractiveTask.ps1 -RunLevel Limited). It deletes the probe and its dump afterwards; the
    Application Error event stays.

.PARAMETER SelfTest
    Checks the plan, the verdict and the reader of a dump's header. Reads no registry and no dump.

.PARAMETER DumpFolder
    The folder the dumps go to.

.PARAMETER ExpectedUser
    The users a test guest may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.PARAMETER ProveTimeoutSeconds
    How long -Prove waits for the dump.

.EXAMPLE
    # On the guest, elevated:
    & 'C:\OutlookAI-Q5\Set-OutlookCrashDumps.ps1' -Execute
    # On the guest, as Outlook runs:
    .\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 300 -Script "& 'C:\OutlookAI-Q5\Set-OutlookCrashDumps.ps1' -Prove"
#>
[CmdletBinding()]
param(
    [switch]   $Execute,
    [switch]   $Verify,
    [switch]   $Prove,
    [switch]   $SelfTest,
    [string]   $DumpFolder = 'C:\OutlookAI-Q5\crash-dumps',
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [int]      $ProveTimeoutSeconds = 120
)

$ErrorActionPreference = 'Stop'

$LocalDumpsKey = 'HKLM:\SOFTWARE\Microsoft\Windows\Windows Error Reporting\LocalDumps'
$WerKeys = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\Windows Error Reporting',
    'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Error Reporting',
    'HKCU:\Software\Microsoft\Windows\Windows Error Reporting'
)
$ProbeProgram = 'OutlookAI.CrashDumpProbe.exe'
$Programs = @('OUTLOOK.EXE', 'WINWORD.EXE', $ProbeProgram)
$FullDumpType = 2
$KeptDumps = 10
# The first field of a dump file is 'MDMP'; MiniDumpWithFullMemory is a bit of its Flags (MINIDUMP_HEADER, minidumpapiset.h).
$MinidumpSignature = 0x504D444D
$MiniDumpWithFullMemory = 0x2

# ---- Decisions, without registry or files. The self-test checks them.

# The values each program's key must hold.
function Get-DumpPlan {
    param([string] $Folder)
    foreach ($program in $Programs) {
        [pscustomobject]@{ Program = $program; DumpFolder = $Folder; DumpType = $FullDumpType; DumpCount = $KeptDumps }
    }
}

# ARMED when every program's key holds the plan's values, the folder exists and Windows Error Reporting is on; else the
# parts that are missing. $Observed is what Read-Observed returns.
function Get-ArmedVerdict {
    param([object[]] $Plan, [hashtable] $Observed)
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($p in $Plan) {
        $seen = $Observed.Keys[$p.Program]
        if ($null -eq $seen) { $missing.Add("no LocalDumps key for $($p.Program)"); continue }
        if ([string]$seen.DumpFolder -ne $p.DumpFolder) { $missing.Add("$($p.Program): DumpFolder is '$($seen.DumpFolder)', not '$($p.DumpFolder)'") }
        if ($seen.DumpType -ne $p.DumpType) { $missing.Add("$($p.Program): DumpType is '$($seen.DumpType)', not $($p.DumpType) (full)") }
        if ($seen.DumpCount -ne $p.DumpCount) { $missing.Add("$($p.Program): DumpCount is '$($seen.DumpCount)', not $($p.DumpCount)") }
    }
    foreach ($k in @($Observed.WerDisabled)) { if ($k) { $missing.Add("Windows Error Reporting is disabled: $k\Disabled is set") } }
    if ([string]$Observed.WerSvcStartType -eq 'Disabled') { $missing.Add('the WerSvc service is disabled') }
    if (-not $Observed.FolderExists) { $missing.Add("the folder $($Plan[0].DumpFolder) does not exist") }
    $verdict = 'ARMED'
    if ($missing.Count -gt 0) { $verdict = 'NOT-ARMED' }
    return [pscustomobject]@{ Verdict = $verdict; Missing = @($missing) }
}

# What a file's first 32 bytes say: whether it is a dump, and whether a full one.
function Read-MinidumpHeader {
    param([byte[]] $Bytes)
    if ($null -eq $Bytes -or $Bytes.Length -lt 32) { return [pscustomobject]@{ IsMinidump = $false; Flags = 0; FullMemory = $false } }
    $signature = [BitConverter]::ToUInt32($Bytes, 0)
    $flags = [BitConverter]::ToUInt64($Bytes, 24)
    return [pscustomobject]@{
        IsMinidump = ($signature -eq $MinidumpSignature)
        Flags      = $flags
        FullMemory = (($signature -eq $MinidumpSignature) -and (($flags -band $MiniDumpWithFullMemory) -ne 0))
    }
}

function Invoke-SelfTest {
    # The assertions are in ScriptHelpers.ps1, loaded only here: a run on a guest has this script without that file, and
    # never passes -SelfTest.
    . (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
    Start-SelfTest
    Write-Host "Set-OutlookCrashDumps.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Pure: no registry, no file."

    $plan = @(Get-DumpPlan 'C:\OutlookAI-Q5\crash-dumps')
    Assert-SelfTestEqual 'the plan covers three programs' 3 $plan.Count
    Assert-SelfTestEqual 'Outlook first' 'OUTLOOK.EXE' $plan[0].Program
    Assert-SelfTestEqual 'Word' 'WINWORD.EXE' $plan[1].Program
    Assert-SelfTestEqual 'the probe' 'OutlookAI.CrashDumpProbe.exe' $plan[2].Program
    Assert-SelfTestEqual 'a FULL dump' 2 $plan[0].DumpType
    Assert-SelfTestEqual 'ten kept' 10 $plan[0].DumpCount
    Assert-SelfTestEqual 'the folder' 'C:\OutlookAI-Q5\crash-dumps' $plan[0].DumpFolder

    $good = @{}
    foreach ($p in $plan) { $good[$p.Program] = @{ DumpFolder = $p.DumpFolder; DumpType = 2; DumpCount = 10 } }
    $v = Get-ArmedVerdict $plan @{ Keys = $good; WerDisabled = @(); WerSvcStartType = 'Manual'; FolderExists = $true }
    Assert-SelfTestEqual 'everything in place is ARMED' 'ARMED' $v.Verdict
    Assert-SelfTestEqual '... with nothing missing' 0 @($v.Missing).Count

    $noWord = @{}
    foreach ($k in $good.Keys) { $noWord[$k] = $good[$k] }
    $noWord['WINWORD.EXE'] = $null
    $v = Get-ArmedVerdict $plan @{ Keys = $noWord; WerDisabled = @(); WerSvcStartType = 'Manual'; FolderExists = $true }
    Assert-SelfTestEqual 'a missing key is NOT-ARMED' 'NOT-ARMED' $v.Verdict
    Assert-SelfTestEqual '... and names the program' 'no LocalDumps key for WINWORD.EXE' (@($v.Missing)[0])

    $mini = @{}
    foreach ($k in $good.Keys) { $mini[$k] = $good[$k] }
    $mini['OUTLOOK.EXE'] = @{ DumpFolder = 'C:\OutlookAI-Q5\crash-dumps'; DumpType = 1; DumpCount = 10 }
    $v = Get-ArmedVerdict $plan @{ Keys = $mini; WerDisabled = @(); WerSvcStartType = 'Manual'; FolderExists = $true }
    Assert-SelfTestEqual 'a MINI dump is NOT-ARMED' 'NOT-ARMED' $v.Verdict
    Assert-SelfTestEqual '... and says full' "OUTLOOK.EXE: DumpType is '1', not 2 (full)" (@($v.Missing)[0])

    $v = Get-ArmedVerdict $plan @{ Keys = $good; WerDisabled = @('HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Error Reporting'); WerSvcStartType = 'Manual'; FolderExists = $true }
    Assert-SelfTestEqual 'WER disabled by policy is NOT-ARMED' 'NOT-ARMED' $v.Verdict
    $v = Get-ArmedVerdict $plan @{ Keys = $good; WerDisabled = @(); WerSvcStartType = 'Disabled'; FolderExists = $true }
    Assert-SelfTestEqual 'WerSvc disabled is NOT-ARMED' 'the WerSvc service is disabled' (@($v.Missing)[0])
    $v = Get-ArmedVerdict $plan @{ Keys = $good; WerDisabled = @(); WerSvcStartType = 'Manual'; FolderExists = $false }
    Assert-SelfTestEqual 'no folder is NOT-ARMED' 'NOT-ARMED' $v.Verdict

    $header = New-Object byte[] 32
    [BitConverter]::GetBytes([uint32]0x504D444D).CopyTo($header, 0)
    [BitConverter]::GetBytes([uint64]0x1826).CopyTo($header, 24)
    $h = Read-MinidumpHeader $header
    Assert-SelfTestEqual 'MDMP is a minidump' 'True' $h.IsMinidump
    Assert-SelfTestEqual "WER's full-dump flags carry full memory" 'True' $h.FullMemory
    [BitConverter]::GetBytes([uint64]0x1824).CopyTo($header, 24)
    Assert-SelfTestEqual 'flags without 0x2 are not full' 'False' (Read-MinidumpHeader $header).FullMemory
    [BitConverter]::GetBytes([uint32]0x5A4D).CopyTo($header, 0)
    Assert-SelfTestEqual 'another file is not a minidump' 'False' (Read-MinidumpHeader $header).IsMinidump
    Assert-SelfTestEqual 'a short file is not a minidump' 'False' (Read-MinidumpHeader (New-Object byte[] 8)).IsMinidump

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- The guest.

# travels-alone: Invoke-LiveTierOnGuest.ps1 copies this checkout's script beside the guest scripts of any commit.
# So the guest guard below is a copy of ScriptHelpers.ps1's; Tools/Checks/check-powershell-51.ps1 holds the two identical.
function Test-GuestIdentity {
    param([string] $UserName, [string] $ComputerName, [string[]] $Users, [string] $Prefix)
    $userOk = $false
    foreach ($u in $Users) { if ($UserName -eq $u) { $userOk = $true } }
    $machineOk = [bool]($Prefix -and $ComputerName -and $ComputerName.StartsWith($Prefix, [System.StringComparison]::OrdinalIgnoreCase))
    return ($userOk -and $machineOk)
}

function Assert-TestbedGuestIdentity {
    param([string] $Why = 'This script changes Outlook or Windows on the machine it runs on. On a PC that somebody uses, that would be a real profile with real mail.')
    $users = @($script:ExpectedUser)
    $prefix = $script:ExpectedComputerNamePrefix
    if ($null -eq $prefix) { $prefix = 'OAI-' }
    if (Test-GuestIdentity -UserName $env:USERNAME -ComputerName $env:COMPUTERNAME -Users $users -Prefix $prefix) { return }
    throw ("REFUSING TO RUN.`n`n  logged on as : '{0}'          (allowed: {1})`n  computer name: '{2}'      (must start with: '{3}')`n`n{4}" -f $env:USERNAME, ($users -join ', '), $env:COMPUTERNAME, $prefix, $Why)
}

$GuestGuardWhy = @"
This script changes Windows Error Reporting for the whole machine and makes it write the full memory
of a crashing Outlook - mail included - to a folder. That belongs on a test guest, never on a machine
with real mail on it. The testbed guests autologon as 'vmadmin' and are named 'OAI-...'
(Testbed/host/New-AnswerFile.ps1). Do not 'fix' this by widening either default.
"@

function Read-Observed {
    $keys = @{}
    foreach ($program in $Programs) {
        $path = Join-Path $LocalDumpsKey $program
        $keys[$program] = $null
        if (Test-Path -LiteralPath $path) {
            $item = Get-Item -LiteralPath $path
            $keys[$program] = @{
                DumpFolder = $item.GetValue('DumpFolder', $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                DumpType   = $item.GetValue('DumpType', $null)
                DumpCount  = $item.GetValue('DumpCount', $null)
            }
        }
    }
    $disabled = @()
    foreach ($k in $WerKeys) {
        if (Test-Path -LiteralPath $k) {
            $value = (Get-Item -LiteralPath $k).GetValue('Disabled', $null)
            if ($null -ne $value -and [int]$value -ne 0) { $disabled += $k }
        }
    }
    $svc = Get-Service -Name WerSvc -ErrorAction SilentlyContinue
    $startType = 'absent'
    if ($svc) { $startType = [string]$svc.StartType }
    return @{ Keys = $keys; WerDisabled = $disabled; WerSvcStartType = $startType; FolderExists = (Test-Path -LiteralPath $DumpFolder -PathType Container) }
}

function Show-Verdict([object] $Verdict) {
    if ($Verdict.Verdict -eq 'ARMED') {
        Write-Host "VERDICT: ARMED - a crashing $($Programs -join ', ') leaves a full dump in $DumpFolder (at most $KeptDumps each)."
        return 0
    }
    Write-Host 'VERDICT: NOT-ARMED'
    foreach ($m in $Verdict.Missing) { Write-Host "  - $m" }
    return 1
}

Assert-TestbedGuestIdentity -Why $GuestGuardWhy
$plan = @(Get-DumpPlan $DumpFolder)

if ($Prove) {
    # This runs as Outlook does, in session 1 and not elevated, so it also shows that Outlook may write to the folder.
    $verdict = Get-ArmedVerdict $plan (Read-Observed)
    if ($verdict.Verdict -ne 'ARMED') { [void](Show-Verdict $verdict); Write-Host 'VERDICT: NOT-PROVEN - not armed; run -Execute first.'; exit 1 }
    $probeDir = Join-Path $env:TEMP 'OutlookAI-CrashDumpProbe'
    New-Item -ItemType Directory -Force -Path $probeDir | Out-Null
    $probe = Join-Path $probeDir $ProbeProgram
    Copy-Item -LiteralPath (Join-Path $env:WINDIR 'System32\rundll32.exe') -Destination $probe -Force
    $before = @(Get-ChildItem -LiteralPath $DumpFolder -Filter "$ProbeProgram.*.dmp" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    $process = Start-Process -FilePath $probe -ArgumentList 'kernel32.dll,DebugBreak' -PassThru -WindowStyle Hidden
    $null = $process.Handle   # read now: without it ExitCode is empty after the exit
    $dump = $null
    while ($waited.Elapsed.TotalSeconds -lt $ProveTimeoutSeconds) {
        $new = @(Get-ChildItem -LiteralPath $DumpFolder -Filter "$ProbeProgram.$($process.Id).dmp" -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.FullName })
        # The dump is complete once the probe has ended and no WerFault.exe runs any more.
        if ($new.Count -gt 0 -and $process.HasExited -and -not @(Get-Process -Name WerFault -ErrorAction SilentlyContinue).Count) {
            $dump = $new[0]
            break
        }
        Start-Sleep -Seconds 2
    }
    $exitText = 'still running'
    if ($process.HasExited) { $exitText = ('0x{0:X8}' -f $process.ExitCode) }
    if ($null -eq $dump) {
        Write-Host "VERDICT: NOT-PROVEN - no dump of $ProbeProgram (pid $($process.Id), exit $exitText) appeared in $DumpFolder within $ProveTimeoutSeconds s."
        if (-not $process.HasExited) { Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue }
        exit 1
    }
    $stream = [System.IO.File]::OpenRead($dump.FullName)
    try { $bytes = New-Object byte[] 32; [void]$stream.Read($bytes, 0, 32) } finally { $stream.Dispose() }
    $header = Read-MinidumpHeader $bytes
    $line = "the probe (pid $($process.Id), exit $exitText) left $($dump.Name), $([math]::Round($dump.Length / 1MB, 1)) MB, flags 0x$('{0:X}' -f $header.Flags), $([math]::Round($waited.Elapsed.TotalSeconds, 1)) s after it started"
    Remove-Item -LiteralPath $dump.FullName -Force
    Remove-Item -LiteralPath $probeDir -Recurse -Force -ErrorAction SilentlyContinue
    if ($header.FullMemory) { Write-Host "VERDICT: PROVEN - $line; a FULL dump. Deleted again."; exit 0 }
    Write-Host "VERDICT: NOT-PROVEN - $line; NOT a full dump (MiniDumpWithFullMemory absent). Deleted again."
    exit 1
}

if (-not $Execute) {
    $observed = Read-Observed
    if (-not $Verify) {
        Write-Host 'DRY RUN - nothing changed. -Execute would write, under'
        Write-Host "  $LocalDumpsKey :"
        foreach ($p in $plan) { Write-Host ("    {0,-30} DumpFolder={1} DumpType={2} (full) DumpCount={3}" -f $p.Program, $p.DumpFolder, $p.DumpType, $p.DumpCount) }
        Write-Host "  and make $DumpFolder, Authenticated Users Modify. What is there now:"
    }
    exit (Show-Verdict (Get-ArmedVerdict $plan $observed))
}

$principal = New-Object System.Security.Principal.WindowsPrincipal([System.Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host 'REFUSING TO RUN: -Execute writes HKLM and needs an elevated session (session 0 over PowerShell Direct is one).'
    exit 4
}
New-Item -ItemType Directory -Force -Path $DumpFolder | Out-Null
$acl = Get-Acl -LiteralPath $DumpFolder
$authenticatedUsers = New-Object System.Security.Principal.SecurityIdentifier('S-1-5-11')
$rule = New-Object System.Security.AccessControl.FileSystemAccessRule($authenticatedUsers, 'Modify', 'ContainerInherit, ObjectInherit', 'None', 'Allow')
$acl.AddAccessRule($rule)
Set-Acl -LiteralPath $DumpFolder -AclObject $acl
foreach ($p in $plan) {
    $path = Join-Path $LocalDumpsKey $p.Program
    if (-not (Test-Path -LiteralPath $path)) { New-Item -Path $path -Force | Out-Null }
    New-ItemProperty -LiteralPath $path -Name DumpFolder -PropertyType ExpandString -Value $p.DumpFolder -Force | Out-Null
    New-ItemProperty -LiteralPath $path -Name DumpType -PropertyType DWord -Value $p.DumpType -Force | Out-Null
    New-ItemProperty -LiteralPath $path -Name DumpCount -PropertyType DWord -Value $p.DumpCount -Force | Out-Null
}
Write-Host "written: $($Programs.Count) LocalDumps keys, $DumpFolder (Authenticated Users Modify)"
exit (Show-Verdict (Get-ArmedVerdict $plan (Read-Observed)))
