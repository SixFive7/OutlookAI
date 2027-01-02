# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Saves every testbed VM that nobody is using, so that this PC gets its memory and processors back.

.DESCRIPTION
    A VM is saved and not paused. `Suspend-VM` keeps a guest's memory in RAM. `Save-VM` writes it to disk and
    frees the RAM, and the guest comes back faster than from a boot: Outlook still runs, the profile is still
    open. The price is disk space, about the size of the VM's memory.

    Whether a VM is in use is read from its lease (Set-TestbedLease.ps1), not from its processor: a live run
    spends much of its time waiting on Outlook. Saving a guest then stops a COM call halfway, which looks
    later like a test that timed out for no reason.

    A VM is saved only when all of these hold:
      - it is one of -VMName,
      - it is running,
      - it has no live lease,
      - it has been up longer than -MinimumUptimeMinutes.

    The leases are read first, for all VMs at once, and Hyper-V is asked after that, which takes seconds. So
    a VM's lease is read once more directly before the save, under the claim a run holds while it takes one: a
    run that took the VM meanwhile keeps it, and one that wants it now waits until it is saved.

    When Hyper-V cannot be asked, it says so, saves nothing and exits 1. Every line also goes to
    C:\OutlookAI-Testbed\idle-save.log.

.PARAMETER VMName
    The only VMs this script may touch. Default: every VM of every pool in Testbed/host/TestbedPool.ps1, and
    OutlookAI-Exchange. One that is not on this PC is skipped, and a testbed VM that is missing there is never
    saved.

    It has a default because the scheduled task gives no arguments and cannot answer a prompt: without one the
    task would fail at every start, and nobody would see it.

.PARAMETER MinimumUptimeMinutes
    How long a VM must have been up before it may be saved. A VM that was just started may be for work that
    has not taken its lease yet.

.PARAMETER WhatIf
    Says what would be saved and changes nothing.

.PARAMETER SelfTest
    Checks, on leases in a scratch directory, that a VM whose lease was taken meanwhile is not saved, and
    that Register-IdleSaveTask.ps1 takes its task away, with a task of another name that runs nothing. No
    Hyper-V: the save itself is a stand-in. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    Testbed/host/Invoke-TestbedIdleSave.ps1 -WhatIf
    Testbed/host/Register-IdleSaveTask.ps1        # to run it on a schedule
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    # Its default is set below and not here: Windows PowerShell 5.1 leaves $PSScriptRoot empty while it
    # evaluates param() defaults (Tools/Checks/check-powershell-51.ps1, rule 1).
    [string[]] $VMName,
    [int] $MinimumUptimeMinutes = 10,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

# Saves a VM unless it has a live lease by now, and returns whether it did. The look and the save are one step
# under the lease's claim. $Save is the self-test's way in.
function Save-UnleasedVm {
    param([string] $Name, [scriptblock] $Save = { param($vm) Save-VM -Name $vm -ErrorAction Stop }, [int] $ClaimTimeoutSeconds = 5)
    $claim = Enter-TestbedLeaseClaim -VMName $Name -TimeoutSeconds $ClaimTimeoutSeconds
    try {
        if ($null -ne (Get-TestbedLease -VMName $Name)) { return $false }
        & $Save $Name
        return $true
    }
    finally { $claim.Dispose() }
}

function Invoke-SelfTest {
    . (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
    Start-SelfTest
    Write-Host "Invoke-TestbedIdleSave.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Leases on a scratch directory; no Hyper-V, nothing is saved."
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-idle-save-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedLeaseDirectoryOverride = $scratch
    $saved = New-Object System.Collections.Generic.List[string]
    $save = { param($vm) $saved.Add($vm) }
    $vm = 'OutlookAI-SelfTest'
    $leasePath = Join-Path (Get-TestbedLeaseDirectory) "$vm.lease.json"
    try {
        Assert-SelfTestEqual 'a VM nobody has is saved' @('True', $vm) @([string](Save-UnleasedVm -Name $vm -Save $save), ($saved -join ','))
        $saved.Clear()
        [System.IO.File]::WriteAllText($leasePath, ([pscustomobject]@{ vmName = $vm; expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + 600; reason = 'a run that came meanwhile' } | ConvertTo-Json))
        Assert-SelfTestEqual 'one whose lease was taken since the first look is not' @('False', '') @([string](Save-UnleasedVm -Name $vm -Save $save), ($saved -join ','))
        [System.IO.File]::Delete($leasePath)
        Assert-SelfTestThrows 'while it is saved nobody can take its lease' { Save-UnleasedVm -Name $vm -Save { param($name) $second = Enter-TestbedLeaseClaim -VMName $name -TimeoutSeconds 0; $second.Dispose() } } 'the lease claim on OutlookAI-SelfTest stayed held'
        $claim = Enter-TestbedLeaseClaim -VMName $vm -TimeoutSeconds 5
        try { Assert-SelfTestThrows 'and one whose lease is being taken at that moment is left alone' { Save-UnleasedVm -Name $vm -Save $save -ClaimTimeoutSeconds 0 } 'stayed held' }
        finally { $claim.Dispose() }
        Assert-SelfTestEqual 'with nothing saved' 0 $saved.Count
        $own = [System.IO.File]::ReadAllText($PSCommandPath)
        $body = $own.Substring($own.LastIndexOf('if ($SelfTest) { exit'))
        Assert-SelfTestEqual 'the script saves through that one function' @('True', 'False') @([string]$body.Contains('Save-UnleasedVm -Name $name'), [string]$body.Contains('Save-VM -Name'))

        # The task that runs this script, removed on a machine without Hyper-V.
        $task = 'OutlookAI-SelfTest-' + [guid]::NewGuid().ToString('N')
        $register = Join-Path $PSScriptRoot 'Register-IdleSaveTask.ps1'
        $asOurs = @{ TaskName = $task; Force = $true; Settings = (New-ScheduledTaskSettingsSet -Disable) }
        [void](Register-ScheduledTask @asOurs -Action (New-ScheduledTaskAction -Execute 'wscript.exe' -Argument '//B C:\other\work.vbs'))
        try {
            # ps51-native-stderr-ok: a script of this repository, not a program
            Assert-SelfTestThrows 'a task of that name that does something else is not taken away' { & $register -Unregister -TaskName $task } 'is not this one'
            # ps51-native-stderr-ok: a script of this repository, not a program
            Assert-SelfTestThrows 'nor replaced, and that is asked before Hyper-V is' { & $register -TaskName $task } 'is not this one'
            Assert-SelfTestEqual 'it is as it was' '//B C:\other\work.vbs' @(Get-ScheduledTask -TaskName $task)[0].Actions[0].Arguments
            [void](Register-ScheduledTask @asOurs -Action (New-ScheduledTaskAction -Execute 'wscript.exe' -Argument '//B "C:\x\Testbed\host\Invoke-TestbedIdleSave.vbs"'))
            # ps51-native-stderr-ok: a script of this repository, not a program
            Assert-SelfTestEqual 'the task goes without a question to Hyper-V' @("Removed $task.", 0) @((& $register -Unregister -TaskName $task), @(Get-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue).Count)
            # ps51-native-stderr-ok: a script of this repository, not a program
            Assert-SelfTestEqual 'and one that is not there is not said to be removed' "There is no task $task." (& $register -Unregister -TaskName $task)
        }
        finally { Unregister-ScheduledTask -TaskName $task -Confirm:$false -ErrorAction SilentlyContinue }
    }
    finally {
        $script:TestbedLeaseDirectoryOverride = ''
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

if (-not $PSBoundParameters.ContainsKey('VMName')) {
    $VMName = @(Get-TestbedVmNames)
}

$logDir = Join-Path $env:SystemDrive 'OutlookAI-Testbed'
$log = Join-Path $logDir 'idle-save.log'
function Write-Line {
    param([string] $Text)
    $line = "{0}  {1}" -f ([DateTime]::UtcNow.ToString('u')), $Text
    Write-Output $line
    try { Add-Content -LiteralPath $log -Value $line -Encoding UTF8 } catch { }
}

# The lease first: a leased VM is left alone without a question to Hyper-V, and the others are asked
# about in one query.
$unleased = @()
foreach ($name in $VMName) {
    $lease = Get-TestbedLease -VMName $name
    if ($lease) {
        Write-Verbose "$name is leased until $($lease.expiresUtc) ($($lease.reason)); leaving it alone."
        continue
    }
    $unleased += $name
}

# Hyper-V must answer before the loop starts. Get-VM with -ErrorAction SilentlyContinue hides a missing
# permission just as it hides a VM that is not on this PC, so a run without access to Hyper-V would skip
# every VM and look like one that found nothing to save. Access comes from the account's membership of
# the Hyper-V group; the task is not elevated.
$states = @()
try {
    $states = @(Get-TestbedVms -Name $unleased)
} catch {
    Write-Line "CANNOT QUERY HYPER-V - nothing was checked: $($_.Exception.Message)"
    Write-Line "Save-VM needs local 'Hyper-V Administrators' membership, NOT elevation - and as"
    Write-Line "registered this runs as the invoking user at ordinary privilege, by design."
    Write-Line "Group membership is fixed when a logon session is created, so a membership added"
    Write-Line "since the last logon is not in this token yet. Log on again, then re-run."
    exit 1
}

foreach ($name in $unleased) {
    $row = @($states | Where-Object { $_.Name -eq $name })
    if ($row.Count -eq 0) { continue }               # not on this PC

    if ($row[0].State -ne 'Running') {
        Write-Verbose "$name is $($row[0].State); nothing to do."
        continue
    }

    # Running and without a lease: Get-VM, for its uptime and the memory a save gives back.
    $vm = Get-VM -Name $name -ErrorAction SilentlyContinue
    if (-not $vm) { continue }

    if ($vm.Uptime.TotalMinutes -lt $MinimumUptimeMinutes) {
        # It may be for work that has not taken its lease yet.
        Write-Verbose "$name has been up $([math]::Round($vm.Uptime.TotalMinutes,1)) min, under the $MinimumUptimeMinutes min grace; leaving it alone."
        continue
    }

    if ($PSCmdlet.ShouldProcess($name, 'Save-VM')) {
        try {
            if (Save-UnleasedVm -Name $name) { Write-Line "saved $name (unleased, up $([math]::Round($vm.Uptime.TotalHours,1))h, $([math]::Round($vm.MemoryAssigned/1GB,1)) GB reclaimed)" }
            else { Write-Verbose "$name got a lease since the first look; leaving it alone." }
        } catch {
            Write-Line "FAILED to save ${name}: $($_.Exception.Message)"
        }
    } else {
        Write-Line "WOULD save $name (unleased, up $([math]::Round($vm.Uptime.TotalHours,1))h)"
    }
}
