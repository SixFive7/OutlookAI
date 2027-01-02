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

.EXAMPLE
    Testbed/host/Invoke-TestbedIdleSave.ps1 -WhatIf
    Testbed/host/Register-IdleSaveTask.ps1        # to run it on a schedule
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    # Its default is set below and not here: Windows PowerShell 5.1 leaves $PSScriptRoot empty while it
    # evaluates param() defaults (Tools/Checks/check-powershell-51.ps1, rule 1).
    [string[]] $VMName,
    [int] $MinimumUptimeMinutes = 10
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')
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
            Save-VM -Name $name -ErrorAction Stop
            Write-Line "saved $name (unleased, up $([math]::Round($vm.Uptime.TotalHours,1))h, $([math]::Round($vm.MemoryAssigned/1GB,1)) GB reclaimed)"
        } catch {
            Write-Line "FAILED to save ${name}: $($_.Exception.Message)"
        }
    } else {
        Write-Line "WOULD save $name (unleased, up $([math]::Round($vm.Uptime.TotalHours,1))h)"
    }
}
