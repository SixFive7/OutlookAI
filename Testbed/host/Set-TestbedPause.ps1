# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The testbed's pause switch. -On: no new test run starts on this host until -Off; runs already going
    finish. With neither: whether it is on, the host's load, which runs wait and which VMs run.

.DESCRIPTION
    For when somebody needs the PC, for a game for example. Turning the switch on stops nothing: a build
    run that holds its VM, a live run that holds its guest and a clone being made all finish as they would
    have. It holds back every run that has not started yet: Invoke-TestsOnBuildVm.ps1 before it takes a
    build VM, Invoke-LiveTierOnGuest.ps1 before it builds and again before it takes a guest,
    New-TestbedClone.ps1 -Execute before it takes the source. Each waits without a VM's lock or lease,
    prints that the testbed is paused and since when, and once the switch is off starts as the host's load
    allows (TestbedLoad.ps1): one after another, not all at once. A run that waits longer than its own
    limit (-QueueTimeoutMinutes, -LeaseWaitMinutes) gives up as not tested.

    An agent turns the switch on or off only when the maintainer asks for that in the current message
    (AGENTS.md, "Test VMs stay saved unless in use").

    The switch is the file %SystemDrive%\OutlookAI-Testbed\gate\paused.json, one for the whole PC, so that
    every checkout's runner reads the same one. It holds when it was turned on and the -Reason, not who
    turned it on. A file there that cannot be read counts as on; -Off deletes it.

    It needs no administrator rights. The status lists the running testbed VMs when Hyper-V answers, for
    which the account must be in the local Hyper-V Administrators group, and says so when it does not.

    Exit codes: 0 done; 1 the switch could not be read or written, or a check of -SelfTest failed.

.PARAMETER On
    Turn the switch on: no new run starts. Turned on again, it keeps the moment it was first turned on.

.PARAMETER Off
    Turn it off: the runs that wait start as the host's load allows.

.PARAMETER Reason
    With -On: a few words every waiting run prints, such as 'gaming'.

.PARAMETER SelfTest
    Check TestbedLoad.ps1: its decisions, its files on a scratch directory, the gate's wait and start, and
    this machine's processor times, for which it keeps every processor busy for some seconds, first below
    normal priority and then at it. Also checks that AGENTS.md and Testbed/README.md name this command.
    No Hyper-V. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/Set-TestbedPause.ps1 -On -Reason 'gaming'
    pwsh -File Testbed/host/Set-TestbedPause.ps1 -Off
    pwsh -File Testbed/host/Set-TestbedPause.ps1          # is it on, and what waits and runs
#>
[CmdletBinding(DefaultParameterSetName = 'Status')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'On')] [switch] $On,
    [Parameter(ParameterSetName = 'On')] [string] $Reason = '',
    [Parameter(Mandatory = $true, ParameterSetName = 'Off')] [switch] $Off,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# It brings the pools, the leases and ScriptHelpers.ps1 with it.
. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')

$Command = 'pwsh -File Testbed/host/Set-TestbedPause.ps1'

if ($SelfTest) { . (Join-Path $PSScriptRoot 'Set-TestbedPause.SelfTest.ps1'); exit (Invoke-SelfTest) }

# ---------------------------------------------------------------------------------------------
# The switch, and what it holds.
# ---------------------------------------------------------------------------------------------

function Format-Unix([object] $Unix, [string] $Format = 'yyyy-MM-dd HH:mm') {
    try { if ([long]$Unix -gt 0) { return [DateTimeOffset]::FromUnixTimeSeconds([long]$Unix).LocalDateTime.ToString($Format) } } catch { }
    return 'an unknown moment'
}

function Write-Waiting {
    $waiting = @(Get-TestbedWaiting)
    if ($waiting.Count -eq 0) { Write-Host 'Waiting       none'; return }
    Write-Host "Waiting       $($waiting.Count) run(s), the longest-waiting first:"
    foreach ($w in $waiting) {
        $minutes = [int][Math]::Floor(([DateTimeOffset]::UtcNow.ToUnixTimeSeconds() - [long]$w.sinceUnix) / 60)
        Write-Host ("              since {0} ({1} min), pid {2}: {3}" -f (Format-Unix $w.sinceUnix 'HH:mm:ss'), $minutes, $w.pid, $w.what)
        Write-Host "                for $($w.why)"
    }
}

function Write-Running {
    $vms = @()
    try { $vms = @(Get-VM -ErrorAction Stop | Where-Object { ([string]$_.State) -eq 'Running' }) }
    catch { Write-Host "Running       not known - Hyper-V did not answer: $($_.Exception.Message)"; return }
    $testbed = @(Get-TestbedVmNames)
    $ours = @($vms | Where-Object { $testbed -contains $_.Name })
    if ($ours.Count -eq 0) { Write-Host 'Running       no testbed VM'; return }
    Write-Host "Running       $($ours.Count) testbed VM(s), each to finish its run:"
    foreach ($vm in $ours) {
        $lease = Get-TestbedLease -VMName $vm.Name
        $leaseText = 'no live lease - the idle-saver saves it'
        if ($null -ne $lease) { $leaseText = "leased until $(Format-Unix $lease.expiresUnix 'HH:mm') - $($lease.reason)" }
        Write-Host "              $($vm.Name), $leaseText"
    }
}

function Write-Recent {
    $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $recent = @(@(Read-TestbedStarts) | Where-Object { try { ($now - [long]$_.unix) -lt $TestbedStartSettleSeconds } catch { $false } })
    if ($recent.Count -eq 0) { return }
    foreach ($s in $recent) {
        Write-Host ("Taken lately  {0} at {1}, counted as {2} more until {3} - {4}" -f $s.vm, (Format-Unix $s.unix 'HH:mm:ss'), (Format-Percent ([double]$s.share)), (Format-Unix ([long]$s.unix + $TestbedStartSettleSeconds) 'HH:mm:ss'), $s.run)
    }
}

$limitText = "a run starts while work at normal priority or above keeps them under $(Format-Percent $TestbedLoadLimitPercent) busy over the last $TestbedLoadWindowSeconds s (Testbed/host/TestbedLoad.ps1)"
try {
    if ($On) {
        $record = Set-TestbedPauseOn -Reason $Reason
        $why = ''
        if ([string]$record.reason) { $why = " ('$($record.reason)')" }
        Write-Host "Pause switch  ON since $(Format-Unix $record.sinceUnix)$why. No new test run starts - build runs, live runs, clones -"
        Write-Host "              until: $Command -Off"
        Write-Host '              Runs already going finish: nothing is stopped, saved or killed.'
        Write-Running
        Write-Waiting
        exit 0
    }
    if ($Off) {
        $was = Get-TestbedPause
        $wasOn = Set-TestbedPauseOff
        if ($wasOn) {
            $sinceText = 'an unknown moment'
            if ($null -ne $was -and -not $was.unreadable) { $sinceText = Format-Unix $was.sinceUnix }
            Write-Host "Pause switch  OFF (it was on since $sinceText). Waiting runs start one after another as the host's load allows:"
        }
        else { Write-Host 'Pause switch  OFF - it was not on. Waiting runs start one after another as the host''s load allows:' }
        Write-Host "              $limitText."
        Write-Waiting
        exit 0
    }
    # The status: the switch, the load now, the VMs taken lately, the runs that wait, the VMs that run.
    $pause = Get-TestbedPause
    if ($null -eq $pause) { Write-Host "Pause switch  OFF. To hold every new test run back: $Command -On" }
    else { Write-Host "Pause switch  ON - $(Format-TestbedPause $pause)" }
    $m = Measure-HostBusy -WindowSeconds 5
    if ($null -eq $m) { Write-Host "Host load     not known: $TestbedLoadReadError" }
    else {
        Write-Host "Host load     the processors were $(Format-TestbedLoad $m.BusyPercent $m.NormalPercent $m.Seconds)"
        Write-Host "              $limitText"
    }
    Write-Recent
    Write-Waiting
    Write-Running
    exit 0
}
catch {
    Write-Host "FAILED: $($_.Exception.Message)"
    exit 1
}
