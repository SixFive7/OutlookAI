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

. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

$Command = 'pwsh -File Testbed/host/Set-TestbedPause.ps1'

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "Set-TestbedPause.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No Hyper-V; the gate's files on a scratch directory."

    Write-Host ''
    Write-Host '== the decision''s numbers =='
    Assert-SelfTestEqual 'a run starts only under 70 % busy at normal priority or above' 70 $TestbedLoadLimitPercent
    Assert-SelfTestEqual 'measured over the last 30 s' 30 $TestbedLoadWindowSeconds
    Assert-SelfTestEqual 'a VM taken counts at its full size for 120 s' 120 $TestbedStartSettleSeconds
    Assert-SelfTestEqual 'the gate''s claim is on a name no VM has' '' (Get-TestbedPoolOf $TestbedGateClaimName)

    Write-Host ''
    Write-Host '== the busy share and the window =='
    $a = [pscustomobject]@{ When = [DateTime]::UtcNow; Idle = 1000L; Free = 4000L; Total = 2000L }
    $b = [pscustomobject]@{ When = [DateTime]::UtcNow; Idle = 1100L; Free = 4500L; Total = 3000L }
    Assert-SelfTestEqual 'idle 100 of 1000 is 90 % busy in all' 90 (Get-BusyPercent $a $b)
    Assert-SelfTestEqual 'idle or at low priority 500 of 1000 is 50 % busy at normal priority or above' 50 (Get-BusyPercent $a $b -AtNormalPriority)
    Assert-SelfTestEqual 'no time passed is no answer' $true ($null -eq (Get-BusyPercent $a $a) -and $null -eq (Get-BusyPercent $a $a -AtNormalPriority))
    Assert-SelfTestEqual 'nor is a reading missing' $true ($null -eq (Get-BusyPercent $null $b))
    Assert-SelfTestEqual 'it never reads above 100, nor below 0' '100|0' ("{0}|{1}" -f (Get-BusyPercent $a ([pscustomobject]@{ When = [DateTime]::UtcNow; Idle = 900L; Free = 4000L; Total = 3000L })), (Get-BusyPercent $a ([pscustomobject]@{ When = [DateTime]::UtcNow; Idle = 900L; Free = 5100L; Total = 3000L }) -AtNormalPriority))
    $now = [DateTime]::new(2026, 11, 18, 12, 0, 0, [DateTimeKind]::Utc)
    $r = @(65, 40, 31, 29, 5) | ForEach-Object { [pscustomobject]@{ When = $now.AddSeconds(-$_); Idle = 0L; Free = 0L; Total = 0L; Age = $_ } }
    Assert-SelfTestEqual 'a look starts from the newest reading at least a window old' 31 (Select-LoadBaseline -Readings $r -Now $now -WindowSeconds 30).Age
    Assert-SelfTestEqual 'none that old: a fresh window is waited out' $true ($null -eq (Select-LoadBaseline -Readings @($r[3], $r[4]) -Now $now -WindowSeconds 30))
    Assert-SelfTestEqual 'one more than two windows old is too old - a run''s own build lies between' $true ($null -eq (Select-LoadBaseline -Readings @($r[0], $r[4]) -Now $now -WindowSeconds 30))
    Assert-SelfTestEqual 'no readings at all: a fresh window' $true ($null -eq (Select-LoadBaseline -Readings @() -Now $now -WindowSeconds 30))

    Write-Host ''
    Write-Host '== the VMs other runs took lately =='
    Assert-SelfTestEqual 'a build VM is an eighth of a 32-processor host' 12.5 (Get-VmSharePercent 4 32)
    Assert-SelfTestEqual 'an Outlook guest 6 of 32' 18.75 (Get-VmSharePercent 6 32)
    Assert-SelfTestEqual 'a VM whose size is not known counts as one processor' 3.125 (Get-VmSharePercent 0 32)
    $t = 1800000000L
    $starts = @(
        [pscustomobject]@{ unix = $t - 10; share = 12.5; vm = 'OutlookAI-Build2'; run = 'r1' },
        [pscustomobject]@{ unix = $t - 119; share = 18.75; vm = 'OutlookAI-Indexed'; run = 'r2' },
        [pscustomobject]@{ unix = $t - 120; share = 12.5; vm = 'OutlookAI-Build3'; run = 'r3' },
        [pscustomobject]@{ unix = 'soon'; share = 12.5; vm = 'x'; run = 'r4' },
        $null,
        [pscustomobject]@{ unix = $t - 5; share = 12.5; vm = 'OutlookAI-Build'; run = 'mine' }
    )
    $p = Get-PendingStarts -Starts $starts -NowUnix $t -SettleSeconds 120 -ExceptRun 'mine'
    Assert-SelfTestEqual 'the starts of the last 120 s count, an expired, unreadable or own one does not' '31.25|2' "$($p.Percent)|$($p.Count)"
    Assert-SelfTestEqual 'none is nothing' '0|0' ("{0}|{1}" -f (Get-PendingStarts -Starts @() -NowUnix $t).Percent, (Get-PendingStarts -Starts @() -NowUnix $t).Count)

    Write-Host ''
    Write-Host '== the decision =='
    Assert-SelfTestEqual 'under the limit, switch off: go' '' (Get-TestbedGateVerdict -Pause $null -NormalPercent 69.9 -BusyPercent 75 -WindowSeconds 30)
    Assert-SelfTestEqual 'a PC filled at low priority holds no run back' '' (Get-TestbedGateVerdict -Pause $null -NormalPercent 25 -BusyPercent 100 -WindowSeconds 30)
    $why = Get-TestbedGateVerdict -Pause $null -NormalPercent 70 -BusyPercent 98.6 -WindowSeconds 30
    Assert-SelfTestEqual 'at the limit: wait, saying both shares, the window and the limit' "the host's processors were 98 % busy over the last 30 s, 70 % at normal priority or above and 28 % at low priority, which does not count: 70 % is not under the 70 % limit" $why
    Assert-SelfTestEqual 'a share just under the limit never prints as the limit' '69 %' (Format-Percent 69.96)
    Assert-SelfTestEqual 'the two shares printed add up to the whole' '98 % busy over the last 30 s, 41 % at normal priority or above and 57 % at low priority, which does not count' (Format-TestbedLoad 98.2 41.9 30.4)
    Assert-SelfTestEqual 'and neither is ever below nothing, a rounding apart' '41 % busy over the last 30 s, 41 % at normal priority or above and 0 % at low priority, which does not count' (Format-TestbedLoad 41.9 42.1 30)
    $why = Get-TestbedGateVerdict -Pause $null -NormalPercent 50 -BusyPercent 90 -WindowSeconds 30 -PendingPercent 25 -PendingCount 2
    Assert-SelfTestEqual 'the VMs taken lately push it over: wait, naming them' $true ($why.Contains('50 % at normal priority or above and 40 % at low priority') -and $why.Contains('2 VM(s)') -and $why.Contains('25 % more') -and $why.EndsWith(': 75 % is not under the 70 % limit'))
    Assert-SelfTestEqual 'and under it with them, go' '' (Get-TestbedGateVerdict -Pause $null -NormalPercent 50 -BusyPercent 90 -WindowSeconds 30 -PendingPercent 12.5 -PendingCount 1)
    Assert-SelfTestEqual 'a load that could not be read is no reason to wait' '' (Get-TestbedGateVerdict -Pause $null -NormalPercent $null -WindowSeconds 30 -PendingPercent 90 -PendingCount 5)
    $pauseRecord = [pscustomobject]@{ paused = $true; sinceUnix = 1795000000L; reason = 'gaming' }
    $why = Get-TestbedGateVerdict -Pause $pauseRecord -NormalPercent 1 -WindowSeconds 30
    Assert-SelfTestEqual 'the switch on outranks a quiet host, and says since when, why, and how to turn it off' $true ($why.StartsWith('the testbed is paused, since ') -and $why.Contains("('gaming')") -and $why.EndsWith('Set-TestbedPause.ps1 -Off'))
    $why = Get-TestbedGateVerdict -Pause ([pscustomobject]@{ unreadable = 'bad json'; path = 'X:\gate\paused.json'; sinceUnix = 0; reason = '' }) -NormalPercent 1 -WindowSeconds 30
    Assert-SelfTestEqual 'an unreadable switch counts as ON, naming its file' $true ($why.Contains('X:\gate\paused.json') -and $why.Contains('counts as ON'))
    $since = [DateTime]::new(2026, 11, 18, 20, 15, 3)
    Assert-SelfTestEqual 'the first line of a wait says what for' 'waiting: x' (Format-TestbedWaitLine -Since $since -Why 'x' -First $true -Now $since)
    Assert-SelfTestEqual 'a run that gives up its place says first that nothing was tested' 'NOT TESTED: gave up its place in the line after 480 minutes. No test ran and nothing is red: queue it again. It waited last because x' (Format-TestbedGaveUp 480 'x')
    $giveUps = @(foreach ($runner in 'Invoke-TestsOnBuildVm.ps1', 'Invoke-LiveTierOnGuest.ps1', 'Invoke-ReleaseRehearsal.ps1') {
        $runnerText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot $runner))
        '{0} {1}' -f [regex]::Match($runnerText, '(?m)^.*\[int\]\s+\$(?:QueueTimeoutMinutes|LeaseWaitMinutes) = (\d+),').Groups[1].Value, $runnerText.Contains('Format-TestbedGaveUp $') })
    Assert-SelfTestEqual 'every runner waits eight hours unless told otherwise, and says that line when it gives up' '480 True|480 True|480 True' ($giveUps -join '|')
    $ownProcess = [System.Diagnostics.Process]::GetCurrentProcess()
    $ownBefore = $ownProcess.PriorityClass
    try {
        $seen = @(foreach ($case in @('BelowNormal', 'Normal', 'AboveNormal')) {
                $ownProcess.PriorityClass = $case
                foreach ($holds in @($true, $false, $false)) { Set-TestbedRunnerPriority $holds; $ownProcess.Refresh(); [string]$ownProcess.PriorityClass }
            })
        Assert-SelfTestEqual 'a runner started low is at normal priority while it holds a machine and low again after it; one started at normal or above stays there' 'Normal,BelowNormal,BelowNormal,Normal,Normal,Normal,AboveNormal,AboveNormal,AboveNormal' ($seen -join ',')
    }
    finally { $ownProcess.PriorityClass = $ownBefore }
    Assert-SelfTestEqual 'every later one since when' '  still waiting, since 20:15:03 (12 min): x' (Format-TestbedWaitLine -Since $since -Why 'x' -First $false -Now $since.AddMinutes(12.5))
    $open = Format-TestbedGateOpen -Look ([pscustomobject]@{ BusyPercent = 97.3; NormalPercent = 41.7; Seconds = 30.2; Note = '' }) -PendingPercent 12.5 -PendingCount 1
    Assert-SelfTestEqual 'a run let through says what it went on' "open - the pause switch is off, and the host's processors were 97 % busy over the last 30 s, 41 % at normal priority or above and 56 % at low priority, which does not count, and 1 VM(s) other runs took in the last 120 s count 12 % more: 54 % is under the 70 % limit" $open

    Write-Host ''
    Write-Host '== the processor budget =='
    Assert-SelfTestEqual 'the test VMs in use may hold half of the host''s logical processors: 16 of 32' 16 (Get-TestbedProcessorBudget 32)
    Assert-SelfTestEqual 'rounded down, and at least one' @('1', '1') @((Get-TestbedProcessorBudget 3), (Get-TestbedProcessorBudget 1))
    $three = @([pscustomobject]@{ Name = 'OutlookAI-Build'; Processors = 4 }, [pscustomobject]@{ Name = 'OutlookAI-Build2'; Processors = 4 }, [pscustomobject]@{ Name = 'OutlookAI-Indexed'; Processors = 6 })
    Assert-SelfTestEqual 'a build VM beside two build VMs and an Outlook guest - 18 - waits' 'the test VMs in use hold 14 of the 16 logical processors they may have together, of this host''s 32 (OutlookAI-Build 4, OutlookAI-Build2 4, OutlookAI-Indexed 6), and OutlookAI-Build3 needs 4 more' (Get-TestbedBudgetVerdict -InUse $three -Candidate 'OutlookAI-Build3' -CandidateProcessors 4 -Budget 16 -HostProcessors 32)
    Assert-SelfTestEqual 'a build VM and two Outlook guests - 16 - start: a release''s whole run, live run and rehearsal' '' (Get-TestbedBudgetVerdict -InUse @($three[0], $three[2]) -Candidate 'OutlookAI-Unindexed' -CandidateProcessors 6 -Budget 16 -HostProcessors 32)
    Assert-SelfTestEqual 'and three build VMs with the Exchange VM' '' (Get-TestbedBudgetVerdict -InUse @($three[0], $three[1], [pscustomobject]@{ Name = 'OutlookAI-Build3'; Processors = 4 }) -Candidate 'OutlookAI-Exchange' -CandidateProcessors 4 -Budget 16 -HostProcessors 32)
    Assert-SelfTestEqual 'a VM larger than the budget still starts when no test VM is in use' '' (Get-TestbedBudgetVerdict -InUse @() -Candidate 'OutlookAI-Big' -CandidateProcessors 20 -Budget 16 -HostProcessors 32)
    Assert-SelfTestEqual 'every testbed VM is counted: the pools'' members and the Exchange VM' 'OutlookAI-Build|OutlookAI-Build2|OutlookAI-Build3|OutlookAI-Indexed|OutlookAI-Indexed3|OutlookAI-Unindexed|OutlookAI-Unindexed3|OutlookAI-Exchange' (@(Get-TestbedVmNames) -join '|')
    $leaseScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-budget-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedLeaseDirectoryOverride = $leaseScratch
    try {
        $ownStart = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()
        $liveUntil = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + 1200
        $leases = [ordered]@{
            'OutlookAI-Build'     = @{ expiresUnix = $liveUntil; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'a run that runs' }
            'OutlookAI-Indexed'   = @{ expiresUnix = $liveUntil; holderPid = 4242; holderHost = $env:COMPUTERNAME; byHand = $true; reason = 'taken by hand' }
            'OutlookAI-Unindexed' = @{ expiresUnix = $liveUntil; holderPid = $PID; holderStartUnix = $ownStart - 3600; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'a run whose process is gone' }
            'OutlookAI-Build2'    = @{ expiresUnix = $liveUntil - 2400; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'expired' }
            'OutlookAI-Build3'    = @{ expiresUnix = $liveUntil; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'the VM about to start' }
            'OutlookAI-Exchange'  = @{ expiresUnix = $liveUntil; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'a VM whose size is not known' }
            'OutlookAI-QSmoke'    = @{ expiresUnix = $liveUntil; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'no testbed VM' }
        }
        foreach ($vm in $leases.Keys) { [System.IO.File]::WriteAllText((Join-Path (Get-TestbedLeaseDirectory) "$vm.lease.json"), ([pscustomobject]$leases[$vm] | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false))) }
        $inUse = @(Get-TestbedVmsInUse -Sizes @{ 'OutlookAI-Build' = [pscustomobject]@{ Processors = 4; HoldsBytes = 6GB }; 'OutlookAI-Indexed' = [pscustomobject]@{ Processors = 6; HoldsBytes = 2GB } } -Except 'OutlookAI-Build3')
        Assert-SelfTestEqual 'in use: a lease whose run runs, one taken by hand, and one whose VM''s size is not known, at the largest - not a lease whose process is gone, one expired, the VM about to start, or a VM not the testbed''s' 'OutlookAI-Build 4|OutlookAI-Indexed 6|OutlookAI-Exchange 6' (@($inUse | ForEach-Object { "$($_.Name) $($_.Processors)" }) -join '|')
        Assert-SelfTestEqual 'each at its realistic size and what it holds now - a VM not known holding nothing' 'OutlookAI-Build 6/6|OutlookAI-Indexed 6/2|OutlookAI-Exchange 8/0' (@($inUse | ForEach-Object { '{0} {1}/{2}' -f $_.Name, ($_.RealisticBytes / 1GB), ($_.HoldsBytes / 1GB) }) -join '|')
    }
    finally {
        $script:TestbedLeaseDirectoryOverride = ''
        Remove-Item -LiteralPath $leaseScratch -Recurse -Force -ErrorAction SilentlyContinue
    }

    Write-Host ''
    Write-Host '== the processor budget goes to the runs in the order they came =='
    $sizes = @{}
    foreach ($vm in @(Get-TestbedVmNames)) { $sizes[$vm] = [pscustomobject]@{ Processors = 6; HoldsBytes = 0L } }
    foreach ($vm in @('OutlookAI-Build', 'OutlookAI-Build2', 'OutlookAI-Build3', 'OutlookAI-Exchange')) { $sizes[$vm].Processors = 4 }
    $ticket = { param($name, $run, [string[]] $wants) [pscustomobject]@{ Name = $name; Run = $run; Candidates = $wants } }
    $heldVms = { param([string[]] $names) @($names | ForEach-Object { [pscustomobject]@{ Name = $_; Processors = $sizes[$_].Processors; RealisticBytes = 6GB; HoldsBytes = 6GB } }) }
    # Each run before with its VM, its processors, and whether it can start now or waits.
    $firstStarts = { param($before, $inUse, $available) (@(Select-TestbedFirstStarts -Before $before -InUse $inUse -Sizes $sizes -Budget 16 -HostProcessors 32 -AvailableBytes $available) | ForEach-Object { "$($_.Name) $($_.Processors) $($_.Run)$(if ($_.Waits) { ' waits' })" }) -join '|' }
    $live = & $ticket '01-1.json' 'live' $TestbedPools['indexed']
    $live2 = & $ticket '02-2.json' 'live2' $TestbedPools['indexed']
    $live3 = & $ticket '03-3.json' 'live3' $TestbedPools['indexed']
    Assert-SelfTestEqual 'a run queued before takes the first VM it can use' 'OutlookAI-Indexed 6 live' (& $firstStarts @($live) (& $heldVms @('OutlookAI-Build', 'OutlookAI-Build2')) 64GB)
    Assert-SelfTestEqual 'the next one the next VM, in the tickets'' order, and a third finds none left' 'OutlookAI-Indexed 6 live|OutlookAI-Indexed3 6 live2' (& $firstStarts @($live3, $live2, $live) @() 64GB)
    Assert-SelfTestEqual 'one whose guests are all busy takes nothing: those after it go on' '' (& $firstStarts @($live) (& $heldVms @('OutlookAI-Indexed', 'OutlookAI-Indexed3')) 64GB)
    Assert-SelfTestEqual 'one the host''s memory does not hold yet waits' 'OutlookAI-Indexed 6 live waits' (& $firstStarts @($live) @() 21GB)
    Assert-SelfTestEqual 'and so does one the processors do not' 'OutlookAI-Indexed 6 live waits' (& $firstStarts @($live) (& $heldVms @('OutlookAI-Unindexed', 'OutlookAI-Unindexed3')) 64GB)
    Assert-SelfTestEqual 'a memory that is not known passes nobody over' 'OutlookAI-Indexed 6 live' (& $firstStarts @($live) @() -1)
    Assert-SelfTestEqual 'a ticket for a VM not the testbed''s takes nothing' '' (& $firstStarts @(,(& $ticket '01-1.json' 'other' @('OutlookAI-QSmoke'))) @() 64GB)
    Assert-SelfTestEqual 'nobody before it: nothing' '' (& $firstStarts @() @() 64GB)

    Write-Host ''
    Write-Host '== a run passes one that waits only where that costs it nothing =='
    # What a run is told that wants $vm, with those of $before in the queue before it.
    $told = {
        param($before, $inUse, $vm, $available)
        $mine = [pscustomobject]@{ Name = $vm; Processors = $sizes[$vm].Processors; RealisticBytes = (Get-TestbedVmRealisticBytes $vm); HoldsBytes = 0L }
        $first = @(Select-TestbedFirstStarts -Before $before -InUse $inUse -Sizes $sizes -Budget 16 -HostProcessors 32 -AvailableBytes $available)
        Get-TestbedTurnVerdict -InUse $inUse -First $first -Vm $mine -Budget 16 -HostProcessors 32 -AvailableBytes $available
    }
    $big = & $ticket '01-1.json' 'big' $TestbedPools['unindexed']
    $bothIndexed = & $heldVms @('OutlookAI-Indexed', 'OutlookAI-Indexed3')
    Assert-SelfTestEqual 'two guests at work, a third waits for 6, and a build run passes it: 12 - 6 + 4 + 6 is 16' '' (& $told @($big) $bothIndexed 'OutlookAI-Build' 64GB)
    Assert-SelfTestEqual 'a second build run does not, for the 16 are in use' 'the test VMs in use hold 16 of the 16 logical processors they may have together, of this host''s 32 (OutlookAI-Indexed 6, OutlookAI-Indexed3 6, OutlookAI-Build 4), and OutlookAI-Build2 needs 4 more' (& $told @($big) (& $heldVms @('OutlookAI-Indexed', 'OutlookAI-Indexed3', 'OutlookAI-Build')) 'OutlookAI-Build2' 64GB)
    Assert-SelfTestEqual 'nor when a guest is free: that room is the waiting run''s, 6 + 4 + 6 + 4 is 20' 'OutlookAI-Unindexed goes to run big, queued before this one: with that, the test VMs would hold 16 of the 16 logical processors they may have together, of this host''s 32 (OutlookAI-Indexed 6, OutlookAI-Build 4, OutlookAI-Unindexed 6), and OutlookAI-Build2 needs 4 more' (& $told @($big) (& $heldVms @('OutlookAI-Indexed', 'OutlookAI-Build')) 'OutlookAI-Build2' 64GB)
    Assert-SelfTestEqual 'beside three build VMs none passes, though 4 are free: one of them gives back too little for both' 'run big, queued before this one, waits for OutlookAI-Unindexed, and with OutlookAI-Exchange taken it would not fit when the first of the test VMs in use is free: 12 - 4 + 4 + 6 is 18 of the 16 logical processors they may have together' (& $told @($big) (& $heldVms @('OutlookAI-Build', 'OutlookAI-Build2', 'OutlookAI-Build3')) 'OutlookAI-Exchange' 64GB)
    Assert-SelfTestEqual 'nor beside a guest and a smaller VM: whichever comes free first must do' 'run big, queued before this one, waits for OutlookAI-Unindexed, and with OutlookAI-Build taken it would not fit when the first of the test VMs in use is free: 11 - 5 + 4 + 6 is 16 of the 15 logical processors they may have together' (Get-TestbedPassVerdict -AtWork @([pscustomobject]@{ Name = 'a'; Processors = 6; RealisticBytes = 0L; HoldsBytes = 0L }, [pscustomobject]@{ Name = 'b'; Processors = 5; RealisticBytes = 0L; HoldsBytes = 0L }) -Waiting ([pscustomobject]@{ Name = 'OutlookAI-Unindexed'; Run = 'big'; Processors = 6; RealisticBytes = 0L; HoldsBytes = 0L }) -Vm ([pscustomobject]@{ Name = 'OutlookAI-Build'; Processors = 4; RealisticBytes = 0L; HoldsBytes = 0L }) -Budget 15)
    $sizes['OutlookAI-Exchange'].Processors = 8
    $bigger = & $ticket '02-2.json' 'bigger' @('OutlookAI-Exchange')
    Assert-SelfTestEqual 'every run it would pass must lose nothing, not only the first' 'run bigger, queued before this one, waits for OutlookAI-Exchange, and with OutlookAI-Build taken it would not fit when the first of the test VMs in use is free: 12 - 6 + 4 + 8 is 18 of the 16 logical processors they may have together' (& $told @($big, $bigger) $bothIndexed 'OutlookAI-Build' 64GB)
    $sizes['OutlookAI-Exchange'].Processors = 4
    Assert-SelfTestEqual 'one that can start by passing goes before those after it' 'OutlookAI-Unindexed 6 big waits|OutlookAI-Build 4 b1' (& $firstStarts @($big, (& $ticket '02-2.json' 'b1' $TestbedPools['build'])) $bothIndexed 64GB)
    $mail = & $ticket '01-1.json' 'mail' @('OutlookAI-Exchange')
    $builds = & $heldVms @('OutlookAI-Build')
    Assert-SelfTestEqual 'the memory by the same rule: 8 GB wait for 23 to become 29, and a build run beside it would leave 15' 'run mail, queued before this one, waits for OutlookAI-Exchange, and with OutlookAI-Build2 taken it would not fit when the first of the test VMs in use is free: the host has 23.0 GB available and gets 6.0 GB back then, all of them together take 14.0 GB more, and 16 GB stay free for the maintainer' (& $told @($mail) $builds 'OutlookAI-Build2' 23GB)
    $builds[0].HoldsBytes = 8GB
    Assert-SelfTestEqual 'and with 8 GB to come back it passes' '' (& $told @($mail) $builds 'OutlookAI-Build2' 23GB)
    Assert-SelfTestEqual 'with no VM at work nothing is to come back, and a run the memory holds goes' '' (& $told @($mail) @() 'OutlookAI-Build' 23GB)
    Assert-SelfTestEqual 'two that can start now but not together: the memory goes to the first' 'OutlookAI-Unindexed goes to run big, queued before this one: with that, the host has 27.0 GB available, and the test VMs will take 6.0 GB more as they grow to their realistic sizes (OutlookAI-Unindexed 6.0 GB more); OutlookAI-Build needs 6.0 GB, and 16 GB stay free for the maintainer' (& $told @($big) @() 'OutlookAI-Build' 27GB)

    # The start itself, on scratch directories: a live run waiting behind three build VMs, and a build run
    # queued after it. The VMs' sizes and a budget of 12 are stand-ins, which end with their block. Memory is
    # no reason to wait here: each VM holds all it needs, and none is kept free.
    $orderScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-order-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedLeaseDirectoryOverride = Join-Path $orderScratch 'leases'
    $script:TestbedQueueDirectoryOverride = Join-Path $orderScratch 'queue'
    $script:TestbedGateDirectoryOverride = Join-Path $orderScratch 'gate'
    try {
        & {
            $asked = New-Object System.Collections.Generic.List[string]
            function Get-TestbedVmSizes { $asked.Add('sizes'); return $sizes }
            function Get-TestbedProcessorBudget { return 12 }
            foreach ($vm in @(Get-TestbedVmNames)) { $sizes[$vm].HoldsBytes = 8GB }
            $TestbedHostReserveBytes = 0L
            $ownStart = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()
            $holdLeases = {
                param([string[]] $names)
                foreach ($f in @(Get-TestbedStateFiles (Get-TestbedLeaseDirectory))) { [void](Remove-TestbedStateFile $f) }
                foreach ($vm in $names) { [System.IO.File]::WriteAllText((Join-Path (Get-TestbedLeaseDirectory) "$vm.lease.json"), ([pscustomobject]@{ expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + 1200; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; byHand = $false; reason = 'a run that runs' } | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false))) }
            }
            $quietLook = [pscustomobject]@{ Go = $true; BusyPercent = 95.0; NormalPercent = 20.0; Seconds = 30.0; Note = '' }
            $try = {
                param($run, $myTicket, $vm)
                $start = Enter-TestbedStart -Look $quietLook -Run $run -VmName $vm -Ticket $myTicket
                Exit-TestbedStart $start
                return "$($start.Go)|$($start.Why)"
            }
            $liveTicket = Join-TestbedQueue -Run 'r-live' -What 'self-test, a live run' -Candidates $TestbedPools['indexed']
            Start-Sleep -Milliseconds 40
            $buildRun = Join-TestbedQueue -Run 'r-build' -What 'self-test, a build run after it' -Candidates $TestbedPools['build']
            & $holdLeases @('OutlookAI-Build2', 'OutlookAI-Build3')
            Assert-SelfTestEqual 'one build VM comes free: the 4 processors do not go to the later build run' 'False|run r-live, queued before this one, waits for OutlookAI-Indexed, and with OutlookAI-Build taken it would not fit when the first of the test VMs in use is free: 8 - 4 + 4 + 6 is 14 of the 12 logical processors they may have together' (& $try 'r-build' $buildRun 'OutlookAI-Build')
            Assert-SelfTestEqual 'that start asked Hyper-V for the VMs'' sizes once' 1 $asked.Count
            & {
                $TestbedHostReserveBytes = 1024TB
                Assert-SelfTestTrue 'the processors are asked before the memory' ((& $try 'r-build' $null 'OutlookAI-Indexed').StartsWith('False|the test VMs in use hold 8 of the 12'))
                function Get-TestbedProcessorBudget { return 64 }
                Assert-SelfTestTrue 'and the memory once they fit' ((& $try 'r-build' $null 'OutlookAI-Indexed').StartsWith('False|the host has '))
            }
            $asked.Clear()
            $loaded = Enter-TestbedStart -Look ([pscustomobject]@{ Go = $true; BusyPercent = 99.0; NormalPercent = 99.0; Seconds = 30.0; Note = '' }) -Run 'r-build' -VmName 'OutlookAI-Build'
            $unnamed = Enter-TestbedStart -Look $quietLook -Run 'r-build'
            Exit-TestbedStart $unnamed
            Assert-SelfTestEqual 'neither a start that the load holds back nor one that names no VM asks Hyper-V anything' 'False|True|0' "$($loaded.Go)|$($unnamed.Go)|$($asked.Count)"
            Assert-SelfTestTrue 'nor yet to the live run, whose guest needs 6' ((& $try 'r-live' $liveTicket 'OutlookAI-Indexed').StartsWith('False|the test VMs in use hold 8 of the 12'))
            & $holdLeases @('OutlookAI-Build2')
            Assert-SelfTestTrue 'a second comes free: the build run still waits' ((& $try 'r-build' $buildRun 'OutlookAI-Build').StartsWith('False|OutlookAI-Indexed goes to run r-live'))
            Assert-SelfTestEqual 'and the live run starts' 'True|' (& $try 'r-live' $liveTicket 'OutlookAI-Indexed')
            & $holdLeases @('OutlookAI-Build2', 'OutlookAI-Indexed', 'OutlookAI-Indexed3')
            Assert-SelfTestTrue 'with both guests busy the budget alone holds the build run back' ((& $try 'r-build' $buildRun 'OutlookAI-Build').StartsWith('False|the test VMs in use hold 16 of the 12'))
            $sizes['OutlookAI-Indexed'].Processors = 2
            $sizes['OutlookAI-Indexed3'].Processors = 2
            Assert-SelfTestEqual 'and where there is room, it starts past the live run, whose guests are busy' 'True|' (& $try 'r-build' $buildRun 'OutlookAI-Build')
            & $holdLeases @()
            Assert-SelfTestEqual 'with room for both, neither waits for the other' 'True|' (& $try 'r-build' $buildRun 'OutlookAI-Build')
            $sizes['OutlookAI-Indexed'].Processors = 6
            $sizes['OutlookAI-Indexed3'].Processors = 6
            & $holdLeases @('OutlookAI-Build2')
            Assert-SelfTestEqual 'a start with no ticket is held back by nobody''s place in the queue' 'True|' (& $try 'r-build' $null 'OutlookAI-Build')
            & {
                function Get-TestbedProcessorBudget { return 16 }
                & $holdLeases @('OutlookAI-Unindexed', 'OutlookAI-Unindexed3')
                Assert-SelfTestEqual 'with 16 and two guests at work the build run passes the live run, which cannot start' 'True|' (& $try 'r-build' $buildRun 'OutlookAI-Build')
                & $holdLeases @('OutlookAI-Unindexed', 'OutlookAI-Unindexed3', 'OutlookAI-Build')
                Assert-SelfTestTrue 'the next one finds the 16 in use' ((& $try 'r-build' $buildRun 'OutlookAI-Build2').StartsWith('False|the test VMs in use hold 16 of the 16'))
                & $holdLeases @('OutlookAI-Unindexed3', 'OutlookAI-Build')
                Assert-SelfTestTrue 'a guest comes free: the live run is first' ((& $try 'r-build' $buildRun 'OutlookAI-Build2').StartsWith('False|OutlookAI-Indexed goes to run r-live'))
                Assert-SelfTestEqual 'and starts' 'True|' (& $try 'r-live' $liveTicket 'OutlookAI-Indexed')
            }
            Exit-TestbedQueue $liveTicket
            Assert-SelfTestEqual 'and once the live run has left the queue, the build run starts' 'True|' (& $try 'r-build' $buildRun 'OutlookAI-Build')
            Exit-TestbedQueue $buildRun
        }
    }
    finally {
        $script:TestbedLeaseDirectoryOverride = ''
        $script:TestbedQueueDirectoryOverride = ''
        $script:TestbedGateDirectoryOverride = ''
        $TestbedLoadReadings.Clear()
        Remove-Item -LiteralPath $orderScratch -Recurse -Force -ErrorAction SilentlyContinue
    }

    Write-Host ''
    Write-Host '== the memory budget =='
    Assert-SelfTestEqual 'realistic sizes: a build VM 6 GB, an Outlook guest 6, the Exchange VM 8, a name no pool lists the largest' @('6', '6', '6', '6', '8', '8') @(@('OutlookAI-Build', 'OutlookAI-Build3', 'OutlookAI-Indexed', 'OutlookAI-Unindexed3', 'OutlookAI-Exchange', 'OutlookAI-Spare') | ForEach-Object { (Get-TestbedVmRealisticBytes $_) / 1GB })
    Assert-SelfTestEqual 'and 16 GB stay free for the maintainer' 16 ($TestbedHostReserveBytes / 1GB)
    $growing = @([pscustomobject]@{ Name = 'OutlookAI-Build'; RealisticBytes = 6GB; HoldsBytes = 6GB }, [pscustomobject]@{ Name = 'OutlookAI-Indexed'; RealisticBytes = 6GB; HoldsBytes = 2GB })
    Assert-SelfTestEqual 'a build VM starts while 40 GB are available beside a guest that will grow 4 GB more' '' (Get-TestbedMemoryVerdict -AvailableBytes 40GB -InUse $growing -Candidate 'OutlookAI-Build2' -CandidateBytes 6GB)
    Assert-SelfTestEqual 'and waits with 24, counting the guest''s growth before it shows in the free memory' 'the host has 24.0 GB available, and the test VMs in use will take 4.0 GB more as they grow to their realistic sizes (OutlookAI-Indexed 4.0 GB more); OutlookAI-Build2 needs 6.0 GB, and 16 GB stay free for the maintainer' (Get-TestbedMemoryVerdict -AvailableBytes 24GB -InUse $growing -Candidate 'OutlookAI-Build2' -CandidateBytes 6GB)
    Assert-SelfTestEqual 'a VM holding more than its realistic size takes nothing back' '' (Get-TestbedMemoryVerdict -AvailableBytes 22GB -InUse @([pscustomobject]@{ Name = 'OutlookAI-Indexed'; RealisticBytes = 6GB; HoldsBytes = 7GB }) -Candidate 'OutlookAI-Build' -CandidateBytes 6GB)
    Assert-SelfTestEqual 'with none in use, a VM waits until its size and the 16 GB fit' 'the host has 21.0 GB available; OutlookAI-Exchange needs 8.0 GB, and 16 GB stay free for the maintainer' (Get-TestbedMemoryVerdict -AvailableBytes 21GB -InUse @() -Candidate 'OutlookAI-Exchange' -CandidateBytes 8GB)
    & {
        $asked = New-Object System.Collections.Generic.List[string]
        $id = '11111111-2222-3333-4444-555555555555'
        Set-Item function:local:Get-TestbedVms { param([string[]] $Name) return [pscustomobject]@{ Name = 'OutlookAI-Build'; Id = $id } }
        Set-Item function:local:Get-TestbedCimSession { return $null }
        function Get-CimInstance { param($CimSession, [string] $Namespace, [string] $Query, $ErrorAction) $asked.Add($Query); return [pscustomobject]@{ Name = $id; NumberOfProcessors = 4; MemoryUsage = 6144 } }
        $script:TestbedVmIdsByName = $null
        try { $read = Get-TestbedVmSizes } finally { $script:TestbedVmIdsByName = $null }
        Assert-SelfTestEqual 'the sizes are read with one query of Hyper-V, for what is used and for the testbed''s VMs alone' "SELECT Name, NumberOfProcessors, MemoryUsage FROM Msvm_SummaryInformation WHERE Name='$id'" ($asked -join ' | ')
        Assert-SelfTestEqual 'the processors, and the memory in bytes' "4 $(6GB)" "$($read['OutlookAI-Build'].Processors) $($read['OutlookAI-Build'].HoldsBytes)"
    }

    Write-Host ''
    Write-Host '== the switch, the starts and the waiting runs, on a scratch directory =='
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-gate-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedGateDirectoryOverride = $scratch
    try {
        Assert-SelfTestEqual 'the gate lives where it is pointed' $scratch (Get-TestbedGateDirectory)
        $firstLineLog = Join-Path $scratch 'gave-up.log'
        New-Item -ItemType Directory -Force -Path $scratch | Out-Null
        [System.IO.File]::WriteAllText($firstLineLog, "[20:00:00] waiting`r`n")
        Add-LogFirstLine $firstLineLog 'NOT TESTED'
        Assert-SelfTestEqual 'a run that gave up its place puts that line in front of all its log says' "NOT TESTED`r`n[20:00:00] waiting`r`n" ([System.IO.File]::ReadAllText($firstLineLog))
        Assert-SelfTestEqual 'no file: the switch is off' $true ($null -eq (Get-TestbedPause))
        $on = Set-TestbedPauseOn -Reason 'gaming'
        Assert-SelfTestEqual 'on: read back with its reason' 'True|gaming' "$($on.paused)|$($on.reason)"
        Assert-SelfTestEqual 'and since now' $true ([Math]::Abs([DateTimeOffset]::UtcNow.ToUnixTimeSeconds() - [long]$on.sinceUnix) -le 5)
        $sinceBefore = [long]$on.sinceUnix
        [System.IO.File]::WriteAllText((Join-Path $scratch 'paused.json'), (([ordered]@{ paused = $true; sinceUnix = $sinceBefore - 600; sinceUtc = ''; reason = 'gaming' }) | ConvertTo-Json))
        $again = Set-TestbedPauseOn
        Assert-SelfTestEqual 'turned on again: the first moment and the reason are kept' "$($sinceBefore - 600)|gaming" "$($again.sinceUnix)|$($again.reason)"
        Assert-SelfTestEqual 'off: it was on' $true (Set-TestbedPauseOff)
        Assert-SelfTestEqual 'and is off now' $true ($null -eq (Get-TestbedPause))
        Assert-SelfTestEqual 'off again: it was not on' $false (Set-TestbedPauseOff)
        [System.IO.File]::WriteAllText((Join-Path $scratch 'paused.json'), '{ "paused": tr')
        $bad = Get-TestbedPause
        Assert-SelfTestEqual 'a half-written switch is read as ON, with why' $true ($null -ne $bad -and [string]$bad.unreadable -ne '')
        [void](Set-TestbedPauseOff)
        Assert-SelfTestEqual 'and -Off deletes it' $true ($null -eq (Get-TestbedPause))

        Assert-SelfTestEqual 'no starts file: no starts' 0 @(Read-TestbedStarts).Count
        Write-TestbedStarts @([pscustomobject]@{ unix = 5; share = 12.5; vm = 'OutlookAI-Build'; run = 'a' })
        Assert-SelfTestEqual 'one start is written as an array of one and read back as one' $true (([System.IO.File]::ReadAllText((Join-Path $scratch 'starts.json'))).TrimStart().StartsWith('[') -and @(Read-TestbedStarts).Count -eq 1)
        Write-TestbedStarts @()
        # Without its white space: Windows PowerShell 5.1 writes an empty array as '[', two line breaks
        # and ']', where PowerShell 7 writes '[]'.
        Assert-SelfTestEqual 'none is written as an empty array' '[]' (([System.IO.File]::ReadAllText((Join-Path $scratch 'starts.json'))) -replace '\s', '')
        [System.IO.File]::WriteAllText((Join-Path $scratch 'starts.json'), 'not json')
        Assert-SelfTestEqual 'an unreadable starts file is no starts' 0 @(Read-TestbedStarts).Count
        Write-TestbedStarts @()

        Set-TestbedWaiting -What 'build run r1' -Why 'the testbed is paused' -Since ([DateTime]::Now.AddMinutes(-3))
        $w = @(Get-TestbedWaiting)
        Assert-SelfTestEqual 'a waiting run is listed: what, why and since when' "1|build run r1|the testbed is paused|$PID" ("{0}|{1}|{2}|{3}" -f $w.Count, $w[0].what, $w[0].why, $w[0].pid)
        Remove-TestbedWaiting
        Assert-SelfTestEqual 'and is gone when its wait ends' 0 @(Get-TestbedWaiting).Count
        $stale = [ordered]@{ pid = $PID; processStartUnix = 1; what = 'a run that was stopped'; why = 'x'; sinceUnix = 1; updatedUnix = 1 }
        [System.IO.File]::WriteAllText((Join-Path (Join-Path $scratch 'waiting') '424242.json'), ($stale | ConvertTo-Json))
        Assert-SelfTestEqual 'one whose process is gone - or is another process now - is dropped, not listed' '0|False' ("{0}|{1}" -f @(Get-TestbedWaiting).Count, (Test-Path -LiteralPath (Join-Path (Join-Path $scratch 'waiting') '424242.json')))
        # A record that goes between the list and the read is passed over and throws nothing.
        Set-TestbedWaiting -What 'a self-test run' -Why 'the switch' -Since (Get-Date)
        $waitingDir = Join-Path (Get-TestbedGateDirectory) 'waiting'
        $listed = @(Get-TestbedStateFiles $waitingDir)
        Remove-TestbedWaiting
        $threw = ''
        $read = @()
        try { $read = @(Read-TestbedLiveRecords -Paths $listed) } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'a waiting record deleted between the list and the read is passed over, and nothing throws' '1|0|' ("{0}|{1}|{2}" -f $listed.Count, $read.Count, $threw)

        Write-Host ''
        Write-Host '== this machine''s processor times, read for real =='
        $reading = Get-HostProcessorTimes
        Assert-SelfTestEqual 'Windows answers: idle within idle-or-low-priority, within the clock' $true ($null -ne $reading -and $reading.Idle -ge 0 -and $reading.Idle -le $reading.Free -and $reading.Free -le $reading.Total)
        if ($null -eq $reading) { Write-Host "       ($TestbedLoadReadError)" }
        $m = Measure-HostBusy -WindowSeconds 1
        Assert-SelfTestEqual 'a first look waits out its window and reads both shares, 0 to 100 %' $true ($null -ne $m -and $m.Seconds -ge 0.9 -and $m.BusyPercent -ge 0 -and $m.BusyPercent -le 100 -and $m.NormalPercent -ge 0 -and $m.NormalPercent -le 100)
        $t0 = Get-Date
        $m2 = Measure-HostBusy -WindowSeconds 1
        Assert-SelfTestEqual 'the next look at once, from the readings kept' $true ($null -ne $m2 -and ((Get-Date) - $t0).TotalSeconds -lt 0.9 -and $m2.Seconds -ge 1)

        Write-Host ''
        Write-Host '== what low priority is, on this machine for real: every processor kept busy, at one priority after another =='
        # One busy loop a processor, each this same shell at the priority named. Low work gives way to
        # whatever else runs here just then, so it gets five windows of 3 s to show; one is proof, because
        # work that counts would fill every one of them.
        $shellExe = (Get-Process -Id $PID).Path
        foreach ($case in @(@{ Class = 'BelowNormal'; Low = $true }, @{ Class = 'Normal'; Low = $false })) {
            $loops = @()
            try {
                for ($i = 0; $i -lt [Environment]::ProcessorCount; $i++) {
                    $p = Start-Process -FilePath $shellExe -ArgumentList '-NoProfile', '-NonInteractive', '-Command', '$until = [DateTime]::UtcNow.AddSeconds(60); while ([DateTime]::UtcNow -lt $until) { }' -NoNewWindow -PassThru
                    $loops += $p
                    $p.PriorityClass = $case.Class
                }
                # The window begins once every loop has run a while: their start is work too.
                $until = [DateTime]::UtcNow.AddSeconds(30)
                while ([DateTime]::UtcNow -lt $until -and @($loops | Where-Object { $_.Refresh(); $_.TotalProcessorTime.TotalSeconds -lt 1.5 }).Count -gt 0) { Start-Sleep -Milliseconds 200 }
                $asExpected = $false
                for ($i = 0; $i -lt 5 -and -not $asExpected; $i++) {
                    $TestbedLoadReadings.Clear()
                    $m = Measure-HostBusy -WindowSeconds 3
                    if ($case.Low) { $asExpected = $m.BusyPercent -ge 80 -and $m.NormalPercent -le 50 }
                    else { $asExpected = $m.BusyPercent -ge 80 -and $m.NormalPercent -ge 80 }
                }
            }
            finally { foreach ($p in $loops) { try { $p.Kill() } catch { }; $p.Dispose() } }
            $does = 'fills the processors and counts'
            if ($case.Low) { $does = 'fills the processors and does not count' }
            Assert-SelfTestEqual "work at $($case.Class) $does - $(Format-TestbedLoad $m.BusyPercent $m.NormalPercent $m.Seconds)" $true $asExpected
        }
        $TestbedLoadReadings.Clear()

        Write-Host ''
        Write-Host '== the gate, end to end on the scratch directory =='
        $look = Test-TestbedGate -LimitPercent 101 -WindowSeconds 1
        Assert-SelfTestEqual 'switch off, any load under 101 %: go' 'True|' "$($look.Go)|$($look.Why)"
        $look = Test-TestbedGate -LimitPercent 0 -WindowSeconds 1
        Assert-SelfTestEqual 'under a 0 % limit: wait, for the load' $true ((-not $look.Go) -and $look.Why.Contains('not under the 0 % limit'))
        [void](Set-TestbedPauseOn -Reason 'self-test')
        $t0 = Get-Date
        $look = Test-TestbedGate -LimitPercent 101 -WindowSeconds 1
        Assert-SelfTestEqual 'switch on: wait, for the switch, without measuring' $true ((-not $look.Go) -and $look.Paused -and $look.Why.Contains("('self-test')") -and ((Get-Date) - $t0).TotalSeconds -lt 0.9)
        $said = New-Object System.Collections.Generic.List[string]
        $waited = Wait-TestbedGate -Run 'r-wait' -What 'a self-test wait' -TimeoutMinutes 0 -Say { param($line) $said.Add($line) } -LimitPercent 101 -WindowSeconds 1 -PollSeconds 1
        Assert-SelfTestEqual 'a wait that runs out says no, and why' $true ((-not $waited.Go) -and $waited.Why.Contains('paused'))
        Assert-SelfTestEqual 'having said once what it waited for' $true ($said.Count -eq 1 -and $said[0].StartsWith('waiting: the testbed is paused'))
        Assert-SelfTestEqual 'and no longer listed as waiting' 0 @(Get-TestbedWaiting).Count
        [void](Set-TestbedPauseOff)
        $waited = Wait-TestbedGate -Run 'r-wait' -What 'a self-test wait' -TimeoutMinutes 0 -Say { param($line) $said.Add($line) } -LimitPercent 101 -WindowSeconds 1 -PollSeconds 1
        Assert-SelfTestEqual 'switch off: the wait ends at once' 'True|0' ("{0}|{1}" -f $waited.Go, [int]$waited.WaitedSeconds)
        & {
            $slept = New-Object System.Collections.Generic.List[string]
            Set-Item function:local:Wait-TestbedChange { param([int] $Seconds) $slept.Add("$Seconds s"); if ($slept.Count -eq 2) { [void](Set-TestbedPauseOff) } }
            [void](Set-TestbedPauseOn -Reason 'self-test')
            $waited = Wait-TestbedGate -Run 'r-wait' -What 'a self-test wait' -TimeoutMinutes 5 -Say { param($line) $said.Add($line) } -LimitPercent 101 -WindowSeconds 1
            Assert-SelfTestEqual 'between looks a waiting run sleeps on the testbed''s files, 30 s at most, and goes on with the first look that lets it' 'True|30 s, 30 s' "$($waited.Go)|$($slept -join ', ')"
        }

        # The start, under the gate's claim, which TestbedLeasePath.ps1 keeps in the machine's own leases
        # directory.
        $quiet = [pscustomobject]@{ Go = $true; BusyPercent = 95.0; NormalPercent = 60.0; Seconds = 30.0; Note = '' }
        $first = Enter-TestbedStart -Look $quiet -Run 'r-first'
        try {
            Assert-SelfTestEqual 'a quiet host: the run may start, and holds the claim' 'True|True' ("{0}|{1}" -f $first.Go, ($null -ne $first.Claim))
            Register-TestbedStart -Start $first -Run 'r-first' -VmName 'OutlookAI-Build2' -VmProcessors 4
        }
        finally { Exit-TestbedStart $first }
        Assert-SelfTestEqual 'its start is written, at the VM''s share of this machine' ('OutlookAI-Build2|' + [Math]::Round((Get-VmSharePercent 4 ([Environment]::ProcessorCount)), 2)) "$(@(Read-TestbedStarts)[0].vm)|$(@(Read-TestbedStarts)[0].share)"
        Assert-SelfTestEqual 'and the claim is let go' $true ($null -eq $first.Claim)
        $share = [Math]::Round((Get-VmSharePercent 4 ([Environment]::ProcessorCount)), 2)
        $busyLook = [pscustomobject]@{ Go = $true; BusyPercent = 95.0; NormalPercent = (70.5 - $share); Seconds = 30.0; Note = '' }
        $second = Enter-TestbedStart -Look $busyLook -Run 'r-second'
        Assert-SelfTestEqual 'the next run counts it, and is told to wait - holding no claim' $true ((-not $second.Go) -and $null -eq $second.Claim -and $second.Why.Contains('1 VM(s) other runs took'))
        $own = Enter-TestbedStart -Look $busyLook -Run 'r-first'
        try { Assert-SelfTestEqual 'a run does not count its own start' 'True|0' ("{0}|{1}" -f $own.Go, $own.PendingCount) }
        finally { Exit-TestbedStart $own }
        [void](Set-TestbedPauseOn)
        $paused = Enter-TestbedStart -Look $quiet -Run 'r-third'
        Assert-SelfTestEqual 'the switch turned on since the look still stops the start' $true ((-not $paused.Go) -and $paused.Why.Contains('paused'))
        [void](Set-TestbedPauseOff)
    }
    finally {
        $script:TestbedGateDirectoryOverride = ''
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }

    Write-Host ''
    Write-Host '== the documents name this command =='
    $repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    $agents = [System.IO.File]::ReadAllText((Join-Path $repo 'AGENTS.md'))
    $sectionAt = $agents.IndexOf('## Test VMs stay saved unless in use')
    $section = ''
    if ($sectionAt -ge 0) { $section = $agents.Substring($sectionAt); $next = $section.IndexOf("`n## ", 5); if ($next -gt 0) { $section = $section.Substring(0, $next) } }
    Assert-SelfTestEqual 'AGENTS.md''s "Test VMs stay saved unless in use" gives the switch, both ways' $true ($section.Contains("$Command -On") -and $section.Contains("$Command -Off"))
    Assert-SelfTestEqual 'and the load limit, at normal priority or above' $true (($section -replace '\s+', ' ').Contains('70 % busy or more with work at normal priority or above'))
    $readme = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\README.md'))
    Assert-SelfTestEqual 'Testbed/README.md gives it too' $true ($readme.Contains("$Command -On") -and $readme.Contains("$Command -Off"))

    Write-Host ''
    Write-Host 'NOT COVERED HERE: the runners waiting at the gate, which needs Hyper-V - their own -SelfTest pins where they look, and a real run covers the rest.'
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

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
