# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    The testbed's LOAD LIMIT and PAUSE SWITCH (Q195 (e), decided by the maintainer 2026-11-18): whether
    a test run may start now. Dot-sourced by both runners, New-TestbedClone.ps1 and
    Set-TestbedPause.ps1, so that they cannot disagree.

.DESCRIPTION
    WHY. Every runner started its VM the moment one was free. With every pool member busy, the host's
    32 logical processors read 82 to 100 % busy (Docs/live-tier-on-the-vm.md section 4.7): the
    maintainer's own work slowed down, and every run took about twice as long.

    THE LOAD LIMIT. A run starts only while the host's processors are less than 70 % busy over the
    last 30 seconds with work at normal priority or above. Work at low priority does not count (question
    268, decided by the maintainer 2026-12-28): Windows takes a processor away from it as soon as
    anything else wants one, so a program that fills the PC that way holds nobody back - and until that
    day one did: 18 workers at below-normal priority kept every test run waiting for hours. Otherwise the
    run waits, says what for and since when, and holds no VM's lock or lease while it waits. A run starts:
      - in Invoke-TestsOnBuildVm.ps1, when it takes a build VM - looked at on every turn of its queue;
      - in Invoke-LiveTierOnGuest.ps1, before it builds the commit's payloads on this host, and again
        when it takes a guest - on every turn of its lease wait;
      - in New-TestbedClone.ps1 -Execute, before it takes the source to export it.
    NOTHING HOLDS THE LIVE RUNS' BUILDS APART, and nothing needs to (2026-12-28): what an agent starts on this
    PC runs below normal priority, which the limit does not count, and with the host 90 to 100 % busy six
    builds at once took 8 to 11 minutes each, four or five 3 to 6, one or two 3 to 11 (runbook section 4.13).
    One at a time was built that night and taken out again: six would have taken half an hour.
    A VM another run took in the last 120 seconds counts at its full size - its virtual processors'
    share of the host's - on top of what was measured, because that long passes before a new run's load
    shows in a 30-second measurement. Without it, every run that waited would start in the second the
    load dipped, and the host would be back at 100 %. Taking a VM - reading those starts, deciding, and
    writing its own - is one step, under TestbedLeasePath.ps1's Enter-TestbedLeaseClaim on a name no VM
    has, held for that moment only.

    THE PAUSE SWITCH. `Set-TestbedPause.ps1 -On`: no new run starts until `Set-TestbedPause.ps1 -Off`.
    Runs already going finish - nothing is stopped, saved or killed. The janitor and the idle-saver go
    on as before: they put VMs away and start nothing.

    WHAT IS MEASURED. Two of Windows' own processor counters, over the same window (pdh.dll, by their
    English names, which work in any language):
      - % Processor Time, busy in all: the share of time the logical processors were not idle. The figure
        GetSystemTimes gives, which the limit was on until 2026-12-28.
      - % Priority Time, the one the limit is on: the share of time they ran threads that are not low
        priority. The kernel adds it up per processor as it runs the threads, so it counts a process that
        starts, ends or changes priority inside the window, and one whose times nobody may read, for
        exactly what it did. A list of the processes and their times at each end of the window does not:
        in 30 s 1,085 processes ended, 1,067 of them low priority - the agents' short-lived shells and
        tools - and 18 points of the host's time belonged to no process on either list.
    WHERE LOW ENDS: a thread below priority 8, the normal one. Measured 2026-12-28 on one processor of
    this host with a busy thread of each kind: a thread at 7, whether of a normal-priority process or of a
    below-normal one, does not count, and a thread at 8 does. So a below-normal (6) or idle (4) process
    does not count, a low-priority background thread of a normal program does not either, and interrupts
    do.
    THE VMs show in both counters only under the hypervisor's ROOT scheduler, which this host runs (the
    System log's Hyper-V-Hypervisor event 2, "scheduler type is 0x4", client Windows' default): their
    virtual processors run as the host's own threads. Measured 2026-11-18 over one 10-second window:
    83.3 % busy here, and 85.3 % by the hypervisor's own logical-processor counter, of which the guests'
    virtual processors were 29.2 points and the host's 56.0 - the rest is the hypervisor itself. Under the
    core scheduler the VMs would not show here at all.
    A VM THAT WORKS HARD COUNTS FOR ABOUT A THIRD TO A HALF, and that is right. Windows moves each of its
    virtual processors' threads between priority 15 and priority 1 as it uses its processor: over a night
    of test runs those threads spent 52 % of their time at 1 (2026-11-20), and over eight windows of
    2026-12-28 about a third of the VMs' work showed at normal priority or above. At 1 a VM gives way to
    every other program, low-priority ones included, so that part is low-priority work like any other:
    beside 32 busy below-normal threads a build VM with four busy virtual processors did 3,098, 4,782 and
    9,422 units of work a second in three measurements, against 8,600 to 9,900 without them. What bounds the
    VMs is the processor budget and the starts of the last 120 seconds, below, and neither rests on this
    measurement.
    Task Manager's figure is % Processor Utility, which weighs frequency boost in and read 81 % where
    % Processor Time read 62 %: the limit is on time busy.

    WHY 30 SECONDS. At about 60 % busy, sampled every second for four minutes on 2026-11-18, 10-second
    averages swung between 40 and 80 % and were at or over 70 % in 7 looks of 37; 30-second ones stayed
    between 47 and 73 %. A run's first look takes those 30 seconds. A run that waits looks again on every
    turn, at the last 30 seconds of its own readings, without waiting them out again.

    FAILURE DIRECTIONS, each chosen so that the wrong answer is visible:
      - A pause file that is there and cannot be read counts as ON, and the run names the file: a switch
        half-written must not let runs in. `-Off` deletes it.
      - Processor times that cannot be read, either of the two, let the run start, as every run started
        before this existed, and the run says so: a broken measurement must not stop every agent's testing.
      - A record of recent starts that cannot be read counts as none.
      - The claim on the starts not had within 10 s reads as "another run is taking a VM just now": the
        run lets go of what it holds and waits one more turn.

    WHERE ITS STATE LIVES. Machine-wide, beside the leases, because every checkout's runner reads it:
    %SystemDrive%\OutlookAI-Testbed\gate\ - paused.json while the switch is on, starts.json with the VMs
    taken in the last 120 s, and waiting\<pid>.json for every run that waits, which Set-TestbedPause.ps1
    lists. Nothing in it is secret; the switch records when it was turned on and the reason given, not
    who turned it on.

    NOTHING RUNS IN THE BACKGROUND for any of it: no task, no service, no sampling process. A run
    measures in its own process, while it waits.
#>

. (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
# The pools and the waits (TestbedPool.ps1): a run that waits at the gate sleeps as a queued run does,
# on the testbed's files (Wait-TestbedChange), never on a timer of its own.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')
# Get-LeaseHolderState: whether a lease's holder still has it, which the processor budget asks of every
# testbed VM's lease (THE PROCESSOR BUDGET, below).
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

# The decision's numbers. Set-TestbedPause.ps1 -SelfTest pins them.
$TestbedLoadLimitPercent = 70       # a run starts only while work at normal priority or above keeps the host less busy than this
# THE PROCESSOR BUDGET (237 (a), decided on the maintainer's behalf 2026-11-30): the test VMs in use may hold
# at most this share of the host's logical processors together - 16 of the testbed host's 32 - on top of the
# load limit. Under Windows 11's root scheduler Hyper-V's own caps and weights are not enforced, and a VM's
# virtual processors run above every program of the maintainer's whenever they have used little lately -
# about half the time under load, the banner - so the testbed bounds how many it runs at once instead: the
# other half of the host never runs a test VM. Three eighths, 12, until 2026-12-28, when four busy normal
# threads were measured beside test VMs at work, on a full host: they got 92 to 97 % of a processor each
# (runbook section 4.13). It is given out in the order the runs came, and a run passes one before it only
# where that costs that one nothing (Select-TestbedFirstStarts).
$TestbedVmProcessorShare = 0.5
# THE MEMORY BUDGET (236 (d), decided on the maintainer's behalf 2026-11-30, and how it counts
# 2026-12-15): before a VM starts, the memory the host has available must cover the
# new VM and what the test VMs in use will still take as they grow to their realistic sizes, with 16 GB
# (TestbedPool.ps1's $TestbedHostReserveBytes) kept free for the maintainer. Realistic is what a VM holds
# once a run has it going: a build VM its static 6 GB, the Exchange VM its static 8 GB, an Outlook guest
# about 6 GB of its dynamic memory - it resumes at about 2.5 GB, and held 3.9 to 5.0 GB in the live runs
# measured on 2026-12-15 - where today's check counted an Outlook guest at its 12 GB startup memory.
$TestbedVmRealisticBytes = [ordered]@{ build = 6GB; indexed = 6GB; unindexed = 6GB; exchange = 8GB }
$TestbedLoadWindowSeconds = 30      # over the last this many seconds
$TestbedStartSettleSeconds = 120    # a VM taken counts at its full size for this long
# The claim that makes reading the recent starts and writing one a single step: TestbedLeasePath.ps1's,
# on a name no VM has, so that it is no lease of anything.
$TestbedGateClaimName = 'OutlookAI-TestbedGate'
# Set-TestbedPause.ps1 -SelfTest points the gate at a scratch directory; empty, it is the machine's.
$TestbedGateDirectoryOverride = ''
# This process's readings of the host's processor times, oldest first, two windows at most.
$TestbedLoadReadings = New-Object System.Collections.Generic.List[object]
$TestbedLoadReadError = ''

# Where the gate keeps its state: gate\ beside the leases' directory.
function Get-TestbedGateDirectory {
    $dir = [string]$TestbedGateDirectoryOverride
    if (-not $dir) { $dir = Join-Path (Split-Path -Parent (Get-TestbedLeaseDirectory)) 'gate' }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    return $dir
}

# =============================================================================================
# PURE. Set-TestbedPause.ps1 -SelfTest pins every one.
# =============================================================================================

# The busy share between two readings of the processor times, in percent, from 0 to 100 - or $null
# when no processor time passed between them: busy in all, or -AtNormalPriority, with work at normal
# priority or above only, for which the time spent on low-priority work is as free as idle time.
function Get-BusyPercent {
    param([object] $From, [object] $To, [switch] $AtNormalPriority)
    if ($null -eq $From -or $null -eq $To) { return $null }
    $total = [double]([long]$To.Total - [long]$From.Total)
    if ($total -le 0) { return $null }
    $free = [double]([long]$To.Idle - [long]$From.Idle)
    if ($AtNormalPriority) { $free = [double]([long]$To.Free - [long]$From.Free) }
    return [Math]::Max(0.0, [Math]::Min(100.0, 100.0 * (1.0 - ($free / $total))))
}

# The reading a look at the last $WindowSeconds starts from: the newest one at least that old. $null
# when there is none - or when that one is more than twice that old, so that a look never reaches back
# past a gap such as a run's own build, and a fresh window is waited out instead.
function Select-LoadBaseline {
    param([object[]] $Readings, [DateTime] $Now, [int] $WindowSeconds)
    $base = $null
    foreach ($r in @($Readings)) {
        if ($null -eq $r) { continue }
        if (($Now - [DateTime]$r.When).TotalSeconds -lt $WindowSeconds) { continue }
        if ($null -eq $base -or [DateTime]$r.When -gt [DateTime]$base.When) { $base = $r }
    }
    if ($null -ne $base -and ($Now - [DateTime]$base.When).TotalSeconds -gt 2 * $WindowSeconds) { return $null }
    return $base
}

# What the VMs other runs took in the last $SettleSeconds add to a measurement: their shares summed, and
# how many. A start that cannot be read, has expired, or is this run's own does not count.
function Get-PendingStarts {
    param([object[]] $Starts, [long] $NowUnix, [int] $SettleSeconds = $TestbedStartSettleSeconds, [string] $ExceptRun = '')
    $percent = 0.0
    $count = 0
    foreach ($s in @($Starts)) {
        if ($null -eq $s) { continue }
        $at = 0L
        $share = 0.0
        try { $at = [long]$s.unix; $share = [double]$s.share } catch { continue }
        $age = $NowUnix - $at
        if ($at -le 0 -or $share -le 0 -or $age -ge $SettleSeconds -or $age -lt -$SettleSeconds) { continue }
        if ($ExceptRun -and [string]$s.run -ceq $ExceptRun) { continue }
        $percent += $share
        $count++
    }
    return [pscustomobject]@{ Percent = $percent; Count = $count }
}

# A VM's share of the host, in percent: its virtual processors over the host's logical ones.
function Get-VmSharePercent {
    param([int] $VmProcessors, [int] $HostProcessors)
    if ($HostProcessors -lt 1) { return 0.0 }
    if ($VmProcessors -lt 1) { $VmProcessors = 1 }
    return [Math]::Min(100.0, 100.0 * $VmProcessors / $HostProcessors)
}

# 237 (a): how many of the host's logical processors the test VMs in use may hold together - the share,
# rounded down: 16 of 32 - and at least one.
function Get-TestbedProcessorBudget {
    param([int] $HostProcessors, [double] $Share = $TestbedVmProcessorShare)
    return [int][Math]::Max(1, [Math]::Floor($HostProcessors * $Share))
}

# THE PROCESSOR BUDGET'S DECISION (237 (a)): '' when $Candidate's $CandidateProcessors fit beside the test
# VMs in use - each a Name and its Processors - within $Budget, or what the run waits for. A VM may always
# start while no test VM is in use, so that one larger than the budget is never shut out for good.
function Get-TestbedBudgetVerdict {
    param([object[]] $InUse, [string] $Candidate, [int] $CandidateProcessors, [int] $Budget, [int] $HostProcessors)
    $vms = @($InUse | Where-Object { $null -ne $_ })
    if ($vms.Count -eq 0) { return '' }
    $held = 0
    foreach ($v in $vms) { $held += [int]$v.Processors }
    if ($held + $CandidateProcessors -le $Budget) { return '' }
    $list = (@($vms | ForEach-Object { "$($_.Name) $($_.Processors)" }) -join ', ')
    return ("the test VMs in use hold {0} of the {1} logical processors they may have together, of this host's {2} ({3}), and {4} needs {5} more" -f $held, $Budget, $HostProcessors, $list, $Candidate, $CandidateProcessors)
}

# FIRST COME, FIRST SERVED, OVER ALL KINDS OF TEST VM (2026-12-28). The queue alone (TestbedPool.ps1) keeps
# the order among the runs that want the same VMs, and until this day whichever run looked first took the
# processors another gave back: with three build VMs holding all 12 there were and more build runs queued,
# no Outlook guest could start - 4 free processors fit a build VM and not a guest, which needs 6 - and ten
# live runs waited at 04:19 that night.
# AND A RUN MAY PASS ONE THAT WAITS, WHEN THAT ONE LOSES NOTHING BY IT (the same day, decided on the
# maintainer's behalf): at 17:25 two guests held 12 of the 16, a third guest's run was first in line for 6, and
# behind it ten build runs of 4 stood still with 4 processors free. Get-TestbedPassVerdict has the rule.
# So: where the runs of $Before - the tickets before this run's - stand, in their order: each with the first
# VM it can use that nobody has ($InUse) and no run before it takes, its Processors and the Run, and in Waits
# what it waits for: '' when it can start now. One whose VMs are all busy is passed over: its VM gives
# back what it needs. A ticket for a VM that $Sizes does not know, not the testbed's, takes nothing. Pure.
function Select-TestbedFirstStarts {
    param([object[]] $Before, [object[]] $InUse, [hashtable] $Sizes, [int] $Budget, [int] $HostProcessors, [long] $AvailableBytes = -1)
    $first = @()
    foreach ($ticket in @(@($Before) | Where-Object { $null -ne $_ } | Sort-Object { [string]$_.Name })) {
        foreach ($wanted in @($ticket.Candidates)) {
            $vm = [string]$wanted
            if (-not $vm -or -not $Sizes.ContainsKey($vm)) { continue }
            if (@(@($InUse) + $first | Where-Object { $null -ne $_ -and [string]::Equals([string]$_.Name, $vm, [System.StringComparison]::OrdinalIgnoreCase) }).Count -gt 0) { continue }
            $run = [pscustomobject]@{ Name = $vm; Processors = [int]$Sizes[$vm].Processors; RealisticBytes = (Get-TestbedVmRealisticBytes $vm); HoldsBytes = [long]$Sizes[$vm].HoldsBytes; Run = [string]$ticket.Run; Waits = '' }
            $run.Waits = Get-TestbedTurnVerdict -InUse $InUse -First $first -Vm $run -Budget $Budget -HostProcessors $HostProcessors -AvailableBytes $AvailableBytes
            $first += $run
            break
        }
    }
    return $first
}

# What a VM still needs of the host's memory: its realistic size, less what it holds.
function Get-TestbedVmNeedBytes {
    param([object] $Vm)
    return [long][Math]::Max(0L, [long]$Vm.RealisticBytes - [long]$Vm.HoldsBytes)
}

# WHETHER $Vm MAY START NOW, by both budgets and by the order (237 (a), 236 (d)): '' or what it waits for. It
# fits beside the VMs in use; it fits too once the runs before it that can start now ($First, with no Waits)
# have started; and it passes those before it that cannot only where that costs them nothing. The memory is
# not asked with $AvailableBytes below 0, not known. Pure.
function Get-TestbedTurnVerdict {
    param([object[]] $InUse, [object[]] $First, [object] $Vm, [int] $Budget, [int] $HostProcessors, [long] $AvailableBytes = -1)
    $now = @($InUse | Where-Object { $null -ne $_ })
    $before = @($First | Where-Object { $null -ne $_ })
    $starting = @($before | Where-Object { -not $_.Waits })
    $need = Get-TestbedVmNeedBytes $Vm
    $why = Get-TestbedBudgetVerdict -InUse $now -Candidate $Vm.Name -CandidateProcessors $Vm.Processors -Budget $Budget -HostProcessors $HostProcessors
    if (-not $why -and $AvailableBytes -ge 0) { $why = Get-TestbedMemoryVerdict -AvailableBytes $AvailableBytes -InUse $now -Candidate $Vm.Name -CandidateBytes $need }
    if ($why) { return $why }
    if ($starting.Count -gt 0) {
        $why = Get-TestbedBudgetVerdict -InUse ($now + $starting) -Candidate $Vm.Name -CandidateProcessors $Vm.Processors -Budget $Budget -HostProcessors $HostProcessors
        if (-not $why -and $AvailableBytes -ge 0) { $why = Get-TestbedMemoryVerdict -AvailableBytes $AvailableBytes -InUse ($now + $starting) -Candidate $Vm.Name -CandidateBytes $need }
        if ($why) { return "$(@($starting | ForEach-Object { "$($_.Name) goes to run $($_.Run)" }) -join ', '), queued before this one: with that, $($why.Replace('the test VMs in use hold', 'the test VMs would hold').Replace('the test VMs in use will', 'the test VMs will'))" }
    }
    foreach ($waiting in @($before | Where-Object { $_.Waits })) {
        $why = Get-TestbedPassVerdict -AtWork ($now + $starting) -Waiting $waiting -Vm $Vm -Budget $Budget -AvailableBytes $AvailableBytes
        if ($why) { return $why }
    }
    return ''
}

# THE RULE FOR PASSING (2026-12-28): '' when $Vm's run may start before $Waiting's, which queued first and
# cannot start now, or why not. It may when it takes nothing the other will need: with it at work too, the
# other still fits as soon as the first of the VMs now at work is free. Whichever that is, it gives back at
# least what the smallest has: in use, less the smallest, plus the passing VM, plus the waiting one, is within
# the budget - 12 - 6 + 4 + 6 is 16 of 16, and passes - and so with the memory, where a VM gives back what it
# holds and what it was still to take. With no VM at work there is none to wait for, and the run goes: the
# waiting one waits for memory that other programs hold. Pure.
function Get-TestbedPassVerdict {
    param([object[]] $AtWork, [object] $Waiting, [object] $Vm, [int] $Budget, [long] $AvailableBytes = -1)
    $vms = @($AtWork | Where-Object { $null -ne $_ })
    if ($vms.Count -eq 0) { return '' }
    $held = 0
    $least = [int]::MaxValue
    $growth = 0L
    $back = [long]::MaxValue
    foreach ($v in $vms) {
        $held += [int]$v.Processors
        $least = [Math]::Min($least, [int]$v.Processors)
        $growth += Get-TestbedVmNeedBytes $v
        $back = [Math]::Min($back, [Math]::Max([long]$v.HoldsBytes, [long]$v.RealisticBytes))
    }
    $queued = "run $($Waiting.Run), queued before this one, waits for $($Waiting.Name), and with $($Vm.Name) taken it would not fit when the first of the test VMs in use is free"
    $then = $held - $least + [int]$Vm.Processors + [int]$Waiting.Processors
    if ($then -gt $Budget) { return "${queued}: $held - $least + $([int]$Vm.Processors) + $([int]$Waiting.Processors) is $then of the $Budget logical processors they may have together" }
    if ($AvailableBytes -lt 0) { return '' }
    $need = $growth + (Get-TestbedVmNeedBytes $Vm) + (Get-TestbedVmNeedBytes $Waiting)
    if (Test-HostHasRoom -NeedBytes $need -AvailableBytes ($AvailableBytes + $back)) { return '' }
    return [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0}: the host has {1:N1} GB available and gets {2:N1} GB back then, all of them together take {3:N1} GB more, and {4:N0} GB stay free for the maintainer', $queued, ($AvailableBytes / 1GB), ($back / 1GB), ($need / 1GB), ($TestbedHostReserveBytes / 1GB))
}

# 236 (d): a testbed VM's realistic size, in bytes - its pool's, the Exchange VM's, or for a name no pool
# lists the largest.
function Get-TestbedVmRealisticBytes {
    param([string] $Name)
    if ([string]::Equals($Name, $TestbedExchangeVmName, [System.StringComparison]::OrdinalIgnoreCase)) { return [long]$TestbedVmRealisticBytes['exchange'] }
    $pool = Get-TestbedPoolOf $Name
    if ($pool -and $TestbedVmRealisticBytes.Contains($pool)) { return [long]$TestbedVmRealisticBytes[$pool] }
    $largest = 0L
    foreach ($v in @($TestbedVmRealisticBytes.Values)) { if ([long]$v -gt $largest) { $largest = [long]$v } }
    return $largest
}

# THE MEMORY BUDGET'S DECISION (236 (d)): '' when $Candidate's $CandidateBytes - what it needs beyond what it
# holds now - fit in $AvailableBytes beside what the test VMs in use will still take, each its RealisticBytes
# less the HoldsBytes it holds now, with $ReserveBytes kept free; or what the run waits for. A VM that holds
# more than its realistic size takes nothing back. Pure.
function Get-TestbedMemoryVerdict {
    param([long] $AvailableBytes, [object[]] $InUse, [string] $Candidate, [long] $CandidateBytes, [long] $ReserveBytes = $TestbedHostReserveBytes)
    $growth = 0L
    $growing = @()
    foreach ($v in @($InUse | Where-Object { $null -ne $_ })) {
        $more = [long]$v.RealisticBytes - [long]$v.HoldsBytes
        if ($more -gt 0) { $growth += $more; $growing += [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0} {1:N1} GB more', $v.Name, ($more / 1GB)) }
    }
    if (Test-HostHasRoom -NeedBytes ($growth + $CandidateBytes) -AvailableBytes $AvailableBytes -ReserveBytes $ReserveBytes) { return '' }
    $grow = ''
    # Invariant, so that 24.0 reads as 24.0 on a machine whose culture writes 24,0.
    $inv = [Globalization.CultureInfo]::InvariantCulture
    if ($growing.Count -gt 0) { $grow = [string]::Format($inv, ', and the test VMs in use will take {0:N1} GB more as they grow to their realistic sizes ({1})', ($growth / 1GB), ($growing -join ', ')) }
    return [string]::Format($inv, 'the host has {0:N1} GB available{1}; {2} needs {3:N1} GB, and {4:N0} GB stay free for the maintainer', ($AvailableBytes / 1GB), $grow, $Candidate, ($CandidateBytes / 1GB), ($ReserveBytes / 1GB))
}

# A percentage as these lines print it: whole, rounded DOWN, so that 69.6 never reads as the 70 it is under.
function Format-Percent {
    param([double] $Value)
    return ('{0} %' -f [int][Math]::Floor($Value))
}

# The pause switch as a waiting run says it.
function Format-TestbedPause {
    param([object] $Pause)
    if ($null -eq $Pause) { return '' }
    if ($Pause.unreadable) { return "the pause switch's file $($Pause.path) cannot be read ($($Pause.unreadable)) - it counts as ON; Set-TestbedPause.ps1 -Off deletes it" }
    $since = 'a moment its file does not say'
    try { if ([long]$Pause.sinceUnix -gt 0) { $since = [DateTimeOffset]::FromUnixTimeSeconds([long]$Pause.sinceUnix).LocalDateTime.ToString('yyyy-MM-dd HH:mm') } } catch { }
    $text = "the testbed is paused, since $since"
    if ([string]$Pause.reason) { $text += " ('$($Pause.reason)')" }
    return "$text - no run starts until Set-TestbedPause.ps1 -Off"
}

# The measured load as every line prints it, both shares: busy in all, and how much of that is work at
# normal priority or above and how much at low priority. The low share is the difference of the two
# printed figures, so that they add up.
function Format-TestbedLoad {
    param([double] $BusyPercent, [double] $NormalPercent, [double] $Seconds)
    $all = [int][Math]::Floor($BusyPercent)
    $normal = [Math]::Min($all, [int][Math]::Floor($NormalPercent))
    return ('{0} % busy over the last {1:N0} s, {2} % at normal priority or above and {3} % at low priority, which does not count' -f $all, $Seconds, $normal, ($all - $normal))
}

# THE DECISION: '' when a run may start, or what it waits for, as one sentence. The switch first; then
# the load measured at normal priority or above, plus the VMs other runs took in the last two minutes,
# against the limit. A load that could not be measured is no reason to wait (the banner).
function Get-TestbedGateVerdict {
    param(
        [object] $Pause,
        [object] $NormalPercent,
        [double] $BusyPercent = 0,
        [int]    $WindowSeconds = $TestbedLoadWindowSeconds,
        [double] $PendingPercent = 0,
        [int]    $PendingCount = 0,
        [int]    $LimitPercent = $TestbedLoadLimitPercent,
        [int]    $SettleSeconds = $TestbedStartSettleSeconds
    )
    if ($null -ne $Pause) { return (Format-TestbedPause $Pause) }
    if ($null -eq $NormalPercent) { return '' }
    $normal = [double]$NormalPercent
    if ($normal + $PendingPercent -lt $LimitPercent) { return '' }
    $text = "the host's processors were $(Format-TestbedLoad $BusyPercent $normal $WindowSeconds)"
    if ($PendingCount -gt 0) { $text += (", and {0} VM(s) other runs took in the last {1} s count {2} more until their load shows" -f $PendingCount, $SettleSeconds, (Format-Percent $PendingPercent)) }
    return ("{0}: {1} is not under the {2} limit" -f $text, (Format-Percent ($normal + $PendingPercent)), (Format-Percent $LimitPercent))
}

# What a run says when the gate lets it start: the switch, the load it went on and the starts it counted.
function Format-TestbedGateOpen {
    param([object] $Look, [double] $PendingPercent = 0, [int] $PendingCount = 0, [int] $LimitPercent = $TestbedLoadLimitPercent, [int] $SettleSeconds = $TestbedStartSettleSeconds)
    if ($null -eq $Look -or $null -eq $Look.NormalPercent) {
        $note = "the host's processor times were not read"
        if ($null -ne $Look -and $Look.Note) { $note = $Look.Note }
        return "open - the pause switch is off; $note"
    }
    $text = "open - the pause switch is off, and the host's processors were $(Format-TestbedLoad $Look.BusyPercent $Look.NormalPercent $Look.Seconds)"
    if ($PendingCount -gt 0) { $text += (", and {0} VM(s) other runs took in the last {1} s count {2} more" -f $PendingCount, $SettleSeconds, (Format-Percent $PendingPercent)) }
    return ("{0}: {1} is under the {2} limit" -f $text, (Format-Percent ([double]$Look.NormalPercent + $PendingPercent)), (Format-Percent $LimitPercent))
}

# A line about a wait: the first says what it waits for, and its time is when the wait began; every
# later one says since when, too.
function Format-TestbedWaitLine {
    param([DateTime] $Since, [string] $Why, [bool] $First, [DateTime] $Now = (Get-Date))
    if ($First) { return "waiting: $Why" }
    return ("  still waiting, since {0:HH:mm:ss} ({1} min): {2}" -f $Since, [int][Math]::Floor(($Now - $Since).TotalMinutes), $Why)
}

# What a run says that gave up its place before a machine came free, so that nobody takes it for a red run.
function Format-TestbedGaveUp([int] $Minutes, [string] $Why) {
    return "NOT TESTED: gave up its place in the line after $Minutes minutes. No test ran and nothing is red: queue it again. It waited last because $Why"
}

# A line before everything a log says already.
function Add-LogFirstLine([string] $Path, [string] $Line) {
    $rest = ''
    if (Test-Path -LiteralPath $Path) { $rest = [System.IO.File]::ReadAllText($Path) }
    [System.IO.File]::WriteAllText($Path, $Line + "`r`n" + $rest)
}

# A runner's own process at normal priority while it holds a test machine, and at the one it was started with before
# and after (2026-12-29, decided on the maintainer's behalf). What an agent starts runs below normal, and on a PC at
# 99 % every small step between two calls to the machine then waited for a processor, 10 to 30 s at a time, with
# the machine held and idle. What this raises is small steps and copying: a run builds nothing on this host while it
# holds a machine, and lowers itself again for a staging of packages it has to do there all the same. A runner
# started at normal priority or above is left as it is.
$TestbedRunnerPriority = $null
function Set-TestbedRunnerPriority([bool] $HoldsMachine) {
    try {
        $own = [System.Diagnostics.Process]::GetCurrentProcess()
        if ($HoldsMachine) {
            if (@('BelowNormal', 'Idle') -notcontains [string]$own.PriorityClass) { return }
            $script:TestbedRunnerPriority = [string]$own.PriorityClass
            $own.PriorityClass = 'Normal'
        }
        elseif ($null -ne $script:TestbedRunnerPriority) {
            $own.PriorityClass = $script:TestbedRunnerPriority
            $script:TestbedRunnerPriority = $null
        }
    }
    catch { Say "priority: this run stays at its own ($($_.Exception.Message))" }
}

# =============================================================================================
# THE SWITCH, THE STARTS AND THE WAITING RUNS: files in the gate's directory.
# =============================================================================================

# The pause switch: $null while it is off, its record while it is on - and a record with .unreadable
# when the file is there and cannot be read, which counts as on (the banner).
function Get-TestbedPause {
    $path = Join-Path (Get-TestbedGateDirectory) 'paused.json'
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    try {
        $record = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json
        if ($null -eq $record) { throw 'the file is empty' }
        return $record
    }
    catch {
        # Deleted between the look and the read: the switch was turned off.
        if (-not (Test-Path -LiteralPath $path)) { return $null }
        return [pscustomobject]@{ unreadable = $_.Exception.Message; path = $path; sinceUnix = 0; reason = '' }
    }
}

# Turns the switch on. Turned on again, it keeps the moment it was first turned on, and the reason it
# had unless a new one is given. Returns the record as the runs will read it.
function Set-TestbedPauseOn {
    param([string] $Reason = '')
    $path = Join-Path (Get-TestbedGateDirectory) 'paused.json'
    $sinceUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $old = Get-TestbedPause
    if ($null -ne $old -and -not $old.unreadable) {
        try { if ([long]$old.sinceUnix -gt 0) { $sinceUnix = [long]$old.sinceUnix } } catch { }
        if (-not $Reason) { $Reason = [string]$old.reason }
    }
    $record = [ordered]@{
        paused    = $true
        sinceUnix = $sinceUnix
        sinceUtc  = [DateTimeOffset]::FromUnixTimeSeconds($sinceUnix).UtcDateTime.ToString('yyyy-MM-ddTHH:mm:ssZ')
        reason    = $Reason
    }
    [System.IO.File]::WriteAllText($path, ($record | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
    return (Get-TestbedPause)
}

# Turns it off: $true when it was on. Two turning it off at once do not throw (TestbedPool.ps1's
# Remove-TestbedStateFile).
function Set-TestbedPauseOff {
    return (Remove-TestbedStateFile (Join-Path (Get-TestbedGateDirectory) 'paused.json'))
}

# The VMs taken lately, as starts.json holds them; none when it is missing or cannot be read.
function Read-TestbedStarts {
    $path = Join-Path (Get-TestbedGateDirectory) 'starts.json'
    if (-not (Test-Path -LiteralPath $path)) { return @() }
    $parsed = $null
    try { $parsed = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json }
    catch { return @() }
    return @(@($parsed) | ForEach-Object { $_ } | Where-Object { $null -ne $_ })
}

# Writes the starts as one JSON array at every length: written through the pipeline, a lone start would
# be an object, and none would be nothing at all.
function Write-TestbedStarts {
    param([object[]] $Starts)
    $path = Join-Path (Get-TestbedGateDirectory) 'starts.json'
    $json = ConvertTo-Json -InputObject @(@($Starts) | Where-Object { $null -ne $_ }) -Depth 3
    [System.IO.File]::WriteAllText($path, $json, (New-Object System.Text.UTF8Encoding($false)))
}

# A run that waits says so in waiting\<pid>.json - what it is, what it waits for, since when - each time
# it says so in its own output; the file goes when the wait ends. Never fails the run.
function Set-TestbedWaiting {
    param([string] $What, [string] $Why, [DateTime] $Since)
    try {
        $dir = Join-Path (Get-TestbedGateDirectory) 'waiting'
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
        $record = [ordered]@{
            pid              = $PID
            processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()
            what             = $What
            why              = $Why
            sinceUnix        = ([DateTimeOffset]$Since).ToUnixTimeSeconds()
            updatedUnix      = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        }
        [System.IO.File]::WriteAllText((Join-Path $dir "$PID.json"), ($record | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
    }
    catch { }
}

function Remove-TestbedWaiting {
    try { [void](Remove-TestbedStateFile (Join-Path (Join-Path (Get-TestbedGateDirectory) 'waiting') "$PID.json")) }
    catch { }
}

# The runs that wait now, the longest-waiting first. A record whose process has ended - a run stopped
# while it waited - is deleted, not listed, and one another lister deleted first is passed over
# (TestbedPool.ps1's Read-TestbedLiveRecords): Set-TestbedPause.ps1 and every waiting run read these.
function Get-TestbedWaiting {
    $dir = Join-Path (Get-TestbedGateDirectory) 'waiting'
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    $alive = @(Read-TestbedLiveRecords -Paths @(Get-TestbedStateFiles $dir) | ForEach-Object { $_.Record })
    return @($alive | Sort-Object { [long]$_.sinceUnix })
}

# =============================================================================================
# THE MEASUREMENT.
# =============================================================================================

# One reading of the host's processor times, the average over its logical processors, in 100 ns units:
# Idle, the time they were idle; Free, the time they were idle or ran low-priority threads; and Total, the
# clock both are read against. They are the raw values behind Windows' counters % Processor Time and
# % Priority Time (the banner), read through pdh.dll by one query this process keeps open: opened once in
# about 0.1 s, then read in 3 to 6 ms, with the host 99 % busy. Compiled once per process by Add-Type, which
# on Windows PowerShell 5.1 is the .NET Framework's own csc.exe (nothing installed: AGENTS.md,
# Dependencies). C# 5, which that compiler speaks. $null, with $TestbedLoadReadError set, when it cannot be
# read.
function Get-HostProcessorTimes {
    try {
        if (-not ('OutlookAI.Testbed.HostProcessorTimes' -as [type])) {
            # A compile that failed once fails again: not tried on every turn of a wait.
            if ($TestbedLoadReadError) { return $null }
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Testbed
{
    public static class HostProcessorTimes
    {
        // PDH_RAW_COUNTER. For these two counters First is the time Windows subtracts - idle, or idle and
        // low priority - and Second the clock.
        [StructLayout(LayoutKind.Sequential)]
        private struct RawCounter
        {
            public uint Status;
            public System.Runtime.InteropServices.ComTypes.FILETIME When;
            public long First;
            public long Second;
            public uint MultiCount;
        }

        [DllImport("pdh.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern uint PdhOpenQueryW(string dataSource, IntPtr userData, out IntPtr query);
        [DllImport("pdh.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern uint PdhAddEnglishCounterW(IntPtr query, string path, IntPtr userData, out IntPtr counter);
        [DllImport("pdh.dll", ExactSpelling = true)]
        private static extern uint PdhCollectQueryData(IntPtr query);
        [DllImport("pdh.dll", ExactSpelling = true)]
        private static extern uint PdhGetRawCounterValue(IntPtr counter, IntPtr type, out RawCounter value);
        [DllImport("pdh.dll", ExactSpelling = true)]
        private static extern uint PdhCloseQuery(IntPtr query);

        private static IntPtr query, busy, priority;

        private static void Check(uint status, string what)
        {
            if (status != 0) { throw new InvalidOperationException(what + " answered 0x" + status.ToString("X8")); }
        }

        private static RawCounter Value(IntPtr counter, string name)
        {
            RawCounter value;
            Check(PdhGetRawCounterValue(counter, IntPtr.Zero, out value), name);
            // 0 and 1 are valid data and new data.
            if (value.Status > 1) { Check(value.Status, name); }
            return value;
        }

        // { idle, idle or low priority, clock }: the logical processors' average, in 100 ns units.
        public static long[] Read()
        {
            if (query == IntPtr.Zero)
            {
                IntPtr opened;
                Check(PdhOpenQueryW(null, IntPtr.Zero, out opened), "PdhOpenQuery");
                try
                {
                    Check(PdhAddEnglishCounterW(opened, @"\Processor Information(_Total)\% Processor Time", IntPtr.Zero, out busy), "% Processor Time");
                    Check(PdhAddEnglishCounterW(opened, @"\Processor Information(_Total)\% Priority Time", IntPtr.Zero, out priority), "% Priority Time");
                }
                catch { PdhCloseQuery(opened); throw; }
                query = opened;
            }
            Check(PdhCollectQueryData(query), "PdhCollectQueryData");
            RawCounter all = Value(busy, "% Processor Time");
            RawCounter normal = Value(priority, "% Priority Time");
            return new long[] { all.First, normal.First, all.Second };
        }
    }
}
'@
        }
        $t = [OutlookAI.Testbed.HostProcessorTimes]::Read()
        return [pscustomobject]@{ When = [DateTime]::UtcNow; Idle = [long]$t[0]; Free = [long]$t[1]; Total = [long]$t[2] }
    }
    catch {
        $script:TestbedLoadReadError = $_.Exception.Message
        return $null
    }
}

# Takes a reading and keeps it, forgetting those more than two windows old: no look reaches back that far.
function Add-HostReading {
    param([int] $WindowSeconds = $TestbedLoadWindowSeconds)
    $now = Get-HostProcessorTimes
    if ($null -eq $now) { return $null }
    for ($i = $TestbedLoadReadings.Count - 1; $i -ge 0; $i--) {
        if (($now.When - [DateTime]$TestbedLoadReadings[$i].When).TotalSeconds -gt 2 * $WindowSeconds) { $TestbedLoadReadings.RemoveAt($i) }
    }
    $TestbedLoadReadings.Add($now)
    return $now
}

# The host's busy share over the last $WindowSeconds, from this process's readings: one taken now, and
# the newest at least a window old as where the look starts. With none that old - a run's first look,
# or its first after a gap such as its own build - the rest of a window is waited out first. $null when
# the processor times cannot be read; else BusyPercent, busy in all, NormalPercent, busy at normal priority
# or above - what the limit is on - and Seconds, the span looked at.
function Measure-HostBusy {
    param([int] $WindowSeconds = $TestbedLoadWindowSeconds)
    $earlier = $TestbedLoadReadings.ToArray()
    $last = Add-HostReading -WindowSeconds $WindowSeconds
    if ($null -eq $last) { return $null }
    $base = Select-LoadBaseline -Readings $earlier -Now $last.When -WindowSeconds $WindowSeconds
    if ($null -eq $base) {
        # The oldest reading kept starts the look, waited on until it is a window old.
        $base = $TestbedLoadReadings[0]
        $wait = $WindowSeconds - ($last.When - [DateTime]$base.When).TotalSeconds
        # 20 ms over, so that the clock's granularity cannot leave the reading a hair short of a window
        # old, and the next look starts from it.
        if ($wait -gt 0) { Start-Sleep -Milliseconds ([int][Math]::Ceiling($wait * 1000) + 20) }
        $last = Add-HostReading -WindowSeconds $WindowSeconds
        if ($null -eq $last) { return $null }
    }
    $busy = Get-BusyPercent $base $last
    $normal = Get-BusyPercent $base $last -AtNormalPriority
    if ($null -eq $busy -or $null -eq $normal) { return $null }
    return [pscustomobject]@{ BusyPercent = $busy; NormalPercent = $normal; Seconds = ($last.When - [DateTime]$base.When).TotalSeconds }
}

# =============================================================================================
# THE GATE.
# =============================================================================================

# One look, on a turn of a run's wait: the switch, then the host's load over the last 30 s. Holds
# nothing: the caller goes on to its VMs only when it says Go. Go, Why, Paused, BusyPercent and
# NormalPercent as Measure-HostBusy gives them, Seconds, Note.
function Test-TestbedGate {
    param([int] $LimitPercent = $TestbedLoadLimitPercent, [int] $WindowSeconds = $TestbedLoadWindowSeconds)
    $pause = Get-TestbedPause
    if ($null -ne $pause) {
        # Readings go on while the switch is on, so the last 30 s are known the moment it is turned off.
        [void](Add-HostReading -WindowSeconds $WindowSeconds)
        return [pscustomobject]@{ Go = $false; Why = (Format-TestbedPause $pause); Paused = $true; BusyPercent = $null; NormalPercent = $null; Seconds = 0; Note = '' }
    }
    $m = Measure-HostBusy -WindowSeconds $WindowSeconds
    if ($null -eq $m) {
        return [pscustomobject]@{ Go = $true; Why = ''; Paused = $false; BusyPercent = $null; NormalPercent = $null; Seconds = 0; Note = "the host's processor times could not be read ($TestbedLoadReadError) - the load limit is not applied to this run" }
    }
    $why = Get-TestbedGateVerdict -Pause $null -NormalPercent $m.NormalPercent -BusyPercent $m.BusyPercent -WindowSeconds $WindowSeconds -LimitPercent $LimitPercent
    return [pscustomobject]@{ Go = (-not $why); Why = $why; Paused = $false; BusyPercent = $m.BusyPercent; NormalPercent = $m.NormalPercent; Seconds = $m.Seconds; Note = '' }
}

# Each testbed VM's virtual processors and the memory it holds now - 0 when it does not run - by name, as
# Processors and HoldsBytes: ONE narrow query of Msvm_SummaryInformation, about 16 ms where a Get-VM of them
# all took 3 s (measured 2026-12-15), asked at a start only, never while a run waits; their Hyper-V ids from
# Get-TestbedVms once a process. $null, with $TestbedSizesReadError set, when Hyper-V does not answer.
$TestbedVmIdsByName = $null
$TestbedSizesReadError = ''
function Get-TestbedVmSizes {
    try {
        if ($null -eq $script:TestbedVmIdsByName) {
            $ids = @{}
            foreach ($row in @(Get-TestbedVms -Name @(Get-TestbedVmNames))) { $ids[[string]$row.Name] = [string]$row.Id }
            if ($ids.Count -eq 0) { throw 'Hyper-V lists none of the testbed VMs' }
            $script:TestbedVmIdsByName = $ids
        }
        $byId = @{}
        foreach ($name in @($script:TestbedVmIdsByName.Keys)) {
            $id = [string]$script:TestbedVmIdsByName[$name]
            Assert-TestbedVmId $id
            $byId[$id] = $name
        }
        $where = (@($byId.Keys | ForEach-Object { "Name='$_'" }) -join ' OR ')
        $rows = @(Get-CimInstance -CimSession (Get-TestbedCimSession) -Namespace 'root\virtualization\v2' -Query "SELECT Name, NumberOfProcessors, MemoryUsage FROM Msvm_SummaryInformation WHERE $where" -ErrorAction Stop)
        $sizes = @{}
        foreach ($r in $rows) {
            $name = $byId[[string]$r.Name]
            if (-not $name) { continue }
            $holds = 0L
            if ($null -ne $r.MemoryUsage) { $holds = [long]$r.MemoryUsage * 1MB }
            $sizes[$name] = [pscustomobject]@{ Processors = [int]$r.NumberOfProcessors; HoldsBytes = $holds }
        }
        if ($sizes.Count -eq 0) { throw 'Hyper-V summarised none of the testbed VMs' }
        return $sizes
    }
    catch { $script:TestbedSizesReadError = $_.Exception.Message; return $null }
}

# The test VMs in use (237 (a), 236 (d)): each testbed VM but $Except that holds a live lease - taken by hand,
# or by a process that still runs (Testbed/guest/ScriptHelpers.ps1's Get-LeaseHolderState) - as a Name, its
# Processors and HoldsBytes from $Sizes (Get-TestbedVmSizes) and its RealisticBytes; a VM $Sizes does not
# know counts at the largest processor count it does, holding nothing. A run
# leases its VM before it starts it and until it has saved it again, and the idle-saver saves a VM that
# runs with no lease, so the leases are what is in use - read from files, asking Hyper-V nothing.
function Get-TestbedVmsInUse {
    param([hashtable] $Sizes, [string] $Except = '')
    $largest = 1
    foreach ($s in @($Sizes.Values)) { if ([int]$s.Processors -gt $largest) { $largest = [int]$s.Processors } }
    $inUse = @()
    foreach ($name in @(Get-TestbedVmNames)) {
        if ($Except -and [string]::Equals($name, $Except, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        $lease = Get-TestbedLease -VMName $name
        if ($null -eq $lease) { continue }
        if ((Get-LeaseHolderState -Lease $lease -ComputerName $env:COMPUTERNAME -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'gone') { continue }
        $count = $largest
        $holds = 0L
        if ($Sizes.ContainsKey($name)) { $count = [int]$Sizes[$name].Processors; $holds = [long]$Sizes[$name].HoldsBytes }
        $inUse += [pscustomobject]@{ Name = $name; Processors = $count; RealisticBytes = (Get-TestbedVmRealisticBytes $name); HoldsBytes = $holds }
    }
    return $inUse
}

# THE STEP THAT STARTS A RUN, taken just before it takes its VM's lease - in the build runner with that
# VM's lock already held, for this moment only. Under the gate's claim: the switch read again, and the
# VMs other runs took in the last 120 s added to the load $Look measured, and - for the VM it names,
# $VmName - THE PROCESSOR BUDGET: the test VMs in use and that VM within half of the host's logical
# processors (237 (a)) - THE MEMORY BUDGET: that VM's realistic size, beside what the VMs in use will
# still take, within the host's available memory less 16 GB (236 (d)) - and the runs that queued before
# $Ticket: those that can start now go first, and those that cannot are passed only where that costs them
# nothing (Select-TestbedFirstStarts, Get-TestbedTurnVerdict). All of it from one narrow Hyper-V query
# (Get-TestbedVmSizes), and none of it applied when Hyper-V does not answer. When the run may start, the
# claim stays held in .Claim, so that no other run decides before this one's start is written
# (Register-TestbedStart); Exit-TestbedStart lets it go, on every path. It never waits on the load or
# the switch: it answers, and a run told to wait lets go of what it holds and waits holding nothing.
function Enter-TestbedStart {
    param(
        [object] $Look,
        [string] $Run,
        [string] $VmName = '',
        [object] $Ticket = $null,
        [int] $LimitPercent = $TestbedLoadLimitPercent,
        [int] $WindowSeconds = $TestbedLoadWindowSeconds,
        [int] $SettleSeconds = $TestbedStartSettleSeconds
    )
    $claim = $null
    try { $claim = Enter-TestbedLeaseClaim -VMName $TestbedGateClaimName -TimeoutSeconds 10 }
    catch { return [pscustomobject]@{ Go = $false; Why = "another run is taking a VM just now ($($_.Exception.Message))"; Claim = $null; PendingPercent = 0.0; PendingCount = 0 } }
    $keep = $false
    try {
        $pending = Get-PendingStarts -Starts @(Read-TestbedStarts) -NowUnix ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -SettleSeconds $SettleSeconds -ExceptRun $Run
        $normal = $null
        $busy = 0.0
        if ($null -ne $Look -and $null -ne $Look.NormalPercent) { $normal = $Look.NormalPercent; $busy = [double]$Look.BusyPercent }
        $why = Get-TestbedGateVerdict -Pause (Get-TestbedPause) -NormalPercent $normal -BusyPercent $busy -WindowSeconds $WindowSeconds -PendingPercent $pending.Percent -PendingCount $pending.Count -LimitPercent $LimitPercent -SettleSeconds $SettleSeconds
        if (-not $why -and $VmName) {
            $sizes = Get-TestbedVmSizes
            if ($null -ne $sizes) {
                $inUse = @(Get-TestbedVmsInUse -Sizes $sizes -Except $VmName)
                $mine = [pscustomobject]@{ Name = $VmName; Processors = 0; RealisticBytes = (Get-TestbedVmRealisticBytes $VmName); HoldsBytes = 0L }
                if ($sizes.ContainsKey($VmName)) { $mine.Processors = [int]$sizes[$VmName].Processors; $mine.HoldsBytes = [long]$sizes[$VmName].HoldsBytes }
                if ($mine.Processors -lt 1) { foreach ($s in @($sizes.Values)) { if ([int]$s.Processors -gt $mine.Processors) { $mine.Processors = [int]$s.Processors } } }
                $budget = Get-TestbedProcessorBudget ([Environment]::ProcessorCount)
                $available = Get-HostAvailableBytes
                $first = @(Select-TestbedFirstStarts -Before @(Get-TestbedQueueBefore $Ticket) -InUse $inUse -Sizes $sizes -Budget $budget -HostProcessors ([Environment]::ProcessorCount) -AvailableBytes $available)
                $why = Get-TestbedTurnVerdict -InUse $inUse -First $first -Vm $mine -Budget $budget -HostProcessors ([Environment]::ProcessorCount) -AvailableBytes $available
            }
        }
        $keep = -not $why
        $held = $null
        if ($keep) { $held = $claim }
        return [pscustomobject]@{ Go = $keep; Why = $why; Claim = $held; PendingPercent = $pending.Percent; PendingCount = $pending.Count }
    }
    finally { if (-not $keep) { $claim.Dispose() } }
}

# Writes the start of the run whose $Start holds the claim: the VM it took and that VM's share of the
# host, which every other run counts for the next 120 s. Older starts are dropped. A start not written
# leaves only the next run's look without it, so this never fails the run.
function Register-TestbedStart {
    param([object] $Start, [string] $Run, [string] $VmName, [int] $VmProcessors)
    if ($null -eq $Start -or $null -eq $Start.Claim) { return }
    try {
        $nowUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        if ($VmProcessors -lt 1) { $VmProcessors = 4 }   # not known: the smallest testbed VM's
        $kept = @(@(Read-TestbedStarts) | Where-Object { $age = 0L; try { $age = $nowUnix - [long]$_.unix } catch { $age = [long]::MaxValue }; $age -ge 0 -and $age -lt $TestbedStartSettleSeconds })
        $kept += [pscustomobject]@{ unix = $nowUnix; share = [Math]::Round((Get-VmSharePercent $VmProcessors ([Environment]::ProcessorCount)), 2); processors = $VmProcessors; vm = $VmName; run = $Run }
        Write-TestbedStarts $kept
    }
    catch { }
}

function Exit-TestbedStart {
    param([object] $Start)
    if ($null -ne $Start -and $null -ne $Start.Claim) { $Start.Claim.Dispose(); $Start.Claim = $null }
}

# For a caller that waits before it takes anything - a live run before its build, New-TestbedClone.ps1
# before its export: looks until the gate is open, with the VMs other runs took lately counted (read,
# not claimed: such a caller writes no start), or until $TimeoutMinutes have passed. Between looks it
# sleeps until a file of the testbed's state changes - the switch turned off, a start, a lease, a lock's
# owner file, a ticket - or $PollSeconds pass, 30 by default (TestbedPool.ps1's Wait-TestbedChange):
# never a poll of its own, which every 5 s until 2026-11-18 it was. Says what it waits for when it begins
# to wait and once a minute after, through $Say, and is listed in waiting\ meanwhile. Go, Why,
# WaitedSeconds, and the Look and Pending it went on.
function Wait-TestbedGate {
    param(
        [string] $Run,
        [string] $What,
        [int] $TimeoutMinutes,
        [scriptblock] $Say,
        [int] $LimitPercent = $TestbedLoadLimitPercent,
        [int] $WindowSeconds = $TestbedLoadWindowSeconds,
        [int] $PollSeconds = $TestbedWaitSeconds
    )
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $since = $null
    $lastSaid = [DateTime]::MinValue
    try {
        while ($true) {
            $look = Test-TestbedGate -LimitPercent $LimitPercent -WindowSeconds $WindowSeconds
            $why = $look.Why
            $pending = [pscustomobject]@{ Percent = 0.0; Count = 0 }
            if ($look.Go) {
                $pending = Get-PendingStarts -Starts @(Read-TestbedStarts) -NowUnix ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -ExceptRun $Run
                $busy = 0.0
                if ($null -ne $look.BusyPercent) { $busy = [double]$look.BusyPercent }
                $why = Get-TestbedGateVerdict -Pause $null -NormalPercent $look.NormalPercent -BusyPercent $busy -WindowSeconds $WindowSeconds -PendingPercent $pending.Percent -PendingCount $pending.Count -LimitPercent $LimitPercent
                if (-not $why) {
                    $waited = 0.0
                    if ($null -ne $since) { $waited = ((Get-Date) - $since).TotalSeconds }
                    return [pscustomobject]@{ Go = $true; Why = ''; WaitedSeconds = $waited; Look = $look; Pending = $pending }
                }
            }
            if ($null -eq $since) { $since = Get-Date }
            if (((Get-Date) - $lastSaid).TotalSeconds -ge 60) {
                if ($null -ne $Say) { & $Say (Format-TestbedWaitLine -Since $since -Why $why -First ($lastSaid -eq [DateTime]::MinValue)) }
                Set-TestbedWaiting -What $What -Why $why -Since $since
                $lastSaid = Get-Date
            }
            if ((Get-Date) -ge $deadline) { return [pscustomobject]@{ Go = $false; Why = $why; WaitedSeconds = ((Get-Date) - $since).TotalSeconds; Look = $look; Pending = $pending } }
            [void](Wait-TestbedChange -Seconds $PollSeconds)
        }
    }
    finally { if ($null -ne $since) { Remove-TestbedWaiting } }
}
