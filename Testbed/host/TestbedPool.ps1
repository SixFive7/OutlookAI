# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The testbed's VM pools: which VMs are copies of which, the queue for them, and the narrow
    questions asked of Hyper-V. Dot-sourced by the two runners, the clone maker and the idle-saver,
    so that they cannot disagree.

.DESCRIPTION
    A pool is a source VM and its clones, so that several runs can go at once. A clone is a whole copy
    of its source, made by Testbed/host/New-TestbedClone.ps1 from the checkpoint the source's runner
    restores: the same disk, memory, clock, computer name, account, stores and settings, and that
    checkpoint under the same name. So any member can take any run meant for the pool: a run that
    names a pool takes whichever member is free, and a run that names a VM takes that VM.

    The members are listed here. Testbed/testbed.json's vmPools block records each clone - which
    checkpoint it was made from, when, and the run that proved it - and Invoke-TestsOnBuildVm.ps1
    -SelfTest fails while the two disagree. A clone is added here only after a run on it passed: a run
    that names it with -VMName proves it first.

    Never add OutlookAI-Exchange. It holds a real Microsoft 365 sign-in and the device state that goes
    with it: a copy would be a second device signed in to the tenant, with the same identity.
    New-TestbedClone.ps1 refuses it by name.

    One more VM starts only when the host has the memory for it and some to spare, because a person
    works on this PC. TestbedLoad.ps1 holds every start to that: the host's available memory must
    cover the VM's realistic size and what the VMs in use will still take, plus
    $TestbedHostReserveBytes. Available memory comes from kernel32's GlobalMemoryStatusEx - what
    Windows calls available, free and standby together. It costs no WMI call, where a read of
    Win32_OperatingSystem took about 2 s.

    Waiting asks Hyper-V nothing. Hyper-V answers questions through WMI, in vmms.exe and the WMI
    service, at normal priority whatever the caller's, so several waiting runs that poll it slow the
    whole PC. A run that waits:
      - joins a queue, a ticket file in %SystemDrive%\OutlookAI-Testbed\queue\ naming the VMs it can
        use (Join-TestbedQueue). It tries a VM only while no run that queued before it wants that VM
        (Get-TestbedQueueTurn): one run at a time tries each VM, first come first served;
      - lets a run that queued before it, whatever machine that one wants, have its share of the test
        VMs' processor budget first, and passes one that cannot start yet only where that costs that
        one nothing (TestbedLoad.ps1's Select-TestbedFirstStarts);
      - learns whether a VM is free from files only - a build VM's lock, a lease, the queue. What
        Hyper-V must tell it - whether its VMs exist, their ids, their startup memory - it asks once,
        before it starts waiting;
      - sleeps until one of those files changes or $TestbedWaitSeconds pass (Wait-TestbedChange).
    A run that runs reads its VM's state and heartbeat with one narrow CIM query each, by the VM's id,
    on a session kept for the process (Get-TestbedVms, Get-TestbedVmStateById, Test-TestbedHeartbeat).
    Do not use Get-VM or Get-VMIntegrationService in its place: they cost 4 and 23 WMI operations a call.
#>

# The pools, the source first: a run tries the members in this order.
$TestbedPools = [ordered]@{
    build     = @('OutlookAI-Build', 'OutlookAI-Build2', 'OutlookAI-Build3')
    indexed   = @('OutlookAI-Indexed', 'OutlookAI-Indexed3')
    unindexed = @('OutlookAI-Unindexed', 'OutlookAI-Unindexed3')
}

# The memory a start must leave free for whoever works on this PC.
$TestbedHostReserveBytes = 16GB

# The pool a VM is a member of - 'build', 'indexed' or 'unindexed' - or '' for any other name.
# Compared whole and ignoring case, as Hyper-V compares names; a padded name is no member.
function Get-TestbedPoolOf {
    param([string] $Name)
    if ([string]::IsNullOrWhiteSpace($Name) -or $Name -ne $Name.Trim()) { return '' }
    foreach ($pool in $TestbedPools.Keys) {
        foreach ($member in $TestbedPools[$pool]) {
            if ([string]::Equals($Name, $member, [System.StringComparison]::OrdinalIgnoreCase)) { return $pool }
        }
    }
    return ''
}

# The member of its pool a VM is a copy of: the pool's first member. '' for a name in no pool.
function Get-TestbedPoolSource {
    param([string] $Name)
    $pool = Get-TestbedPoolOf $Name
    if (-not $pool) { return '' }
    return $TestbedPools[$pool][0]
}

# The checkpoint an Outlook guest rests on: its pool source's frozen checkpoint, as the parsed testbed.json
# in -Testbed records it. A clone carries it under the same name. '' when there is none.
function Get-RestingCheckpoint {
    param([string] $Name, [object] $Testbed)
    $source = Get-TestbedPoolSource $Name
    if (-not $source) { return '' }
    $record = $Testbed.frozenClocks.$source
    if ($null -eq $record -or -not $record.checkpoint) { return '' }
    return [string]$record.checkpoint
}

# Every VM of every pool, sources first - what the idle-saver watches beside the Exchange VM.
function Get-TestbedPoolMembers {
    $all = @()
    foreach ($pool in $TestbedPools.Keys) { $all += @($TestbedPools[$pool]) }
    return $all
}

# Every testbed VM: every pool's members, then OutlookAI-Exchange, which is in no pool. The idle-saver
# watches these, the pause switch's status lists them and the gate's processor budget counts them.
$TestbedExchangeVmName = 'OutlookAI-Exchange'
function Get-TestbedVmNames {
    return @(@(Get-TestbedPoolMembers) + @($TestbedExchangeVmName))
}

# Where a testbed VM's files go: a folder of its own in the project folder, named after it. Through
# System.IO.Path, because Join-Path under Windows PowerShell 5.1 asks the drive to exist.
function Get-TestbedVmLayout {
    param([string] $ProjectPath, [string] $Name)
    $folder = [System.IO.Path]::Combine($ProjectPath, $Name)
    return [pscustomobject]@{
        Folder  = $folder
        VhdPath = [System.IO.Path]::Combine($folder, 'Virtual Hard Disks', "$Name.vhdx")
        Spec    = [System.IO.Path]::Combine($folder, "$Name.spec.json")
    }
}

# What New-TestbedVm.ps1 wrote down when it made the VM named $Name, whose own folder Hyper-V gives as
# $VmFolder. $null when no such record stands there: that script did not make this VM, so it may be anybody's.
function Get-TestbedVmSpec {
    param([string] $VmFolder, [string] $Name)
    if (-not $VmFolder) { return $null }
    $file = [System.IO.Path]::Combine($VmFolder, "$Name.spec.json")
    if (-not [System.IO.File]::Exists($file)) { return $null }
    $spec = [System.IO.File]::ReadAllText($file) | ConvertFrom-Json
    if ([string]$spec.name -ne $Name) { return $null }
    return $spec
}

# Whether a pool may start one more VM that needs $NeedBytes, with $AvailableBytes available. Pure.
function Test-HostHasRoom {
    param([long] $NeedBytes, [long] $AvailableBytes, [long] $ReserveBytes = $TestbedHostReserveBytes)
    return ($AvailableBytes -ge ($NeedBytes + $ReserveBytes))
}

# The host's available memory, in bytes, or -1 when it cannot be read - which Test-HostHasRoom reads as
# no room, so that a VM is never started on a guess. Compiled once a process by Add-Type, which under
# Windows PowerShell 5.1 is the .NET Framework's own compiler, so the C# is C# 5.
function Get-HostAvailableBytes {
    try {
        if (-not ('OutlookAI.Testbed.HostMemory' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Testbed
{
    public static class HostMemory
    {
        [StructLayout(LayoutKind.Sequential)]
        private class MemoryStatusEx
        {
            public uint Length = 64;
            public uint MemoryLoad;
            public ulong TotalPhys;
            public ulong AvailPhys;
            public ulong TotalPageFile;
            public ulong AvailPageFile;
            public ulong TotalVirtual;
            public ulong AvailVirtual;
            public ulong AvailExtendedVirtual;
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GlobalMemoryStatusEx([In, Out] MemoryStatusEx status);

        // Available physical memory - free and standby - in bytes; -1 when Windows does not say.
        public static long AvailableBytes()
        {
            MemoryStatusEx status = new MemoryStatusEx();
            if (!GlobalMemoryStatusEx(status)) { return -1; }
            return (long)status.AvailPhys;
        }
    }
}
'@
        }
        return [long][OutlookAI.Testbed.HostMemory]::AvailableBytes()
    }
    catch { return -1 }
}

# Where the build runner keeps its locks, owner files, runs.log and janitor.log: one place on the
# machine, beside the leases (TestbedLeasePath.ps1), so that every checkout's runner, its janitors and
# New-TestbedClone.ps1 see the same files.
function Get-BuildRunnerDirectory {
    $dir = Join-Path $env:SystemDrive 'OutlookAI-Testbed\build-vm'
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    return $dir
}

# The build runner's lock and owner file for a build VM, by name, in Get-BuildRunnerDirectory. The names
# for OutlookAI-Build do not follow the others' pattern: a runner in a checkout from before the pools uses
# these two, and only with the same names do the two runners exclude each other on that VM.
function Get-BuildRunnerLockNames {
    param([string] $VmName)
    if ([string]::Equals($VmName, $TestbedPools['build'][0], [System.StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ Lock = 'runner.lock'; Owner = 'runner.owner.json' }
    }
    return [pscustomobject]@{ Lock = "runner.$VmName.lock"; Owner = "runner.$VmName.owner.json" }
}

# =============================================================================================
# Waiting, by files only. The build runner's -SelfTest holds the pure parts and the queue's files.
# =============================================================================================

# The longest a waiting run sleeps before it looks again, and how often a running one asks its guest how
# far it got. Shorter would load the host while a person works on it. The heartbeat is one cheap query
# and is asked more often, while a VM comes up.
$TestbedWaitSeconds = 30
$TestbedGuestPollSeconds = 15
$TestbedHeartbeatSeconds = 2
# Set by a -SelfTest to a scratch directory; empty, the queue is the machine's.
$TestbedQueueDirectoryOverride = ''

# A VM's state from Hyper-V's Msvm_ComputerSystem.EnabledState, in Get-VM's words: Running, Off,
# Saved and Paused are settled, and anything else is on its way to one of them. Both numberings
# Hyper-V has used are read.
function ConvertFrom-TestbedEnabledState {
    param([int] $EnabledState)
    switch ($EnabledState) {
        2 { return 'Running' }
        3 { return 'Off' }
        6 { return 'Saved' }
        9 { return 'Paused' }
        32768 { return 'Paused' }
        32769 { return 'Saved' }
        10 { return 'Starting' }
        32770 { return 'Starting' }
        4 { return 'Stopping' }
        32774 { return 'Stopping' }
        32771 { return 'Snapshotting' }
        32773 { return 'Saving' }
        32776 { return 'Pausing' }
        32777 { return 'Resuming' }
    }
    return "EnabledState $EnabledState"
}

# Which of $Candidates a queued run may not try yet, each with the run ahead of it that wants it.
# $Tickets are the live tickets, with Name - the file name, which sorts them in queue order - Run and
# Candidates. Pure.
function Select-TestbedQueueTurn {
    param([object[]] $Tickets, [string] $Mine, [string[]] $Candidates)
    $ahead = @{}
    foreach ($t in @(@($Tickets) | Where-Object { $null -ne $_ } | Sort-Object { [string]$_.Name })) {
        if ([string]$t.Name -eq $Mine) { break }
        foreach ($wanted in @($t.Candidates)) {
            foreach ($candidate in @($Candidates)) {
                if ([string]::Equals([string]$wanted, [string]$candidate, [System.StringComparison]::OrdinalIgnoreCase) -and -not $ahead.ContainsKey($candidate)) { $ahead[$candidate] = [string]$t.Run }
            }
        }
    }
    return $ahead
}

# Where waiting runs queue: one place on the machine, beside the build runner's directory and the leases.
function Get-TestbedQueueDirectory {
    $dir = [string]$TestbedQueueDirectoryOverride
    if (-not $dir) { $dir = Join-Path (Split-Path -Parent (Get-BuildRunnerDirectory)) 'queue' }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    return $dir
}

# A run joins the queue for the VMs it can use: a ticket named for when it joined, so that the names
# sort in queue order. -Ahead puts it before every run already waiting, for New-TestbedClone.ps1: its
# export holds the source for only half a minute and gives the queue one VM more. Returns the ticket:
# Path, Name and the Json it was written with.
function Join-TestbedQueue {
    param([string] $Run, [string] $What, [string[]] $Candidates, [switch] $Ahead)
    $ticks = [DateTime]::UtcNow.Ticks
    if ($Ahead) { $ticks = 0L }
    $name = '{0:D19}-{1}.json' -f $ticks, $PID
    $record = [ordered]@{
        pid              = $PID
        processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()
        run              = $Run
        what             = $What
        candidates       = @($Candidates)
        joinedUnix       = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    }
    $json = ConvertTo-Json -InputObject $record -Depth 3
    $path = Join-Path (Get-TestbedQueueDirectory) $name
    [System.IO.File]::WriteAllText($path, $json, (New-Object System.Text.UTF8Encoding($false)))
    return [pscustomobject]@{ Path = $path; Name = $name; Json = $json }
}

# The testbed's shared files - the queue's tickets, the gate's waiting records and its switch - are
# written and deleted by several runs at once: a file listed a moment ago can be gone when it is read,
# and two runs can delete an ended run's ticket in the same instant. So these files are listed by name
# alone (Get-TestbedStateFiles), a file that cannot be read counts as gone (Read-TestbedLiveRecords), and
# a delete goes through Remove-TestbedStateFile. Never Remove-Item: it throws for a file that goes
# between its own look and its delete, whatever -ErrorAction says ("An object at the specified path ...
# does not exist", or "Access is denied" under Windows PowerShell 5.1), and that ends the run.

# The .json files of one of the testbed's state directories: full paths, in ordinal order of their
# names, which for the queue is its order. Nothing is asked of the files themselves. None when the
# directory cannot be listed.
function Get-TestbedStateFiles {
    param([string] $Directory)
    [string[]] $paths = @()
    try { $paths = [System.IO.Directory]::GetFiles($Directory, '*.json') } catch { return @() }
    [Array]::Sort($paths, [System.StringComparer]::OrdinalIgnoreCase)
    return $paths
}

# Deletes one of those files: $true when this call deleted it, $false when it had gone already or
# another run was deleting it at the same instant. Never throws.
function Remove-TestbedStateFile {
    param([string] $Path)
    try {
        if (-not [System.IO.File]::Exists($Path)) { return $false }
        [System.IO.File]::Delete($Path)
        return $true
    }
    catch { return $false }
}

# Leaves the queue: the ticket goes. Never throws.
function Exit-TestbedQueue {
    param([object] $Ticket)
    try { if ($null -ne $Ticket) { [void](Remove-TestbedStateFile ([string]$Ticket.Path)) } } catch { }
}

# Whether the run of a record still lives - a ticket, a waiting record or a lease: its process, started
# when the record says, and not another that took its id since. A record that does not say when its process
# started lives while a process of its id runs. GetProcessById and not Get-Process -Id: 0.4 ms against
# 21 ms a call under Windows PowerShell 5.1, and the gate asks it for every live lease at every start.
function Test-TestbedTicketAlive {
    param([object] $Record)
    $p = $null
    try { $p = [System.Diagnostics.Process]::GetProcessById([int]$Record.pid) } catch { }
    if ($null -eq $p) { return $false }
    try {
        if ($null -eq $Record.processStartUnix) { return $true }
        try { return (([DateTimeOffset]$p.StartTime).ToUnixTimeSeconds() -eq [long]$Record.processStartUnix) } catch { return $true }
    }
    finally { $p.Dispose() }
}

# The records of $Paths - tickets, waiting records - in their order, up to the one named $Until: Name, Path
# and Record of every one whose run still lives. One that cannot be read is passed over - another run may
# have deleted it, or still be writing it - and one whose run has ended is deleted. Never throws for a file
# that goes meanwhile.
function Read-TestbedLiveRecords {
    param([string[]] $Paths, [string] $Until = '')
    $live = @()
    foreach ($path in @($Paths)) {
        $name = [System.IO.Path]::GetFileName($path)
        if ($Until -and $name -eq $Until) { break }
        $record = $null
        try { $record = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json } catch { continue }
        if ($null -eq $record) { continue }
        if (-not (Test-TestbedTicketAlive $record)) { [void](Remove-TestbedStateFile $path); continue }
        $live += [pscustomobject]@{ Name = $name; Path = $path; Record = $record }
    }
    return $live
}

# The runs that queued before $Ticket's and still live, in their order: Name, Run and the Candidates each
# can use. None for no ticket.
function Get-TestbedQueueBefore {
    param([object] $Ticket)
    if ($null -eq $Ticket) { return @() }
    return @(Read-TestbedLiveRecords -Paths @(Get-TestbedStateFiles (Get-TestbedQueueDirectory)) -Until $Ticket.Name | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Run = [string]$_.Record.run; Candidates = @($_.Record.candidates) } })
}

# This run's turn in the queue: reads the tickets ahead of its own, deletes those of runs that have ended,
# and answers which of $Candidates it may not try yet (Select-TestbedQueueTurn). When its own ticket has gone
# it is written again under the same name, so the run keeps its place. That write can fail for a moment,
# while the old file is still being deleted ("Access is denied" under Windows PowerShell 5.1); the next
# turn tries it again. Files only.
function Get-TestbedQueueTurn {
    param([object] $Ticket, [string] $Run, [string[]] $Candidates)
    try { if (-not [System.IO.File]::Exists($Ticket.Path)) { [System.IO.File]::WriteAllText($Ticket.Path, $Ticket.Json, (New-Object System.Text.UTF8Encoding($false))) } } catch { }
    $live = @(Get-TestbedQueueBefore $Ticket)
    $live += [pscustomobject]@{ Name = $Ticket.Name; Run = $Run; Candidates = @($Candidates) }
    return (Select-TestbedQueueTurn -Tickets $live -Mine $Ticket.Name -Candidates $Candidates)
}

# Sleeps until a .json file under the testbed's state directory changes - a build VM's owner file, a
# lease, a ticket - or $Seconds pass. $true when something changed. After a change it gives the writer a
# second to finish, because a run removes its owner file just before it lets go of its lock.
function Wait-TestbedChange {
    param([int] $Seconds = $TestbedWaitSeconds)
    $root = Split-Path -Parent (Get-BuildRunnerDirectory)
    $watcher = New-Object System.IO.FileSystemWatcher($root, '*.json')
    try {
        $watcher.IncludeSubdirectories = $true
        $watcher.NotifyFilter = [System.IO.NotifyFilters]::FileName -bor [System.IO.NotifyFilters]::LastWrite
        $result = $watcher.WaitForChanged([System.IO.WatcherChangeTypes]::All, [int]($Seconds * 1000))
    }
    finally { $watcher.Dispose() }
    if ($result.TimedOut) { return $false }
    Start-Sleep -Seconds 1
    return $true
}

# One DCOM CIM session for the process: a new session a call costs three WMI operations, a kept one costs
# one. Every query names the properties it reads: Hyper-V's summary of a VM, asked for with everything,
# cost vmms 810 ms of processor.
function Get-TestbedCimSession {
    if ($null -eq $script:TestbedCimSession) { $script:TestbedCimSession = New-CimSession -SessionOption (New-CimSessionOption -Protocol Dcom) }
    return $script:TestbedCimSession
}

# A question that fails is not a "no". On a busy host a query about a VM that exists can fail, and a run that
# takes that for "Hyper-V has no such VM" never gets a VM and holds up every run queued behind it. So
# nothing here silences an error: a question that fails is asked twice more, over a new CIM session, 2 and
# 4 s later, and then throws what Hyper-V said.
$TestbedAskPauseSeconds = 2
function Invoke-TestbedQuestion {
    param([scriptblock] $Ask)
    for ($attempt = 1; $true; $attempt++) {
        try { return (& $Ask) }
        catch {
            if ($attempt -ge 3) { throw }
            $script:TestbedCimSession = $null
            Start-Sleep -Seconds ($TestbedAskPauseSeconds * $attempt)
        }
    }
}

# The rows of one narrow query. $Proof names a row every true answer holds, where there is one: an answer
# without it is a question that failed, however empty it looks.
function Get-TestbedHyperVRows {
    param([string] $Query, [scriptblock] $Proof = $null)
    return (Invoke-TestbedQuestion {
            $rows = @(Get-CimInstance -CimSession (Get-TestbedCimSession) -Namespace 'root\virtualization\v2' -Query $Query -ErrorAction Stop)
            if ($null -ne $Proof -and @($rows | Where-Object $Proof).Count -eq 0) { throw "Hyper-V's answer lacks the row every answer holds, so it is none ($Query)" }
            $rows
        })
}

# VMs by name, in one query for all of them: a row for each VM found, with Name, Id and State. The id is
# Msvm_ComputerSystem.Name, which the other queries ask by. A name Hyper-V has twice gives two rows. A name
# that is no plain VM name is refused before anything is asked. A name with no row is looked for in the
# whole list too, which always holds this PC itself: only a list that holds that row and not the name says
# that there is no such VM.
function Get-TestbedVms {
    param([string[]] $Name)
    $names = @($Name | Where-Object { $_ })
    foreach ($n in $names) { if ($n -notmatch '^[A-Za-z0-9._-]{1,64}$') { throw "'$n' is not a plain VM name; refusing to ask Hyper-V about it." } }
    if ($names.Count -eq 0) { return @() }
    $where = (@($names | ForEach-Object { "ElementName='$_'" }) -join ' OR ')
    $columns = 'SELECT Name, ElementName, EnabledState FROM Msvm_ComputerSystem'
    $rows = @(Get-TestbedHyperVRows "$columns WHERE $where")
    $found = @($rows | ForEach-Object { [string]$_.ElementName })
    if (@($names | Where-Object { $found -notcontains $_ }).Count -gt 0) {
        $rows = @(Get-TestbedHyperVRows $columns -Proof { [string]$_.Name -notmatch $TestbedVmIdPattern } | Where-Object { $names -contains [string]$_.ElementName -and [string]$_.Name -match $TestbedVmIdPattern })
    }
    return @($rows | ForEach-Object { [pscustomobject]@{ Name = [string]$_.ElementName; Id = [string]$_.Name; State = (ConvertFrom-TestbedEnabledState ([int]$_.EnabledState)) } })
}

# A VM's Hyper-V id as these queries take it: a GUID and nothing else, so it can go into WQL as it is.
$TestbedVmIdPattern = '^[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}$'
function Assert-TestbedVmId {
    param([string] $Id)
    if ($Id -notmatch $TestbedVmIdPattern) { throw "'$Id' is not a VM id; refusing to ask Hyper-V about it." }
}

# A VM's state by its id - Running, Saved, Off, Paused, or on its way to one - by one keyed query. '' when
# Hyper-V has no VM of that id.
function Get-TestbedVmStateById {
    param([string] $Id)
    Assert-TestbedVmId $Id
    $rows = @(Get-TestbedHyperVRows "SELECT EnabledState FROM Msvm_ComputerSystem WHERE Name='$Id'")
    if ($rows.Count -ne 1) { return '' }
    return (ConvertFrom-TestbedEnabledState ([int]$rows[0].EnabledState))
}

# Whether a VM's heartbeat reads OK, by its id: Msvm_HeartbeatComponent's OperationalStatus, whose first
# value is 2 for OK.
function Test-TestbedHeartbeat {
    param([string] $Id)
    Assert-TestbedVmId $Id
    $rows = @(Get-TestbedHyperVRows "SELECT OperationalStatus FROM Msvm_HeartbeatComponent WHERE SystemName='$Id'")
    if ($rows.Count -lt 1) { return $false }
    $status = @($rows[0].OperationalStatus)
    return ($status.Count -gt 0 -and [int]$status[0] -eq 2)
}

# The names of a VM's checkpoints, by its id: the settings Hyper-V keeps for the VM and for each of its
# checkpoints. The VM's own are in every answer. 0.1 s for a guest's 32 checkpoints on a busy host, where
# Get-VMSnapshot took 1.3 to 5 s.
function Get-TestbedCheckpointNames {
    param([string] $Id)
    Assert-TestbedVmId $Id
    $rows = @(Get-TestbedHyperVRows "SELECT ElementName, VirtualSystemType FROM Msvm_VirtualSystemSettingData WHERE VirtualSystemIdentifier='$Id'" -Proof { [string]$_.VirtualSystemType -like 'Microsoft:Hyper-V:System:*' })
    return @($rows | Where-Object { [string]$_.VirtualSystemType -like 'Microsoft:Hyper-V:Snapshot:*' } | ForEach-Object { [string]$_.ElementName })
}

# A VM's Hyper-V id by its name, kept for the rest of the script: an id does not change while the VM
# exists. Throws unless exactly one VM has the name. The build-VM runner has its own, Get-BuildVmId, which
# asks only for VMs on its pool's list.
function Get-TestbedVmId {
    param([string] $Name)
    if ($null -eq $script:TestbedVmIds) { $script:TestbedVmIds = @{} }
    if (-not $script:TestbedVmIds.ContainsKey($Name)) {
        $rows = @(Get-TestbedVms -Name @($Name))
        if ($rows.Count -ne 1) { throw "expected one VM named '$Name' on this host and found $($rows.Count)" }
        $script:TestbedVmIds[$Name] = [string]$rows[0].Id
    }
    return $script:TestbedVmIds[$Name]
}

# A VM's state by its name - Running, Saved, Off, Paused, or on its way to one - by one keyed query on its
# id. Throws when Hyper-V no longer has the VM.
function Get-TestbedVmState {
    param([string] $Name)
    $state = Get-TestbedVmStateById (Get-TestbedVmId $Name)
    if (-not $state) { throw "Hyper-V no longer has '$Name' on this host" }
    return [string]$state
}

# Hyper-V's time synchronisation service among the integration services of a VM or of a checkpoint, or $null when it is
# not there. By its component id first: the display name is in the language of Windows.
function Select-TimeSyncService([object[]] $Services) {
    $found = @($Services | Where-Object { ([string]$_.Id).ToUpperInvariant().EndsWith('2497F4DE-E9FA-4204-80E4-4B75C46419C0') })
    if ($found.Count -eq 0) { $found = @($Services | Where-Object { $null -ne $_ -and $_.Name -eq 'Time Synchronization' }) }
    if ($found.Count -eq 0) { return $null }
    return $found[0]
}

# Waits until a VM's heartbeat reads OK, asking every $TestbedHeartbeatSeconds, and throws once -Minutes
# have passed without it.
function Wait-TestbedHeartbeat {
    param([string] $Id, [int] $Minutes, [string] $What)
    $deadline = (Get-Date).AddMinutes($Minutes)
    while (-not (Test-TestbedHeartbeat $Id)) {
        if ((Get-Date) -ge $deadline) { throw "$What's heartbeat did not read OK within $Minutes minute(s)" }
        Start-Sleep -Seconds $TestbedHeartbeatSeconds
    }
}

# Restores a checkpoint over a test guest, by the guest's name. A guest that runs or is paused is saved
# first: a restore over a running guest can leave it out of PowerShell Direct's reach for minutes, where
# one saved first answers in seconds. -Start starts a guest the restore left stopped or saved, and waits
# up to 5 minutes for its heartbeat. Returns the state the restore left the guest in, before any start.
function Restore-TestbedCheckpoint {
    param([string] $Name, [string] $Checkpoint, [switch] $Start)
    $state = Get-TestbedVmState $Name
    if ($state -eq 'Running' -or $state -eq 'Paused') { Save-VM -Name $Name }
    Restore-VMSnapshot -VMName $Name -Name $Checkpoint -Confirm:$false
    $after = Get-TestbedVmState $Name
    if ($Start) {
        if ($after -ne 'Running') { Start-VM -Name $Name }
        Wait-TestbedHeartbeat -Id (Get-TestbedVmId $Name) -Minutes 5 -What $Name
    }
    return $after
}

# Every PowerShell Direct session opens here. On a busy host an opening can fail - "Opening the remote
# session failed with an unexpected state. State Broken." - and the next one works, so an opening that fails
# is tried again, over a new connection, until -Minutes have passed; then it throws. -Minutes 0 is one try,
# for a caller that asks again itself. Only the opening is repeated, never a command: one that was sent may
# have run in the guest. Two failures no time heals. A VM that does not run or is not there ends it at
# once. A refused password ends it at the third refusal, 30 s apart: each is a failed logon in the guest,
# and the tenth in ten minutes locks the account.
$TestbedConnectMinutes = 3
$TestbedConnectPauseSeconds = 2
$TestbedRefusedPauseSeconds = 30
function Open-TestbedSession {
    param([string] $VMName = '', [string] $VMId = '', [pscredential] $Credential, [double] $Minutes = $TestbedConnectMinutes, [scriptblock] $Say = $null)
    $target = @{ VMName = $VMName }
    if ($VMId) { $target = @{ VMId = $VMId } }
    $deadline = (Get-Date).AddMinutes($Minutes)
    $refusals = 0
    for ($attempt = 1; $true; $attempt++) {
        try { return (New-PSSession @target -Credential $Credential -ErrorAction Stop) }
        catch {
            $why = $_.Exception.Message
            $pause = $TestbedConnectPauseSeconds
            if ($why -match 'credential is invalid') { $refusals++; $pause = $TestbedRefusedPauseSeconds }
            if ($Minutes -le 0 -or $refusals -ge 3 -or [string]$_.FullyQualifiedErrorId -like 'InvalidVM*') { throw }
            if ((Get-Date).AddSeconds($pause) -ge $deadline) { throw "PowerShell Direct did not answer within $Minutes minutes: $why" }
            if ($null -ne $Say) { & $Say "PowerShell Direct to $VMName$VMId did not open at try ${attempt}: $why - again over a new connection in $pause s" }
            Start-Sleep -Seconds $pause
        }
    }
}

# A guest's clock beside this host's, over a session of its own. The host's clock is read on both sides of
# one short call, and their middle is taken for the instant the guest answered. The session is open and the
# guest's zone read before the first of the two, so that neither a second try at the opening nor the guest
# loading a module comes between them.
function Read-TestbedGuestClock {
    param([string] $VMName, [pscredential] $Credential, [double] $Minutes = $TestbedConnectMinutes, [scriptblock] $Say = $null)
    $session = Open-TestbedSession -VMName $VMName -Credential $Credential -Minutes $Minutes -Say $Say
    try {
        $zone = Invoke-Command -Session $session -ErrorAction Stop -ScriptBlock { $tz = Get-TimeZone; [pscustomobject]@{ Id = $tz.Id; OffsetMinutes = [int]$tz.GetUtcOffset([DateTime]::UtcNow).TotalMinutes } }
        $before = [DateTime]::UtcNow
        $ticks = Invoke-Command -Session $session -ErrorAction Stop -ScriptBlock { [DateTime]::UtcNow.Ticks }
        $after = [DateTime]::UtcNow
    }
    finally { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
    $hostUtc = $before.AddTicks([long](($after - $before).Ticks / 2))
    $guestUtc = [DateTime]::new([long]$ticks, [DateTimeKind]::Utc)
    return [pscustomobject]@{ GuestUtc = $guestUtc; HostUtc = $hostUtc; Skew = ($guestUtc - $hostUtc); Zone = [string]$zone.Id; OffsetMinutes = [int]$zone.OffsetMinutes }
}

# Brings back what a run left on its VM, tried again over a new connection. The connection a finished run's
# results come back over can fail to open on a busy host, and the next one works; without this a finished
# run is lost. $Work opens its own connection. It runs again after a failure, after a longer pause each
# time, until the lease the run held on the VM when it began would end - a renewal inside $Work does not move
# that - or is no longer the run's. Then the last failure is thrown. $Say gets a line for every failure that
# is tried again; $Reason is the lease's.
function Invoke-WhileLeased {
    param([string] $VMName, [string] $Reason, [string] $What, [scriptblock] $Work, [scriptblock] $Say, [int] $PauseSeconds = 2)
    $leaseEnds = 0L
    $lease = Get-TestbedLease -VMName $VMName
    if ($null -ne $lease) { $leaseEnds = [long]$lease.expiresUnix }
    for ($attempt = 1; $true; $attempt++) {
        try { return (& $Work) }
        catch {
            $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
            $pause = $PauseSeconds * $attempt
            if ($now + $pause -ge $leaseEnds -or (Get-LeaseDecision (Get-TestbedLease -VMName $VMName) $Reason $now) -ne 'ours') { throw }
            & $Say "$What failed at try ${attempt}: $($_.Exception.Message) - again over a new connection in $pause s, while the lease lasts"
            Start-Sleep -Seconds $pause
        }
    }
}
