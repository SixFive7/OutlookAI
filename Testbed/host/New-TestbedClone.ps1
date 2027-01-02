# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Makes clones of a testbed VM for its pool (Testbed/host/TestbedPool.ps1): whole copies of the VM
    at the checkpoint its runner restores, so that several runs can go at once. A dry run unless
    -Execute.

.DESCRIPTION
    Run it on the host, in Windows PowerShell 5.1 or PowerShell 7, as a member of the local Hyper-V
    Administrators group. It needs no elevation and no guest credential: nothing here logs on to a
    guest. A run that names a clone proves it afterwards.

    What a clone is. The checkpoint the source's runner restores - runnerBaseCheckpoint of the build
    VM, the frozen checkpoint of an Outlook guest, both in Testbed/testbed.json - is exported once
    with Export-VMSnapshot, which writes it as a VM of its own: the disk chain merged into one VHDX,
    and the memory the checkpoint was taken with. For each clone that export is imported as a copy
    with a new id, into a folder of its own beside the source's. It is renamed in the compatibility
    report, before it is registered, so the host never holds two VMs of one name. Then a checkpoint
    of it is taken, still saved, under the same name as the source's. So a runner finds that name on
    whichever pool member it takes, and a clone resumes where the source does: the same disk, memory
    and clock. A frozen guest's clone is frozen at the same instant, with its time synchronisation
    off. The export is deleted at the end.

    What a clone shares with its source: the computer name, the machine SID, the account and its
    password, the stores, the mail server on loopback, and the vTPM with its key protector, which
    unwraps on this host only. None of it meets another machine: the adapters are disconnected, and
    PowerShell Direct finds a VM by its Hyper-V name. A new computer name would need a restart, and a
    restart brings a frozen guest's clock back at the real date. So the runners hold a clone to its
    source's computer name, and a live run's opt-in is that name.

    Licences. A clone is one more Windows and Office like the ones the testbed already runs: Windows
    is the consumer Pro image, not activated, which does not expire, and the days of grace of a
    frozen guest's Office stand still with its clock. It adds nothing to what Testbed/MEDIA.md names.

    OutlookAI-Exchange is never cloned. It is signed in to a real Microsoft 365 tenant and holds the
    device state that goes with that: a copy would be a second device signed in there. It is refused
    by name, before anything else.

    Only names that TestbedPool.ps1 lists in the source's pool, and never the source itself: a clone
    that no runner and no idle-saver knows is a VM nothing uses and nothing saves. So list it there,
    make it, prove it with a run that names it, and record it in testbed.json's vmPools.

    Room. A clone holds at most what its source's checkpoint chain holds, merged, plus the
    checkpoint's saved memory. In practice it is far less: about 28 GB for a build clone and 40 GB
    for an indexed one. The export holds as much once more until it is deleted. The script refuses
    unless each drive has that for what goes on it, every clone and the export, plus 60 GB. A clone
    at rest is saved and takes no memory.

    The gate comes first (Testbed/host/TestbedLoad.ps1). An export and its imports load the host like
    a run does, so -Execute waits until a run could start: the pause switch off
    (Set-TestbedPause.ps1), and the host's processors under 70 % busy over the last 30 seconds, work
    at low priority not counted and the VMs that runs took in the last two minutes counted. It waits
    before it takes anything, says once a minute what for and since when, and gives up after
    -LeaseWaitMinutes with nothing changed.

    While it exports it holds the source's lease - it waits for a live one that somebody else holds,
    and never takes one over - and for the build VM the runner's lock too, so that no run restores
    the checkpoint while it is read. It waits for both at the head of the testbed's queue
    (TestbedPool.ps1, Join-TestbedQueue -Ahead), without asking Hyper-V or polling: it sleeps until a
    lock's owner file, a lease or a ticket changes, or 30 s pass. Both are let go as soon as the
    export is written, because the imports touch only the clones' own folders.

    Each clone gets the testbed's settings: AutomaticStartAction Nothing, AutomaticStopAction Save,
    automatic checkpoints off, Standard checkpoints. It rests saved on its checkpoint.

    Exit codes: 0 done, or a dry run that would proceed; 1 a step failed, and it says what is left on
    the host; 4 refused.

.PARAMETER Source
    The pool's source VM: OutlookAI-Build, OutlookAI-Indexed or OutlookAI-Unindexed.

.PARAMETER Name
    The clones' VM names, each one TestbedPool.ps1 lists in the source's pool, such as
    OutlookAI-Build2. Several, comma-separated: `pwsh -File` hands 'a','b' over as one string.

.PARAMETER Execute
    Make the clones. Without it, everything is checked and nothing is written.

.PARAMETER ExportRoot
    Where the export is staged and deleted again. Default: _exports in the project folder, which is
    the folder that holds the source VM's own folder.

.PARAMETER LeaseWaitMinutes
    How long to wait for the gate, and then again for the source's lease and the build runner's lock.
    Default 120.

.PARAMETER SelfTest
    Checks the refusals, the paths, the checkpoint each source is cloned from, as the committed
    testbed.json has it, and this file's own code. No Hyper-V. Runs on the build VM with every other
    -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/New-TestbedClone.ps1 -Source OutlookAI-Build -Name OutlookAI-Build2,OutlookAI-Build3
    pwsh -File Testbed/host/New-TestbedClone.ps1 -Source OutlookAI-Build -Name OutlookAI-Build2,OutlookAI-Build3 -Execute
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -VMName OutlookAI-Build2    # then prove each
#>
[CmdletBinding(DefaultParameterSetName = 'Clone')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Clone')] [string] $Source,
    [Parameter(Mandatory = $true, ParameterSetName = 'Clone')] [string[]] $Name,
    [Parameter(ParameterSetName = 'Clone')] [switch] $Execute,
    [Parameter(ParameterSetName = 'Clone')] [string] $ExportRoot,
    [Parameter(ParameterSetName = 'Clone')] [int] $LeaseWaitMinutes = 120,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# The gate: the pause switch and the load limit, asked before the source is taken. It brings the pools, the
# leases and ScriptHelpers.ps1 with it.
. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')

$ExchangeVmName = 'OutlookAI-Exchange'

$LeaseReasonPrefix = 'New-TestbedClone'
$DiskMarginBytes = 60GB

# =============================================================================================
# No Hyper-V and no output: -SelfTest checks every one.
# =============================================================================================

# Why these clones may not be made - or '' when they may. $ExistingNames: the VMs on the host.
function Get-CloneRefusal {
    param([string] $Source, [string[]] $Names, [string[]] $ExistingNames)
    foreach ($n in @(@($Source) + @($Names))) {
        if ([string]::Equals([string]$n, $ExchangeVmName, [System.StringComparison]::OrdinalIgnoreCase)) {
            return "$ExchangeVmName is never cloned: it holds a real Microsoft 365 sign-in and its device state, and a copy would be a second device signed in to that tenant."
        }
    }
    $pool = Get-TestbedPoolOf $Source
    if (-not $pool -or -not [string]::Equals($TestbedPools[$pool][0], $Source, [System.StringComparison]::Ordinal)) {
        return "'$Source' is not the source of a pool - TestbedPool.ps1's sources are $((@($TestbedPools.Keys | ForEach-Object { $TestbedPools[$_][0] })) -join ', '), each spelled as listed."
    }
    if (@($Names).Count -lt 1) { return 'no clone was named.' }
    $members = @($TestbedPools[$pool] | Select-Object -Skip 1)
    $seen = @()
    foreach ($n in @($Names)) {
        if ([string]::Equals([string]$n, $Source, [System.StringComparison]::OrdinalIgnoreCase)) { return "'$n' is the source itself." }
        if ($members -cnotcontains $n) {
            return "'$n' is not a clone TestbedPool.ps1 lists in the $pool pool ($(if ($members.Count -gt 0) { $members -join ', ' } else { 'none listed' })). List it there first: a clone no runner and no idle-saver knows is a VM nothing uses and nothing saves."
        }
        if ($seen -ccontains $n) { return "'$n' is named twice." }
        $seen += $n
        foreach ($existing in @($ExistingNames)) {
            if ([string]::Equals([string]$existing, $n, [System.StringComparison]::OrdinalIgnoreCase)) {
                return "a VM named '$n' exists already. This script makes clones; it never replaces one."
            }
        }
    }
    return ''
}

# Where a clone's files go: a folder of its own beside its source's - its configuration, checkpoints
# and smart paging there, its disks in "Virtual Hard Disks" in it - so none of the source's file names,
# its VHDX names or its checkpoint ids, can meet one of the clone's.
function Get-ClonePaths {
    param([string] $Name, [string] $ProjectPath)
    $vmDir = [System.IO.Path]::Combine($ProjectPath, $Name)
    return [pscustomobject]@{ VmDir = $vmDir; VhdDir = [System.IO.Path]::Combine($vmDir, 'Virtual Hard Disks') }
}

# Where the one export of a source is staged: a folder of these clones' own, because another call may copy the same source
# for others, and each deletes its export when its own clones are made.
function Get-ExportDir {
    param([string] $Source, [string[]] $Names, [string] $ExportRoot)
    return [System.IO.Path]::Combine($ExportRoot, "$Source-for-$($Names -join '-')")
}

# What each drive must have free, by its root: $EachBytes for the export and for every clone, each on the drive it goes on,
# and the margin once a drive.
function Get-SpaceNeeds {
    param([string] $ExportRoot, [string] $ProjectPath, [int] $Clones, [long] $EachBytes)
    $needs = @{}
    foreach ($place in @($ExportRoot) + @($ProjectPath) * $Clones) {
        $root = [System.IO.Path]::GetPathRoot($place)
        if (-not $needs.ContainsKey($root)) { $needs[$root] = [long]$DiskMarginBytes }
        $needs[$root] += $EachBytes
    }
    return $needs
}

# The checkpoint a source is cloned from: the one its runner restores, as testbed.json records it.
function Get-SourceCheckpointName {
    param($Testbed, [string] $Source)
    $pool = Get-TestbedPoolOf $Source
    if ($pool -eq 'build') {
        $cp = [string]$Testbed.buildVm.runnerBaseCheckpoint
        if (-not $cp) { throw 'testbed.json has no buildVm.runnerBaseCheckpoint.' }
        return $cp
    }
    if ($pool -eq 'indexed' -or $pool -eq 'unindexed') {
        $record = $null
        if ($null -ne $Testbed.frozenClocks) { $record = $Testbed.frozenClocks.$Source }
        if ($null -eq $record -or -not [string]$record.checkpoint) { throw "testbed.json's frozenClocks has no checkpoint for '$Source'." }
        return [string]$record.checkpoint
    }
    throw "'$Source' is in no pool."
}

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "New-TestbedClone.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No Hyper-V."

    Write-Host '== what may be cloned =='
    Assert-SelfTestEqual 'the Exchange VM never, naming why' $true ((Get-CloneRefusal 'OutlookAI-Exchange' @('OutlookAI-Exchange2') @()).Contains('Microsoft 365'))
    Assert-SelfTestEqual 'nor in any case' $true ((Get-CloneRefusal 'outlookai-exchange' @('OutlookAI-Build2') @()).Contains('never cloned'))
    Assert-SelfTestEqual 'nor under its name' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build2', 'OutlookAI-Exchange') @()).Contains('never cloned'))
    Assert-SelfTestEqual 'a pool source and clones it lists may' '' (Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build2', 'OutlookAI-Build3') @('OutlookAI-Build', 'OutlookAI-Indexed'))
    Assert-SelfTestEqual 'and an Outlook guest''s clone' '' (Get-CloneRefusal 'OutlookAI-Indexed' @('OutlookAI-Indexed3') @())
    Assert-SelfTestEqual 'a VM in no pool is no source' $true ((Get-CloneRefusal 'OutlookAI-TestVM' @('OutlookAI-TestVM2') @()).Contains('not the source of a pool'))
    Assert-SelfTestEqual 'a clone is no source either' $true ((Get-CloneRefusal 'OutlookAI-Build2' @('OutlookAI-Build3') @()).Contains('not the source of a pool'))
    Assert-SelfTestEqual 'nor is a source spelled otherwise' $true ((Get-CloneRefusal 'outlookai-build' @('OutlookAI-Build2') @()).Contains('not the source of a pool'))
    Assert-SelfTestEqual 'the source itself is no clone' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build') @()).Contains('the source itself'))
    Assert-SelfTestEqual 'a name the pool does not list is refused, saying where to list it' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build9') @()).Contains('List it there first'))
    Assert-SelfTestEqual 'and another pool''s clone' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Indexed3') @()).Contains('not a clone TestbedPool.ps1 lists'))
    Assert-SelfTestEqual 'and a padded name' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build2 ') @()) -ne '')
    Assert-SelfTestEqual 'and a name given twice' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build2', 'OutlookAI-Build2') @()).Contains('named twice'))
    Assert-SelfTestEqual 'and no name at all' $true ((Get-CloneRefusal 'OutlookAI-Build' @() @()).Contains('no clone'))
    Assert-SelfTestEqual 'a VM that exists is never replaced' $true ((Get-CloneRefusal 'OutlookAI-Build' @('OutlookAI-Build2') @('outlookai-build2')).Contains('never replaces'))
    Assert-SelfTestEqual 'names arriving as one comma-joined string are split' 'OutlookAI-Build2|OutlookAI-Build3' ((Split-CommaList @('OutlookAI-Build2, OutlookAI-Build3')) -join '|')

    Write-Host '== where it goes =='
    $p = Get-ClonePaths -Name 'OutlookAI-Build2' -ProjectPath 'X:\VMs\OutlookAI'
    Assert-SelfTestEqual 'a folder of its own beside its source''s, its disks in "Virtual Hard Disks" in it' 'X:\VMs\OutlookAI\OutlookAI-Build2|X:\VMs\OutlookAI\OutlookAI-Build2\Virtual Hard Disks' ("$($p.VmDir)|$($p.VhdDir)")
    Assert-SelfTestEqual 'and one export of the source for them all, in the project folder''s _exports, apart from another call''s' 'X:\_exports\OutlookAI-Build-for-OutlookAI-Build2-OutlookAI-Build3|X:\_exports\OutlookAI-Build-for-OutlookAI-Build2' ("$(Get-ExportDir -Source 'OutlookAI-Build' -Names @('OutlookAI-Build2', 'OutlookAI-Build3') -ExportRoot 'X:\_exports')|$(Get-ExportDir -Source 'OutlookAI-Build' -Names @('OutlookAI-Build2') -ExportRoot 'X:\_exports')")
    $one = Get-SpaceNeeds -ExportRoot 'X:\VMs\_exports' -ProjectPath 'X:\VMs' -Clones 2 -EachBytes 30GB
    $two = Get-SpaceNeeds -ExportRoot 'Y:\_exports' -ProjectPath 'x:\VMs' -Clones 1 -EachBytes 30GB
    Assert-SelfTestEqual 'one drive needs room for the export, every clone and the margin' '1|150' ("$($one.Count)|$($one['X:\'] / 1GB)")
    Assert-SelfTestEqual 'an export on another drive is counted there, each drive with a margin of its own' '2|90|90' ("$($two.Count)|$($two['X:\'] / 1GB)|$($two['Y:\'] / 1GB)")

    Write-Host '== the checkpoint each source is cloned from (the committed testbed.json) =='
    $testbed = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $PSScriptRoot) 'testbed.json')) | ConvertFrom-Json
    Assert-SelfTestEqual 'the build VM: the base its runner restores' ([string]$testbed.buildVm.runnerBaseCheckpoint) (Get-SourceCheckpointName $testbed 'OutlookAI-Build')
    Assert-SelfTestEqual 'the indexed guest: its frozen checkpoint' ([string]$testbed.frozenClocks.'OutlookAI-Indexed'.checkpoint) (Get-SourceCheckpointName $testbed 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'the unindexed guest: its frozen checkpoint' ([string]$testbed.frozenClocks.'OutlookAI-Unindexed'.checkpoint) (Get-SourceCheckpointName $testbed 'OutlookAI-Unindexed')
    $threw = ''
    try { [void](Get-SourceCheckpointName $testbed 'OutlookAI-Exchange') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'the Exchange VM has none' $true ($threw -ne '')

    Write-Host '== this file =='
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $commands = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
    $names = @($commands | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
    foreach ($forbidden in @('Remove-VM', 'Stop-VM', 'Restart-VM', 'Start-VM', 'Restore-VMSnapshot', 'Remove-VMSnapshot', 'Remove-VMCheckpoint', 'Remove-VMHardDiskDrive', 'Set-VMProcessor', 'Set-VMMemory', 'Stop-Process')) {
        Assert-SelfTestEqual "it never calls $forbidden" $false ($names -contains $forbidden)
    }
    $removes = @($commands | Where-Object { $_.GetCommandName() -eq 'Remove-Item' } | ForEach-Object { $_.Extent.Text })
    Assert-SelfTestEqual 'it deletes nothing but its own export' '' (@($removes | Where-Object { $_ -notmatch '^Remove-Item -LiteralPath \$exportDir ' }) -join ' ; ')
    Assert-SelfTestEqual 'it never asks the host for its default folders' $false ($names -contains 'Get-VMHost')
    $renames = @($commands | Where-Object { $_.GetCommandName() -eq 'Rename-VM' } | ForEach-Object { $_.Extent.Text })
    Assert-SelfTestEqual 'it renames only the VM in an import''s report, before it is registered' '1|1' ("{0}|{1}" -f @($renames | Where-Object { $_ -match '^Rename-VM -VM \$report\.VM ' }).Count, $renames.Count)
    # The gate and the waits, looked for in the code after this function, whose own lines name the same text.
    $selfTestAst = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-SelfTest' }, $false))
    $runCode = ''
    if ($selfTestAst.Count -eq 1) { $runCode = [System.IO.File]::ReadAllText($PSCommandPath).Substring($selfTestAst[0].Extent.EndOffset) }
    $gateAt = $runCode.IndexOf('$gate = Wait-TestbedGate -Run $leaseReason')
    $takeAt = $runCode.IndexOf("'Set-TestbedLease.ps1') -VMName `$Source -Minutes")
    Assert-SelfTestEqual 'the gate is waited for before the source is taken - the runner''s lock and the lease' $true ($gateAt -gt 0 -and $gateAt -lt $runCode.IndexOf('[System.IO.File]::Open($lockPath') -and $gateAt -lt $takeAt)
    Assert-SelfTestEqual 'and one that does not open ends the run with nothing changed' $true ($runCode.IndexOf('if (-not $gate.Go) {') -gt $gateAt -and $runCode.IndexOf('if (-not $gate.Go) {') -lt $runCode.IndexOf('Export-VMSnapshot'))
    $queuedAt = $runCode.IndexOf('$ticket = Join-TestbedQueue -Run $leaseReason')
    Assert-SelfTestEqual 'it waits for its source at the head of the queue, from before it asks for the lock or the lease' $true ($queuedAt -gt 0 -and $runCode.Contains('-Candidates @($Source) -Ahead') -and $queuedAt -lt $runCode.IndexOf('[System.IO.File]::Open($lockPath') -and $queuedAt -lt $takeAt)
    Assert-SelfTestTrue 'it makes its export folder itself and never goes on in one that is there' ($runCode.Contains('New-Item -ItemType Directory -Path $exportDir') -and $runCode.IndexOf('$exportMade = $true') -gt $runCode.IndexOf('New-Item -ItemType Directory -Path $exportDir') -and $runCode.Contains('if ($exportMade) { Say "  a partial export is at $exportDir'))
    $againAt = $runCode.IndexOf('exists since this script checked')
    Assert-SelfTestTrue 'and looks for the clone again just before it imports it' ($againAt -gt $takeAt -and $againAt -lt $runCode.IndexOf('Compare-VM -Path'))
    Assert-SelfTestEqual 'it sleeps on the testbed''s files, never polls, and leaves the queue on every path' $true (([regex]::Matches($runCode, [regex]::Escape('[void](Wait-TestbedChange)'))).Count -eq 2 -and -not $runCode.Contains('Start-Sleep') -and $runCode.Contains('Exit-TestbedQueue $ticket'))

    Write-Host ''
    Write-Host 'NOT COVERED HERE, because it needs Hyper-V: the export, the imports, the settings and the checkpoints. Clones made with -Execute, and the runs that prove them, cover them.'
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# The clones.
# =============================================================================================
function Get-TimeSyncEnabled([object[]] $Services) {
    $timeSync = Select-TimeSyncService $Services
    if ($null -eq $timeSync) { return $null }
    return [bool]$timeSync.Enabled
}

$names = @(Split-CommaList $Name)
$existing = @(Get-VM -ErrorAction Stop | ForEach-Object { $_.Name })
$refusal = Get-CloneRefusal -Source $Source -Names $names -ExistingNames $existing
if ($refusal) { Stop-Refused $refusal }
$pool = Get-TestbedPoolOf $Source
$sourceVm = @(Get-VM -Name $Source -ErrorAction SilentlyContinue)
if ($sourceVm.Count -ne 1) { Stop-Refused "expected one VM named '$Source' on this host, found $($sourceVm.Count)." }
$sourceVm = $sourceVm[0]

$testbed = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent $PSScriptRoot) 'testbed.json')) | ConvertFrom-Json
$checkpointName = Get-SourceCheckpointName $testbed $Source
$checkpoint = @(Get-VMSnapshot -VM $sourceVm | Where-Object { $_.Name -ceq $checkpointName })
if ($checkpoint.Count -ne 1) { Stop-Refused "'$Source' has $($checkpoint.Count) checkpoint(s) named '$checkpointName', not one." }
$checkpoint = $checkpoint[0]
# Only a checkpoint taken running carries memory, and with it a frozen guest's clock. Hyper-V says so
# on the checkpoint itself: one taken running reads Saved.
if ([string]$checkpoint.State -ne 'Saved') { Stop-Refused "'$checkpointName' holds no running guest (its state is $($checkpoint.State)); a clone of it would cold-boot, and a frozen guest's would come back at the real date." }
$sourceTimeSync = Get-TimeSyncEnabled (@($checkpoint | Get-VMIntegrationService))

# The project folder: the one that holds the source's own folder. A clone goes beside it.
$projectPath = [System.IO.Path]::GetDirectoryName(([string]$sourceVm.Path).TrimEnd('\'))
if (-not $projectPath) { Stop-Refused "Hyper-V gives '$Source' no folder ($($sourceVm.Path)), so a clone has no place beside it." }
if (-not $ExportRoot) { $ExportRoot = [System.IO.Path]::Combine($projectPath, '_exports') }
$exportDir = Get-ExportDir -Source $Source -Names $names -ExportRoot $ExportRoot
$plans = @($names | ForEach-Object { [pscustomobject]@{ Name = $_; Paths = (Get-ClonePaths -Name $_ -ProjectPath $projectPath) } })
foreach ($dir in @(@($exportDir) + @($plans | ForEach-Object { $_.Paths.VmDir; $_.Paths.VhdDir }))) {
    if (Test-Path -LiteralPath $dir) { Stop-Refused "'$dir' exists already. Clones get folders of their own; remove what is there by hand once you know what it is." }
}

# What it will take: the checkpoint's disk chain - a merged VHDX is at most that - and its saved memory,
# once for the export and once for every clone.
$chainBytes = 0L
foreach ($disk in @(Get-VMHardDiskDrive -VMSnapshot $checkpoint)) {
    $path = [string]$disk.Path
    while ($path) {
        $vhd = Get-VHD -Path $path
        $chainBytes += [long]$vhd.FileSize
        $path = [string]$vhd.ParentPath
    }
}
$needs = Get-SpaceNeeds -ExportRoot $ExportRoot -ProjectPath $projectPath -Clones $plans.Count -EachBytes ($chainBytes + [long]$checkpoint.MemoryStartup)
Say "== New-TestbedClone: $Source -> $($names -join ', ') ($(if ($Execute) { 'EXECUTE' } else { 'DRY RUN' })) =="
Say ("  from       '{0}' of {1}, taken {2:yyyy-MM-dd HH:mm} (local), time sync {3}" -f $checkpointName, $Source, $checkpoint.CreationTime, $(if ($sourceTimeSync) { 'ON' } elseif ($null -eq $sourceTimeSync) { 'not found' } else { 'OFF (frozen)' }))
Say ("  disk       the chain {0:N1} GB and its memory {1:N1} GB, for the export and each of {2} clone(s), plus {3:N0} GB a drive" -f ($chainBytes / 1GB), ($checkpoint.MemoryStartup / 1GB), $plans.Count, ($DiskMarginBytes / 1GB))
$tooFull = @()
foreach ($root in @($needs.Keys)) {
    $space = '{0} has {1:N1} GB free of the {2:N1} GB this needs there' -f $root, ((New-Object System.IO.DriveInfo($root)).AvailableFreeSpace / 1GB), ($needs[$root] / 1GB)
    Say "             $space"
    if ((New-Object System.IO.DriveInfo($root)).AvailableFreeSpace -lt $needs[$root]) { $tooFull += $space }
}
Say "  export     $exportDir"
foreach ($plan in $plans) { Say "  $($plan.Name)  $($plan.Paths.VmDir), its disks in $($plan.Paths.VhdDir)" }
if ($tooFull.Count -gt 0) { Stop-Refused "$($tooFull -join '; ')." }
if (-not $Execute) {
    Say 'DRY RUN. Nothing was changed. With -Execute this would:'
    Say "  0. wait, holding nothing, for the testbed's gate: the pause switch off and the host's processors under $(Format-Percent $TestbedLoadLimitPercent) busy over the last $TestbedLoadWindowSeconds s, work at low priority not counted (TestbedLoad.ps1)"
    Say "  1. take $Source's lease$(if ($pool -eq 'build') { ' and the build runner''s lock' }) (waiting, never taking one over), export '$checkpointName' once, let both go"
    Say '  2. for each clone: import the export as a copy with a new id, renamed before it is registered, into its folders'
    Say '  3. set AutomaticStartAction Nothing, AutomaticStopAction Save, automatic checkpoints off, Standard checkpoints'
    Say "  4. check it is saved, disconnected, and keeps the checkpoint's time sync; take '$checkpointName' of it"
    Say '  5. delete the export'
    exit 0
}

$leaseReason = "$LeaseReasonPrefix $($names -join ',')"
# ---- 0. the gate: waits holding nothing, before the source is taken.
Say "gate: the pause switch, then the host's load over the last $TestbedLoadWindowSeconds s (Testbed/host/TestbedLoad.ps1)"
$gate = Wait-TestbedGate -Run $leaseReason -What "New-TestbedClone.ps1 -Source $Source -Name $($names -join ',')" -TimeoutMinutes $LeaseWaitMinutes -Say { param($line) Say $line }
if (-not $gate.Go) { Say "FAILED: the gate did not open in $LeaseWaitMinutes minutes - $($gate.Why). Nothing was changed."; exit 1 }
Say "gate: $(Format-TestbedGateOpen -Look $gate.Look -PendingPercent $gate.Pending.Percent -PendingCount $gate.Pending.Count)"
$lock = $null
$leaseTaken = $false
$exportMade = $false
$exportDone = $false
$ticket = $null
try {
    # ---- 1. hold the source, export once, let it go - waiting at the head of the testbed's queue
    $deadline = (Get-Date).AddMinutes($LeaseWaitMinutes)
    $ticket = Join-TestbedQueue -Run $leaseReason -What "New-TestbedClone.ps1 -Source $Source -Name $($names -join ',')" -Candidates @($Source) -Ahead
    if ($pool -eq 'build') {
        $lockPath = Join-Path (Get-BuildRunnerDirectory) (Get-BuildRunnerLockNames $Source).Lock
        $said = $false
        while ($null -eq $lock) {
            try { $lock = [System.IO.File]::Open($lockPath, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None) }
            catch [System.IO.IOException] {
                if (-not $said) { Say "waiting: a run holds $Source's runner lock"; $said = $true }
                if ((Get-Date) -ge $deadline) { throw "$Source's runner lock stayed held for $LeaseWaitMinutes minutes" }
                # Asked again as soon as a lock's owner file goes - a run lets go of its lock right
                # after it - or after 30 s.
                [void](Wait-TestbedChange)
            }
        }
    }
    $said = $false
    while (-not $leaseTaken) {
        try {
            & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $Source -Minutes 90 -Reason $leaseReason | Out-Null
            $leaseTaken = $true
        }
        catch {
            # Somebody else's, which Set-TestbedLease.ps1 never takes over, or somebody is at it this moment.
            if (-not $said) { Say "waiting: $($_.Exception.Message)"; $said = $true }
            if ((Get-Date) -ge $deadline) { throw "$Source could not be leased in $LeaseWaitMinutes minutes: $($_.Exception.Message)" }
            [void](Wait-TestbedChange)
        }
    }
    Say "holding $Source$(if ($null -ne $lock) { ' (lease and runner lock)' } else { ' (lease)' }); exporting '$checkpointName'"
    $t0 = Get-Date
    New-Item -ItemType Directory -Path $exportDir | Out-Null
    $exportMade = $true
    Export-VMSnapshot -VMSnapshot $checkpoint -Path $exportDir
    $exportDone = $true
    Say ("  exported in {0:N0} s" -f ((Get-Date) - $t0).TotalSeconds)
}
catch {
    Say "FAILED: $($_.Exception.Message)"
    if ($exportMade) { Say "  a partial export is at $exportDir - delete it by hand" }
    $exportDone = $false
}
finally {
    if ($leaseTaken) {
        try { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $Source -Release -Reason $leaseReason | Out-Null }
        catch { Say "the lease on $Source could not be released: $($_.Exception.Message)" }
    }
    if ($null -ne $lock) { $lock.Dispose() }
    Exit-TestbedQueue $ticket
    Say "let $Source go"
}
if (-not $exportDone) { exit 1 }

$vmcx = @(Get-ChildItem -LiteralPath $exportDir -Recurse -Filter '*.vmcx' -File | Where-Object { $_.Directory.Name -eq 'Virtual Machines' })
if ($vmcx.Count -ne 1) { Say "FAILED: the export holds $($vmcx.Count) VM configuration(s), not one - it is at $exportDir"; exit 1 }
foreach ($plan in $plans) {
    $cloneName = $plan.Name
    if (@(Get-VM | Where-Object { $_.Name -eq $cloneName }).Count -gt 0 -or (Test-Path -LiteralPath $plan.Paths.VmDir)) {
        Say "FAILED: $cloneName or its folder $($plan.Paths.VmDir) exists since this script checked, so somebody else made it. Nothing of it was touched. The export is at $exportDir - delete it by hand."
        exit 1
    }
    try {
        # ---- 2. import as a copy with a new id, renamed before it is registered
        $t0 = Get-Date
        $report = Compare-VM -Path $vmcx[0].FullName -Copy -GenerateNewId -VirtualMachinePath $plan.Paths.VmDir -SnapshotFilePath $plan.Paths.VmDir -SmartPagingFilePath $plan.Paths.VmDir -VhdDestinationPath $plan.Paths.VhdDir
        $problems = @($report.Incompatibilities | ForEach-Object { "$($_.MessageId): $($_.Message)" })
        if ($problems.Count -gt 0) { throw ("the import reports $($problems.Count) incompatibilit(y/ies): " + ($problems -join ' | ')) }
        Rename-VM -VM $report.VM -NewName $cloneName
        $imported = Import-VM -CompatibilityReport $report
        Say ("{0}: imported in {1:N0} s, id {2}" -f $imported.Name, ((Get-Date) - $t0).TotalSeconds, $imported.Id)
        $clone = @(Get-VM -Name $cloneName)
        if ($clone.Count -ne 1) { throw "Hyper-V lists $($clone.Count) VMs named '$cloneName' after the import" }
        $clone = $clone[0]
        if ($clone.Id -eq $sourceVm.Id) { throw 'the clone has the source''s id' }
        if (@(Get-VM -Name $Source).Count -ne 1) { throw "Hyper-V no longer lists exactly one '$Source'" }

        # ---- 3. the testbed's settings
        Set-VM -VM $clone -AutomaticStartAction Nothing -AutomaticStopAction Save -AutomaticCheckpointsEnabled $false -CheckpointType Standard
        foreach ($nic in @(Get-VMNetworkAdapter -VM $clone | Where-Object { $_.SwitchName })) {
            Disconnect-VMNetworkAdapter -VMNetworkAdapter $nic
            Say "  disconnected its adapter '$($nic.Name)' from '$($nic.SwitchName)'"
        }

        # ---- 4. checked and checkpointed
        $clone = Get-VM -Name $cloneName
        if ([string]$clone.State -ne 'Saved') { throw "it is $($clone.State), not Saved - the export did not carry the checkpoint's memory, and a start would cold-boot it" }
        $cloneTimeSync = Get-TimeSyncEnabled (@(Get-VMIntegrationService -VM $clone))
        if ($cloneTimeSync -ne $sourceTimeSync) { throw "its time sync reads $cloneTimeSync, the checkpoint's $sourceTimeSync" }
        if (@(Get-VMNetworkAdapter -VM $clone | Where-Object { $_.SwitchName }).Count -gt 0) { throw 'an adapter of it is still connected' }
        Checkpoint-VM -VM $clone -SnapshotName $checkpointName
        $taken = @(Get-VMSnapshot -VM $clone | Where-Object { $_.Name -ceq $checkpointName })
        if ($taken.Count -ne 1) { throw "it has $($taken.Count) checkpoint(s) named '$checkpointName' after Checkpoint-VM" }
        $inCheckpoint = Get-TimeSyncEnabled (@($taken[0] | Get-VMIntegrationService))
        if ($inCheckpoint -ne $sourceTimeSync) { throw "time sync in its '$checkpointName' reads $inCheckpoint, the source's $sourceTimeSync" }
        $clone = Get-VM -Name $cloneName
        $disks = @(Get-VMHardDiskDrive -VM $clone | ForEach-Object { $_.Path })
        Say ("  {0}, {1} CPU, {2:N0} GB {3} memory, AutomaticStart {4}, AutomaticStop {5}, automatic checkpoints {6}, time sync {7}" -f $clone.State, $clone.ProcessorCount, ($clone.MemoryStartup / 1GB), $(if ($clone.DynamicMemoryEnabled) { 'dynamic' } else { 'static' }), $clone.AutomaticStartAction, $clone.AutomaticStopAction, $clone.AutomaticCheckpointsEnabled, $(if ($cloneTimeSync) { 'ON' } else { 'OFF' }))
        Say "  disk $($disks -join ', ')"
        Say "  checkpoint '$checkpointName' taken $($taken[0].CreationTime.ToString('yyyy-MM-dd HH:mm:ss')) (local)"
    }
    catch {
        Say "FAILED on ${cloneName}: $($_.Exception.Message)"
        Say "  the export is still at $exportDir - delete it by hand once the clones are sorted out"
        $now = @(Get-VM -Name $cloneName -ErrorAction SilentlyContinue)
        if ($now.Count -gt 0) { Say "  a VM named '$cloneName' is registered ($($now[0].State)); its files are in $($plan.Paths.VmDir). Remove it by hand (Remove-VM, then that folder) before running this again." }
        exit 1
    }
}

# ---- 5. the export is gone
Remove-Item -LiteralPath $exportDir -Recurse -Force
Say ''
Say "== DONE: $($names -join ', ') rest saved on '$checkpointName', copies of $Source's; the export deleted =="
Say 'Next: prove each with a run that names it, then record it in Testbed/testbed.json, vmPools:'
foreach ($plan in $plans) {
    if ($pool -eq 'build') { Say "  pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -VMName $($plan.Name)" }
    else { Say "  pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName $($plan.Name)" }
}
foreach ($plan in $plans) {
    Say ("  {{ `"vmName`": `"{0}`", `"fromCheckpoint`": `"{1}`", `"checkpoint`": `"{1}`" }}" -f $plan.Name, $checkpointName)
}
exit 0
