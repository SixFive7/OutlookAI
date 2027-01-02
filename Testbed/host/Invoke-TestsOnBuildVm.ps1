# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Tests one commit on a build VM: the non-live suite and every script self-test, on a machine that is put
    back to the same checkpoint before every run. It brings the results back under .work\: a summary, the
    TRX files and every log. Its exit code is the verdict. The non-live tests and the self-tests are run in
    no other way.

.DESCRIPTION
    Run it on the host. It needs membership of the local Hyper-V Administrators group, not elevation, and the
    guest credential (below). It runs no test on this PC: it archives a commit here, and everything else
    happens on the VM.

    WHAT ONE RUN DOES
      1. Resolves -Ref in -RepoPath to one commit and archives it with `git archive`. It tests a commit and
         never a working tree, so that every result names a revision anybody can check out. When HEAD has
         uncommitted changes, the run says how many it left out.
      2. Makes the revision's NuGet packages ready, so that no VM is held while they are staged: from the
         store that every checkout shares, or here with Testbed/host/Publish-LiveTierPayload.ps1
         (PackageFeedStore.ps1).
      3. Takes a free build VM of the pool, or the one -VMName names: its lock, and a lease, which keeps the
         idle-saver away. It waits while every VM is busy and while the gate is closed (both below).
      4. Restores the base checkpoint, resumes the VM, and checks that it is OAI-BUILD, logged on as the
         autologon account, in the UTC time zone, with its clock equal to this PC's.
      5. Copies in the archive, Testbed/guest/Invoke-BuildVmRun.ps1 and a request file, starts the guest
         script and follows its log until it writes done.txt. That script restores from the VM's offline feed,
         builds, and runs `dotnet test --filter Category!=Live`, narrowed by -Filter; without -Filter in two
         halves side by side, each with a TRX file. Beside it runs every -SelfTest under Testbed\ and Tools\.
         Then the zone pass: it sets the VM to W. Europe Standard Time, runs the tests marked
         `TimeZone=Machine` again, those that can read the machine's zone, and sets the zone back.
      6. When the VM's feed still lacks a package, stages the revision's packages afresh and runs step 5 once
         more.
      7. Fetches the results, restores the base checkpoint, which leaves the VM saved, releases the lease and
         the lock, and writes summary.txt and summary.json.
      8. When it passed, removes its copies of what the commit can make again. A run that did not pass keeps
         everything; the next run in any checkout of the repository clears its copies once it ended 60 minutes
         ago or more (RunCopies.ps1).

    A CHECKPOINT FOR EVERY RUN. Everything a run writes goes with the restore, also what it writes outside its
    own folder: the NuGet and temp folders, HKCU, a test host that did not exit. So no run depends on the
    runs before it. The base checkpoint was taken of a running VM, so restoring it leaves the VM saved.

    SEVERAL RUNS AT ONCE. One run on a VM at a time, and as many VMs as the pool has: OutlookAI-Build and its
    clones (Testbed/host/TestbedPool.ps1), whole copies of it, so any of them gives a commit the same run. Each
    has a lock file under %SystemDrive%\OutlookAI-Testbed\build-vm\, for all checkouts of this PC. The lock is
    an open file, so a run that dies releases it with its process, and the next run restores the checkpoint
    whatever state it finds. A run that waits holds a ticket in the testbed's queue, first come first served,
    says every minute what holds each VM, and gives up after -QueueTimeoutMinutes. While it waits it reads
    files alone: questions to Hyper-V from many waiting runs would take a good part of this PC's processors.
    A lease that somebody holds by hand (Set-TestbedLease.ps1) keeps runs off that VM until it is released or
    ends.

    A CALLER THAT DIES. A run that is stopped halfway would leave its VM running and its memory held. So each
    run starts a janitor once it holds the lock: this same file with -JanitorForPid, hidden, and started
    through WMI so that it is no child of the caller and outlives it. It waits for the run's process to end.
    When the run wrote its end line to runs.log, the janitor just exits. Otherwise it takes the lock, restores
    the base checkpoint, saves the VM, releases the dead run's lease, and says so in janitor.log beside the
    lock. It never touches the VM without the lock.

    THE GATE (Testbed/host/TestbedLoad.ps1). Before a run touches any VM it looks at the pause switch
    (Testbed/host/Set-TestbedPause.ps1 -On) and at this PC's load. It waits, holding no lock and no lease,
    while the switch is on, or while the processors were 70 % busy or more over the last 30 seconds with work
    at normal priority. When it has a VM's lock the start is decided once more, with the VMs other runs just
    took and the processors and memory the test VMs share. This wait counts against -QueueTimeoutMinutes;
    summary.txt gives it as 'gate', apart from the 'queue' for a VM.

    THE PRIVATE LIST OF PERSONAL DATA. Tools/Checks/check-personal-data.ps1 knows the identifiers it guards
    only from .work\personal-data\identifiers.json, which is never committed. A run with self-tests copies
    that file to the VM, from this checkout's .work or else from the main checkout's: beside the run and
    outside its results, so that it is never fetched back, and the restore takes it away. A run that finds no
    list says in its log, in the first line of its summary and in summary.json that the known identifiers were
    not checked.

    THE CREDENTIAL comes only through Testbed/host/Get-GuestCredential.ps1, from the main checkout or
    -CredentialRepoRoot, so this runs from any worktree. It is never printed or written.

    ONLY THE BUILD POOL. This restores checkpoints, which would destroy the state of any other VM. So the pool is
    a list and no parameter, -VMName may only name a member of it, any other name is refused before Hyper-V is
    asked, and the computer name on the VM must read OAI-BUILD before anything is copied in.

    EXIT CODES
        0  PASS      the revision built, and every selected test and every self-test passed
        1  FAIL      a test or a self-test failed, in the suite or in the zone pass; one of the two hung or
                     crashed; the VM's zone could not be set or put back; or the filter selected no test at
                     all. A zone pass that selects no test is no failure: a narrow -Filter may leave out every
                     marked test
        2  BUILD     the revision did not restore or build
        3  INFRA     the revision was not tested: the VM, the lock, the copy or a time limit failed and no
                     result came back. An error on this side after the results came back is a note beside
                     them, and a run that stopped halfway with a failing test in its TRX file is FAIL
        4  REFUSED   bad arguments, a ref that is not a commit, no credential

.PARAMETER Ref
    What to test: a commit, a branch, a tag, HEAD - anything `git rev-parse` resolves to a commit in
    -RepoPath. Default HEAD. Positional.

.PARAMETER RepoPath
    The repository or worktree -Ref is resolved in, and whose .work\ gets the results. Default: the checkout
    this script is in, so the copy in a worktree tests that worktree's HEAD.

.PARAMETER Filter
    A narrower dotnet test filter, added to Category!=Live. It can narrow the run and never widen it to the
    live tests. Example: 'FullyQualifiedName~T1.SweepSortWiringTests'.

.PARAMETER SkipSuite
    Run only the self-tests.

.PARAMETER SkipSelfTests
    Run only the suite.

.PARAMETER SelfTestInclude
    Run only the self-tests of scripts whose path in the repository matches one of these wildcards, for
    example 'Testbed/host/Restart-Guest.ps1' or 'Testbed/guest/*'. Several in one string, with commas between
    them, because `pwsh -File` hands a list over as one string.

.PARAMETER ResultsRoot
    Where run directories go. Default <RepoPath>\.work\build-vm-runs, gitignored.

.PARAMETER CredentialRepoRoot
    The checkout that holds McpServer\OutlookAI.McpServer.Tests\live-fixtures\vm-credentials.json. Default: the
    main checkout of -RepoPath's repository.

.PARAMETER QueueTimeoutMinutes
    How long to wait for a build VM and for the gate. Default 480: a run that gives up has tested nothing, and
    starts again at the end of the queue.

.PARAMETER RunTimeoutMinutes
    How long the work on the VM may take before the run is given up as INFRA. Default 60.

.PARAMETER KeepVmRunning
    Leave the VM running after the run, with its state, to look at it over PowerShell Direct. The next run
    restores the checkpoint all the same.

.PARAMETER VMName
    Use this build VM of the pool and wait for it while it is busy: to prove a new clone, or to look at one
    machine. Default: whichever is free. A name outside the build pool is refused.

.PARAMETER JanitorForPid
    Internal, not for use by hand: the process id of the run a janitor watches.

.PARAMETER JanitorRunId
    Internal: the id of that run.

.PARAMETER JanitorVmName
    Internal: the build VM that run took.

.PARAMETER SelfTest
    Tests the decisions, the TRX reader, summary.json's shape, the queue and the package store on scratch
    files under %TEMP%, that every Hyper-V call names the build VM's variables and none stops, removes or
    checkpoints a VM, and that this file, the guest script and Testbed/testbed.json agree. No Hyper-V, no git,
    no VM, no credential.

.EXAMPLE
    # From an agent's worktree: test its HEAD, the whole non-live suite and every self-test.
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1

.EXAMPLE
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -Ref origin/master
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -Ref 1a2b3c4 -Filter 'FullyQualifiedName~T1.Sweep' -SkipSelfTests
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -SkipSuite -SelfTestInclude 'Testbed/host/*'

.EXAMPLE
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -SelfTest
#>
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run', Position = 0)] [string] $Ref = 'HEAD',
    [Parameter(ParameterSetName = 'Run')] [string]   $RepoPath,
    [Parameter(ParameterSetName = 'Run')] [string]   $Filter = '',
    [Parameter(ParameterSetName = 'Run')] [switch]   $SkipSuite,
    [Parameter(ParameterSetName = 'Run')] [switch]   $SkipSelfTests,
    [Parameter(ParameterSetName = 'Run')] [string[]] $SelfTestInclude = @(),
    [Parameter(ParameterSetName = 'Run')] [string]   $ResultsRoot,
    [Parameter(ParameterSetName = 'Run')] [string]   $CredentialRepoRoot,
    [Parameter(ParameterSetName = 'Run')] [int]      $QueueTimeoutMinutes = 480,
    [Parameter(ParameterSetName = 'Run')] [int]      $RunTimeoutMinutes = 60,
    [Parameter(ParameterSetName = 'Run')] [switch]   $KeepVmRunning,
    [Parameter(ParameterSetName = 'Run')] [string]   $VMName,
    [Parameter(Mandatory = $true, ParameterSetName = 'Janitor')] [int]    $JanitorForPid,
    [Parameter(Mandatory = $true, ParameterSetName = 'Janitor')] [string] $JanitorRunId,
    [Parameter(Mandatory = $true, ParameterSetName = 'Janitor')] [string] $JanitorVmName,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# ---------------------------------------------------------------------------------------------
# The build VM. -SelfTest holds these values equal to Testbed/testbed.json's buildVm block and to the
# guest script's defaults.
# ---------------------------------------------------------------------------------------------
# The build pool of TestbedPool.ps1: OutlookAI-Build and its clones, whole copies of it with the same
# computer name, account and base checkpoint. $BuildVmName is the member this run or janitor holds, set by
# Use-PoolVm; every Hyper-V call below names it.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')
# The gate: the pause switch and the load limit, looked at before any member is touched.
. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')
# What a run leaves on this PC that its commit can make again, and how it goes.
. (Join-Path $PSScriptRoot 'RunCopies.ps1')
# The revision's packages, ready before a VM is taken and shared by every run that needs the same ones.
. (Join-Path $PSScriptRoot 'PackageFeedStore.ps1')
$BuildVmPool = @($TestbedPools['build'])
$BuildVmName = ''
$BuildVmComputerName = 'OAI-BUILD'
$BuildVmUser = 'vmadmin'
# The base every run restores: Windows with the .NET 11 SDK, in UTC. Each member of the pool has its own of
# this name (Testbed/README.md section 1c).
$BaseCheckpointName = 'CP-04-SDK11-TEST-READY-UTC'
# The guest's time zone. UTC, and not this PC's W. Europe, so that a test that depends on the zone fails
# here. The base checkpoint holds it, and a run refuses a guest that reads another: in W. Europe exactly
# those tests would pass.
$BuildVmTimeZone = 'UTC'
$GuestRunRoot = 'C:\OutlookAI-Q5\run'
$GuestFeedRoot = 'C:\OutlookAI-Q5\nuget-offline'
$GuestScriptName = 'Invoke-BuildVmRun.ps1'
# The private list of personal data: where the guard reads it in a checkout, and where a run puts it on the
# VM, beside the run and outside its results. Invoke-BuildVmRun.ps1 moves it into the source tree's .work for
# the self-tests; -SelfTest holds the two scripts to the same name.
$PrivateListRelative = '.work\personal-data\identifiers.json'
$GuestPrivateListRelative = 'personal-data\identifiers.json'
$LeaseReasonPrefix = 'Invoke-TestsOnBuildVm'
$MaxClockSkewSeconds = 2

# See EXIT CODES in the help.
$ExitCodes = [ordered]@{ PASS = 0; FAIL = 1; BUILD = 2; INFRA = 3; REFUSED = 4 }

# The suite's TRX files under a run's trx folder: one, or two when nothing narrows the suite, because then
# its two halves run side by side. The guest script's Get-SuiteHalves writes them; -SelfTest holds the two to
# the same names.
function Get-SuiteTrxFiles([string] $RequestFilter) {
    if ($RequestFilter.Trim()) { return @('suite.trx') }
    return @('suite.trx', 't3\suite-t3.trx')
}

# What is wrong with one of a suite's $Of TRX files as it was read back, or '': it did not come back, or it
# is one of two and holds no test. Neither half of the suite is ever empty, and the other half's tests would
# hide it.
function Get-SuiteTrxFault([string] $Name, [object] $Result, [int] $Of) {
    if ($null -eq $Result) { return "$Name did not come back" }
    if ($Of -gt 1 -and [int]$Result.Counts['total'] -eq 0) { return "$Name holds no test" }
    return ''
}

# The zone pass's zone, which is this PC's and the two Outlook guests': not UTC, and with daylight saving. The
# tests that can read the machine's zone run a second time in it; the guest switches to it and back inside the
# run.
$ZonePassTimeZone = 'W. Europe Standard Time'

# What the host asks the guest while a run goes: the new whole lines of the guest script's log, whether that
# script lives, and whether it has finished. It goes over PowerShell Direct as a script block, and -SelfTest
# runs it here on a file it locks itself.
# A log that cannot be opened is Busy and never an error, because the guest script may be writing to it at that
# moment; the next call reads what this one could not. FileShare.ReadWrite, so that the guest's writer is never
# shut out either.
# With $wait it answers as soon as done.txt is there or the script has ended, and after $wait seconds at the
# latest, so that a run that has finished does not hold its VM until the next call.
$PollGuestBlock = {
    param($log, $from, $procId, $done, $wait = 0)
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    while ($clock.Elapsed.TotalSeconds -lt $wait -and -not (Test-Path -LiteralPath $done) -and $null -ne (Get-Process -Id $procId -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 500 }
    $text = ''
    $next = $from
    $busy = $false
    if (Test-Path -LiteralPath $log) {
        try {
            $fs = [System.IO.File]::Open($log, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                if ($fs.Length -gt $from) {
                    [void]$fs.Seek($from, [System.IO.SeekOrigin]::Begin)
                    $buffer = New-Object byte[] ([int]($fs.Length - $from))
                    $read = $fs.Read($buffer, 0, $buffer.Length)
                    $end = -1
                    if ($read -gt 0) { $end = [Array]::LastIndexOf($buffer, [byte]10, $read - 1) }
                    if ($end -ge 0) {
                        $text = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $end + 1)
                        $next = $from + $end + 1
                    }
                }
            }
            finally { $fs.Dispose() }
        }
        catch [System.IO.IOException] { $busy = $true }
    }
    $isDone = Test-Path -LiteralPath $done
    $code = $null
    if ($isDone) {
        try { $code = ([System.IO.File]::ReadAllText($done)).Trim() }
        catch [System.IO.IOException] { $isDone = $false; $busy = $true }
        # There but empty: the guest has made the file and not written to it yet. Not finished until the exit
        # code can be read: a '20' read as '' would skip the second try with new packages.
        if ($isDone -and -not $code) { $isDone = $false; $busy = $true }
    }
    [pscustomobject]@{
        Text  = $text.TrimStart([char]0xFEFF)
        Next  = $next
        Alive = ($null -ne (Get-Process -Id $procId -ErrorAction SilentlyContinue))
        Done  = $isDone
        Code  = $code
        Busy  = $busy
    }
}

# Only whether the guest script lives and has finished: what Wait-GuestDone needs, without the log.
$GuestStateBlock = {
    param($procId, $done)
    [pscustomobject]@{
        Alive = ($null -ne (Get-Process -Id $procId -ErrorAction SilentlyContinue))
        Done  = (Test-Path -LiteralPath $done)
    }
}

# The guest's half of handing packages over: the names its feed holds, and adding an archive's files to it, only
# those it lacks. Returns how many it added.
$FeedNamesBlock = {
    param($feed)
    if (Test-Path -LiteralPath $feed) { Get-ChildItem -LiteralPath $feed -File | ForEach-Object { $_.Name } }
}
$AddPackagesBlock = {
    param($zip, $feed)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (-not (Test-Path -LiteralPath $feed)) { New-Item -ItemType Directory -Force -Path $feed | Out-Null }
    $n = 0
    $z = [System.IO.Compression.ZipFile]::OpenRead($zip)
    try {
        foreach ($e in $z.Entries) {
            if (-not $e.Name) { continue }
            $target = Join-Path $feed $e.Name
            if (-not (Test-Path -LiteralPath $target)) { [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, $target); $n++ }
        }
    }
    finally { $z.Dispose() }
    $n
}

# One of the guest's result files as it stands, for a run that left no results.zip. Read with sharing and tried
# again, for the same reason as above; $null when it is not there or cannot be read at all.
$ReadGuestLogBlock = {
    param($path)
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    for ($attempt = 1; $attempt -le 10; $attempt++) {
        try {
            $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                $reader = New-Object System.IO.StreamReader($fs, [System.Text.Encoding]::UTF8)
                return $reader.ReadToEnd()
            }
            finally { $fs.Dispose() }
        }
        catch [System.IO.IOException] { Start-Sleep -Milliseconds (200 * $attempt) }
    }
    return $null
}

# The helpers the scripts share. Every program call goes through Invoke-NativeCommand, because Windows
# PowerShell 5.1 would otherwise end the script on a program's first line on stderr.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

# =============================================================================================
# Pure decisions: no Hyper-V, no git, no file but those -SelfTest names.
# =============================================================================================

# The only VMs this script may touch: the build pool's. It restores checkpoints, which would destroy the state
# of any other VM. Names are compared whole and without case, as Hyper-V compares them.
function Test-IsBuildVmName {
    param([string] $Name)
    if ([string]::IsNullOrWhiteSpace($Name) -or $Name -ne $Name.Trim()) { return $false }
    foreach ($member in $BuildVmPool) {
        if ([string]::Equals($Name, $member, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

# The pool members a run may take, in the order it tries them: all of them, or the one -VMName names, in the
# pool's spelling. A name that is no build VM is refused.
function Get-PoolCandidates {
    param([string] $Pinned)
    if (-not $Pinned) { return @($BuildVmPool) }
    if (-not (Test-IsBuildVmName $Pinned)) { throw "'$Pinned' is not a build VM of the pool ($($BuildVmPool -join ', '))." }
    return @($BuildVmPool | Where-Object { [string]::Equals($_, $Pinned, [System.StringComparison]::OrdinalIgnoreCase) })
}

# Why the guest is refused before anything is copied in, or '' when it is OAI-BUILD, logged on as the autologon
# account, in $BuildVmTimeZone. The zone is compared exactly: 'UTC' is not 'GMT Standard Time', which has
# British summer time.
function Get-GuestRefusal {
    param([string] $Computer, [string] $User, [string] $TimeZone)
    if (-not [string]::Equals($Computer, $BuildVmComputerName, [System.StringComparison]::OrdinalIgnoreCase) -or $User -ne $BuildVmUser) {
        return "the VM answers as '$User' on '$Computer', not '$BuildVmUser' on '$BuildVmComputerName'. Refusing to copy anything into it."
    }
    if (-not [string]::Equals($TimeZone, $BuildVmTimeZone, [System.StringComparison]::Ordinal)) {
        return "the VM's time zone is '$TimeZone', not '$BuildVmTimeZone': '$BaseCheckpointName' is not the base Testbed/README.md section 1c takes. Refusing to run the suite in the wrong zone."
    }
    return ''
}

# Whether a string is a run id as New-RunId makes it, with the -2 to -99 that New-RunDirectory adds to one that
# is taken. The janitor gets it on its command line and searches runs.log for it, so nothing else is accepted.
function Test-IsRunId {
    param([string] $Text)
    return ([string]$Text) -cmatch '^\d{8}-\d{6}-[0-9a-f]{12}(-[1-9][0-9]?)?$'
}

# Whether runs.log has the run's own end line, which the run writes last. A janitor then has nothing to do.
function Test-RunEnded {
    param([string] $History, [string] $RunId)
    foreach ($line in ([string]$History -split "`r?`n")) {
        if ($line -cmatch ('^\S+ \S+  end    ' + [regex]::Escape($RunId) + '  ')) { return $true }
    }
    return $false
}

# Who holds a member's lock, from its owner file's record. A record whose process has ended names nobody: a host
# that restarts during a run leaves that run's owner file behind until the next run writes its own.
function Format-LockHolder {
    param([object] $Owner, [bool] $Alive)
    if ($null -eq $Owner -or -not $Alive) { return 'another run' }
    return "run $($Owner.runId) (pid $($Owner.pid), $($Owner.ref) in $($Owner.repo), started $($Owner.startedLocal))"
}

# The line runs.log gets when a run takes a lock and finds the owner file of an earlier run whose process ended
# without an end line, as after a restart of the host, which stops its janitor too. '' for anything else: a run
# that still goes, one that ended, a janitor's record, this run's own. It is no end line, so a janitor that
# still watches that run puts the VM back all the same.
function Get-GoneRunLine {
    param([object] $Owner, [bool] $Alive, [string] $History, [string] $RunId, [string] $VmName)
    if ($null -eq $Owner -or $Alive) { return '' }
    $id = [string]$Owner.runId
    if (-not (Test-IsRunId $id) -or $id -ceq $RunId) { return '' }
    if (Test-RunEnded -History $History -RunId $id) { return '' }
    return "gone   $id  its process had ended with no end line; run $RunId found its owner file as it took $VmName"
}

# The host's verdict. Where the guest's run.json and the TRX files came back, they decide: an error on this side,
# such as a failed poll or a fetch that had to be repeated, is then a note beside the verdict and does not make a
# tested run "not tested". INFRA only when no verdict came back at all. The TRX file also decides what the guest
# cannot see: a filter that selected nothing passes there and fails here. A TRX file of a run that did not finish
# counts for the failures it shows and never as a pass, because the rest of that run was not seen.
function Get-HostVerdict {
    param(
        [string] $GuestVerdict,     # the guest script's verdict from run.json, or '' when none came back
        [string] $InfraError,       # set when something on the host side went wrong during the run
        [object] $Trx,              # ConvertFrom-TrxText's result, or $null
        [bool]   $SuiteRequested,
        [int]    $SelfTestsRun,
        [int]    $SelfTestsFailed,
        [bool]   $ZonePassRequested = $false,   # the run asked for the zone pass
        [object] $ZonePass = $null,             # run.json's zonePass record, or $null
        [object] $ZoneTrx = $null,              # ConvertFrom-TrxText's result for the zone pass, or $null
        [string[]] $TrxFaults = @()             # what is amiss with the suite's TRX files (Get-SuiteTrxFault)
    )
    if (-not $GuestVerdict) {
        $why = 'the guest script left no verdict - no run.json came back'
        if ($InfraError) { $why = $InfraError }
        if ($SuiteRequested -and $null -ne $Trx -and ($Trx.Counts['failed'] + $Trx.Counts['other']) -gt 0) {
            return [pscustomobject]@{ Verdict = 'FAIL'; Why = "$($Trx.Counts['failed'] + $Trx.Counts['other']) test(s) did not pass, by the suite's TRX file - the run did not finish: $why" }
        }
        if ($SuiteRequested -and $null -ne $ZoneTrx -and ($ZoneTrx.Counts['failed'] + $ZoneTrx.Counts['other']) -gt 0) {
            return [pscustomobject]@{ Verdict = 'FAIL'; Why = "$($ZoneTrx.Counts['failed'] + $ZoneTrx.Counts['other']) test(s) did not pass in the zone pass, by its TRX file - the run did not finish: $why" }
        }
        return [pscustomobject]@{ Verdict = 'INFRA'; Why = $why }
    }
    switch ($GuestVerdict) {
        'REFUSED' { return [pscustomobject]@{ Verdict = 'REFUSED'; Why = 'the guest script refused the request' } }
        'PACKAGES-MISSING' {
            $why = 'the offline feed still lacks packages after staging them'
            if ($InfraError) { $why = "the packages this revision needs could not be staged: $InfraError" }
            return [pscustomobject]@{ Verdict = 'INFRA'; Why = $why }
        }
        'RESTORE-FAILED' { return [pscustomobject]@{ Verdict = 'BUILD'; Why = 'the restore failed' } }
        'BUILD-FAILED' { return [pscustomobject]@{ Verdict = 'BUILD'; Why = 'the build failed' } }
        'SUITE-BROKEN' {
            if ($null -ne $ZonePass -and [string]$ZonePass.state -eq 'broken') { return [pscustomobject]@{ Verdict = 'FAIL'; Why = "the zone pass in $($ZonePass.timeZone) did not complete: $($ZonePass.why)" } }
            return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the suite hung, crashed or left no TRX file' }
        }
        'FAIL' { }
        'PASS' { }
        default { return [pscustomobject]@{ Verdict = 'INFRA'; Why = "the guest script left a verdict this runner does not know ('$GuestVerdict')" } }
    }
    if ($SuiteRequested) {
        if ($null -eq $Trx) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the suite ran and no TRX file came back' } }
        if (@($TrxFaults).Count -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = "the suite ran and $(@($TrxFaults) -join ' and '), so what half of it did is not known" } }
        if ($Trx.Counts['total'] -eq 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the filter selected no test - nothing was tested' } }
        $zoneWhy = ''
        if ($ZonePassRequested) { $zoneWhy = Get-ZonePassFailure -ZonePass $ZonePass -ZoneTrx $ZoneTrx }
        if ($Trx.Counts['failed'] -gt 0 -or $Trx.Counts['other'] -gt 0) {
            $why = "$($Trx.Counts['failed'] + $Trx.Counts['other']) test(s) did not pass"
            if ($zoneWhy) { $why += "; $zoneWhy" }
            return [pscustomobject]@{ Verdict = 'FAIL'; Why = $why }
        }
        if ($zoneWhy) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = $zoneWhy } }
    }
    if ($SelfTestsFailed -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = "$SelfTestsFailed self-test(s) failed" } }
    if ($GuestVerdict -eq 'FAIL') { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the guest script reported a failure' } }
    if (-not $SuiteRequested -and $SelfTestsRun -eq 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'no self-test was selected - nothing was tested' } }
    return [pscustomobject]@{ Verdict = 'PASS'; Why = '' }
}

# Why the zone pass fails a run whose suite ran, or '' when it does not. A pass that selected no test does not: a
# narrow -Filter may leave out every marked test. T1/TimeZoneMarkerTests fails a test that should be marked.
function Get-ZonePassFailure {
    param([object] $ZonePass, [object] $ZoneTrx)
    if ($null -eq $ZonePass) { return 'the zone pass left no record in run.json' }
    $zone = [string]$ZonePass.timeZone
    switch ([string]$ZonePass.state) {
        'broken' { return "the zone pass in $zone did not complete: $($ZonePass.why)" }
        'none-selected' { return '' }
        'skipped' { return "the zone pass in $zone did not run: $($ZonePass.why)" }
    }
    if ($null -eq $ZoneTrx) { return "the zone pass in $zone ran and no TRX file came back" }
    $bad = $ZoneTrx.Counts['failed'] + $ZoneTrx.Counts['other']
    if ($bad -gt 0) { return "$bad test(s) did not pass in $zone" }
    if ([string]$ZonePass.state -ne 'passed') { return "the zone pass in $zone ended '$($ZonePass.state)'" }
    return ''
}

# The private list a run takes to the VM: this checkout's, or else the main checkout's; $null when neither has one.
function Find-PrivateList([string] $Checkout, [string] $MainCheckout) {
    foreach ($root in @($Checkout, $MainCheckout)) {
        if (-not $root) { continue }
        $candidate = Join-Path $root $PrivateListRelative
        if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    }
    return $null
}

# The summary of a run that stops before it has a VM, and the line it ends with.
function Write-StoppedBeforeVm([string] $RunDir, [string] $RunId, [string] $Why) {
    [System.IO.File]::WriteAllText((Join-Path $RunDir 'summary.txt'), "== $RunId - INFRA (exit $($ExitCodes['INFRA'])) - $Why ==`r`n")
    return "$Why (INFRA, exit $($ExitCodes['INFRA']))"
}

# What a run says about the check of personal data: State for summary.json, Line for summary.txt, and Headline for
# the first line when the known identifiers were not checked, so that nobody takes the run for a full check.
function Get-PersonalDataState([bool] $SelfTestsSkipped, [string] $StagedFrom, [object] $GuestPlaced, [string[]] $LookedIn) {
    if ($SelfTestsSkipped) { return [pscustomobject]@{ State = 'self-tests skipped'; Line = $null; Headline = $null } }
    if (-not $StagedFrom) {
        return [pscustomobject]@{
            State    = 'not checked: no private list'
            Line     = "personal   NOT CHECKED: no private list at $($LookedIn -join ' or ') - check-personal-data's self-test held the tree to the generic shapes only, and the known identifiers were not checked"
            Headline = 'personal-data identifiers NOT checked (no private list)'
        }
    }
    if ([string]$GuestPlaced -ne 'placed') {
        return [pscustomobject]@{
            State    = 'not checked: staged, not placed'
            Line     = "personal   NOT CHECKED: the private list was staged but the VM did not put it in the source tree ('$GuestPlaced') - the known identifiers were not checked"
            Headline = 'personal-data identifiers NOT checked (the list did not reach the tree)'
        }
    }
    return [pscustomobject]@{
        State    = 'checked'
        Line     = 'personal   the known identifiers were checked against the private list, staged for this run only - never fetched back, and reverted with the VM'
        Headline = $null
    }
}

# What summary.json says. Every list is a JSON array at every length: built inside $( ), PowerShell would make one
# failed test an object and no skipped tests null, and a caller that reads .failed[] would break on that.
function New-RunSummary {
    param(
        [string]   $RunId,
        [object]   $Verdict,        # Get-HostVerdict's result
        [System.Collections.IDictionary] $Revision,
        [string]   $Filter,         # '' when the suite was skipped
        [object]   $Trx,            # ConvertFrom-TrxText's result, or $null
        [object[]] $SelfTests,      # run.json's selfTests
        [object[]] $SelfTestSkips,  # run.json's selfTestSkips
        [string]   $GuestVerdict,
        [string]   $HostError,
        [object[]] $BuildErrors,
        [bool]     $PackagesStaged,
        [System.Collections.IDictionary] $Timings,
        [System.Collections.IDictionary] $GuestPhases,
        [string]   $Results,
        [string]   $Vm,             # the pool member the run took; '' when it took none
        [bool]     $ZonePassRequested = $false,
        [object]   $ZonePass = $null,      # run.json's zonePass record, or $null
        [object]   $ZoneTrx = $null,       # ConvertFrom-TrxText's result for the zone pass, or $null
        [string]   $PersonalData = ''      # Get-PersonalDataState's State; '' when not known
    )
    $failed = @()
    $skipped = @()
    $suite = $null
    if ($null -ne $Trx) { $failed = @($Trx.Failed); $skipped = @($Trx.Skipped); $suite = $Trx.Counts }
    # The zone pass: null when the run did not ask for one. Its lists are arrays at every length too.
    $zonePassSummary = $null
    if ($ZonePassRequested) {
        $zoneFailed = @()
        $zoneSkipped = @()
        $zoneCounts = $null
        if ($null -ne $ZoneTrx) { $zoneFailed = @($ZoneTrx.Failed); $zoneSkipped = @($ZoneTrx.Skipped); $zoneCounts = $ZoneTrx.Counts }
        $zonePassSummary = [ordered]@{ timeZone = $ZonePassTimeZone; state = 'no record'; why = 'the zone pass left no record in run.json'; filter = $null; readBack = $null; restoredTo = $null; suite = $zoneCounts; failed = $zoneFailed; skipped = $zoneSkipped }
        if ($null -ne $ZonePass) {
            foreach ($k in @('timeZone', 'state', 'why', 'filter', 'readBack', 'restoredTo')) {
                if ($null -ne $ZonePass.$k) { $zonePassSummary[$k] = [string]$ZonePass.$k }
            }
        }
    }
    $ran = @($SelfTests | Where-Object { $null -ne $_ })
    $failures = @($ran | Where-Object { -not $_.passed } | ForEach-Object { [string]$_.path })
    $filterValue = $null
    if ($Filter) { $filterValue = $Filter }
    return [ordered]@{
        runId          = $RunId
        verdict        = $Verdict.Verdict
        why            = $Verdict.Why
        exitCode       = $ExitCodes[$Verdict.Verdict]
        vm             = $(if ($Vm) { $Vm } else { $null })
        revision       = $Revision
        filter         = $filterValue
        suite          = $suite
        failed         = $failed
        skipped        = $skipped
        zonePass       = $zonePassSummary
        selfTests      = [ordered]@{ run = $ran.Count; failed = $failures.Count; skippedByReason = @($SelfTestSkips | Where-Object { $null -ne $_ }).Count; failures = $failures }
        guestVerdict   = $GuestVerdict
        hostError      = $HostError
        buildErrors    = @($BuildErrors | Where-Object { $null -ne $_ })
        packagesStaged = $PackagesStaged
        timings        = $Timings
        guestPhases    = $GuestPhases
        results        = $Results
        personalData   = $(if ($PersonalData) { $PersonalData } else { $null })
    }
}

# summary.txt's lines for the zone pass: what it ran, how it came out, and the zone a new process read in it and
# after it, which shows that it ran where it says and that the VM was put back.
function Format-ZonePassLines {
    param([bool] $Requested, [object] $ZonePass, [object] $ZoneTrx)
    if (-not $Requested) { return @('zone pass  skipped, with the suite') }
    if ($null -eq $ZonePass) { return @("zone pass  $ZonePassTimeZone - not known: no zone pass came back in run.json") }
    $head = "zone pass  $($ZonePass.timeZone)"
    $state = [string]$ZonePass.state
    $out = @()
    if ($null -ne $ZoneTrx -and $ZoneTrx.Counts['total'] -gt 0) {
        $c = $ZoneTrx.Counts
        $other = ''
        if ($c['other'] -gt 0) { $other = ", $($c['other']) other" }
        $out += ('{0}: {1} total: {2} passed, {3} failed, {4} skipped{5} - filter {6}' -f $head, $c['total'], $c['passed'], $c['failed'], $c['skipped'], $other, $ZonePass.filter)
    }
    elseif ($state -eq 'none-selected' -or $null -ne $ZoneTrx) { $out += "${head}: no test this run selects is marked - filter $($ZonePass.filter)" }
    else {
        $why = [string]$ZonePass.why
        if (-not $why) { $why = 'its TRX file did not come back' }
        $out += "${head}: $state - $why"
    }
    if ($ZonePass.readBack -or $ZonePass.restoredTo) { $out += "           a new process read '$($ZonePass.readBack)' in it and '$($ZonePass.restoredTo)' after it" }
    return $out
}

# A list of failed tests for summary.txt, at most 50 of them by name.
function Add-FailedTests {
    param([System.Collections.Generic.List[string]] $Lines, [string] $Title, [object[]] $Failed, [string] $TrxFile)
    $all = @($Failed | Where-Object { $null -ne $_ })
    if ($all.Count -eq 0) { return }
    $Lines.Add('')
    $Lines.Add($Title)
    foreach ($f in @($all | Select-Object -First 50)) { $Lines.Add("  $($f.name)"); if ($f.message) { $Lines.Add("      $($f.message)") } }
    if ($all.Count -gt 50) { $Lines.Add("  ... and $($all.Count - 50) more - see $TrxFile") }
}

# Starts a program through WMI's Win32_Process.Create, so that it is no child of this process and outlives it:
# hidden, and below normal priority, because WMI would start it at normal priority whatever this process runs at.
# Returns what Create answers: ReturnValue, 0 when it started, and ProcessId.
function Start-DetachedProcess([string] $CommandLine) {
    $startup = New-CimInstance -CimClass (Get-CimClass -ClassName Win32_ProcessStartup) -Property @{ ShowWindow = [uint16]0; PriorityClass = [uint32]16384 } -ClientOnly
    return (Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $CommandLine; ProcessStartupInformation = $startup })
}

function Invoke-SelfTest {
    Start-SelfTest

    Write-Host "Invoke-TestsOnBuildVm.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No Hyper-V, no git, no VM, no credential."
    Write-Host ''
    Write-Host '== the only VMs it acts on: the build pool =='
    Assert-SelfTestEqual 'OutlookAI-Build is a build VM' $true (Test-IsBuildVmName 'OutlookAI-Build')
    Assert-SelfTestEqual 'in any case, as Hyper-V compares names' $true (Test-IsBuildVmName 'outlookai-build')
    Assert-SelfTestEqual 'the pool starts with OutlookAI-Build' 'OutlookAI-Build' $BuildVmPool[0]
    Assert-SelfTestEqual 'and every clone it lists is a build VM' 0 @($BuildVmPool | Where-Object { -not (Test-IsBuildVmName $_) }).Count
    Assert-SelfTestEqual 'OutlookAI-Indexed is not' $false (Test-IsBuildVmName 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'OutlookAI-Unindexed is not' $false (Test-IsBuildVmName 'OutlookAI-Unindexed')
    Assert-SelfTestEqual 'nor an Outlook guest''s clone' $false (Test-IsBuildVmName 'OutlookAI-Indexed3')
    Assert-SelfTestEqual 'nor the Exchange VM' $false (Test-IsBuildVmName 'OutlookAI-Exchange')
    Assert-SelfTestEqual 'a clone the pool does not list is not' $false (Test-IsBuildVmName 'OutlookAI-Build9')
    Assert-SelfTestEqual 'nor a name that merely starts the same way' $false (Test-IsBuildVmName 'OutlookAI-Builder')
    Assert-SelfTestEqual 'nor one padded with a space' $false (Test-IsBuildVmName 'OutlookAI-Build ')
    Assert-SelfTestEqual 'nor an empty one' $false (Test-IsBuildVmName '')
    Assert-SelfTestEqual 'a run takes from the whole pool, in its order' ($BuildVmPool -join '|') ((Get-PoolCandidates -Pinned '') -join '|')
    Assert-SelfTestEqual '-VMName pins one member, spelled as the pool spells it' 'OutlookAI-Build2' ((Get-PoolCandidates -Pinned 'outlookai-build2') -join '|')
    $threw = ''
    try { [void](Get-PoolCandidates -Pinned 'OutlookAI-Indexed') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'and refuses any other VM' $true ($threw.Contains('not a build VM'))
    $lockNames = Get-BuildRunnerLockNames 'OutlookAI-Build'
    Assert-SelfTestEqual 'OutlookAI-Build''s lock has no VM in its name: a checkout that knows no pool takes that one, so its runs and these exclude each other' 'runner.lock|runner.owner.json' "$($lockNames.Lock)|$($lockNames.Owner)"
    $lockNames = Get-BuildRunnerLockNames 'OutlookAI-Build2'
    Assert-SelfTestEqual 'a clone has a lock and an owner file of its own' 'runner.OutlookAI-Build2.lock|runner.OutlookAI-Build2.owner.json' "$($lockNames.Lock)|$($lockNames.Owner)"
    Assert-SelfTestEqual 'the gate''s memory budget fits a VM only with the reserve to spare (TestbedLoad.ps1)' 'True|False|False' ('{0}|{1}|{2}' -f (Test-HostHasRoom -NeedBytes 6GB -AvailableBytes 22GB -ReserveBytes 16GB), (Test-HostHasRoom -NeedBytes 6GB -AvailableBytes 21GB -ReserveBytes 16GB), (Test-HostHasRoom -NeedBytes 6GB -AvailableBytes -1 -ReserveBytes 16GB))
    Assert-SelfTestEqual 'the reserve kept for the maintainer is 16 GB' 16 ($TestbedHostReserveBytes / 1GB)
    Assert-SelfTestEqual 'OAI-BUILD as vmadmin in UTC is the guest a run expects' '' (Get-GuestRefusal -Computer 'OAI-BUILD' -User 'vmadmin' -TimeZone 'UTC')
    Assert-SelfTestEqual 'another computer is refused' $true ((Get-GuestRefusal -Computer 'OAI-INDEXED' -User 'vmadmin' -TimeZone 'UTC') -like "*not 'vmadmin' on 'OAI-BUILD'*")
    Assert-SelfTestEqual 'another account is refused' $true ((Get-GuestRefusal -Computer 'OAI-BUILD' -User 'tier' -TimeZone 'UTC') -like "*not 'vmadmin' on 'OAI-BUILD'*")
    Assert-SelfTestEqual 'a guest in W. Europe is refused, naming both zones' $true ((Get-GuestRefusal -Computer 'OAI-BUILD' -User 'vmadmin' -TimeZone 'W. Europe Standard Time') -like "*'W. Europe Standard Time', not 'UTC'*")
    Assert-SelfTestEqual 'and so is GMT Standard Time, which is not UTC: it keeps British summer time' $true ((Get-GuestRefusal -Computer 'OAI-BUILD' -User 'vmadmin' -TimeZone 'GMT Standard Time') -ne '')
    Assert-SelfTestEqual 'and a zone the guest did not report' $true ((Get-GuestRefusal -Computer 'OAI-BUILD' -User 'vmadmin' -TimeZone '') -ne '')

    Write-Host ''
    Write-Host '== run ids =='
    Assert-SelfTestEqual 'a run id is the time and twelve hex of the commit' '20261003-041500-ea40cc831e68' (New-RunId -When (New-Object DateTime(2026, 10, 3, 4, 15, 0)) -Sha 'ea40cc831e68ae3e4f09602309bbc98569394979')
    $threw = $false
    try { [void](New-RunId -When (Get-Date) -Sha 'HEAD') } catch { $threw = $true }
    Assert-SelfTestEqual 'a ref that is not a commit id is refused' $true $threw
    Assert-SelfTestEqual 'a run id New-RunId makes is one the janitor accepts' $true (Test-IsRunId (New-RunId -When (Get-Date) -Sha 'ea40cc831e68ae3e4f09602309bbc98569394979'))
    Assert-SelfTestEqual 'the janitor accepts nothing else' $false (Test-IsRunId '20261003-041500-ea40cc831e68; Remove-Item')
    Assert-SelfTestEqual 'not an upper-case one either' $false (Test-IsRunId '20261003-041500-EA40CC831E68')
    Assert-SelfTestEqual 'it accepts the name New-RunDirectory gives a run whose name was taken' $true (Test-IsRunId '20261003-041500-ea40cc831e68-2')
    Assert-SelfTestEqual 'up to -99, and nothing else after the commit' 'True|False|False' ('{0}|{1}|{2}' -f (Test-IsRunId '20261003-041500-ea40cc831e68-99'), (Test-IsRunId '20261003-041500-ea40cc831e68-100'), (Test-IsRunId '20261003-041500-ea40cc831e68-x'))

    Write-Host ''
    Write-Host '== a run directory is claimed, never shared (New-RunDirectory, shared from ScriptHelpers.ps1) =='
    # Two runs that start in the same second must not share a directory: they would write one log and break each
    # other's build tree.
    $claimScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-rundir-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        $base = '20261003-041500-ea40cc831e68'
        $first = New-RunDirectory -Parent $claimScratch -RunId $base
        Assert-SelfTestEqual 'a free name is the run''s as it is, and the directory is made, the parent with it' "$base|True" ('{0}|{1}' -f $first.RunId, (Test-Path -LiteralPath $first.Path -PathType Container))
        $second = New-RunDirectory -Parent $claimScratch -RunId $base
        $third = New-RunDirectory -Parent $claimScratch -RunId $base
        Assert-SelfTestEqual 'a taken name gets -2, then -3, each a directory of its own' "$base-2|$base-3|True" ('{0}|{1}|{2}' -f $second.RunId, $third.RunId, ((Test-Path -LiteralPath $second.Path) -and (Test-Path -LiteralPath $third.Path) -and $second.Path -ne $first.Path))
        Assert-SelfTestEqual 'and the path it returns is the run directory under the parent' (Join-Path $claimScratch "$base-2") $second.Path
        $again = $null
        try { $again = New-Item -ItemType Directory -Force -Path $first.Path } catch { }
        Assert-SelfTestEqual 'where New-Item -Force hands a second run the first one''s directory without a word' $true ($null -ne $again)
        [System.IO.File]::WriteAllText((Join-Path $claimScratch "$base-4"), 'a file, not a directory')
        Assert-SelfTestEqual 'a name a file holds is taken too' "$base-5" (New-RunDirectory -Parent $claimScratch -RunId $base).RunId
        $threw = ''
        try { [void](New-RunDirectory -Parent $claimScratch -RunId '..\escape') } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'a run id that is no plain name is refused' $true ($threw.Contains('Not a run id'))
        $threw = ''
        try { 1..4 | ForEach-Object { [void](New-RunDirectory -Parent $claimScratch -RunId 'full' -MaxTries 3) } } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'and when every name it may try is taken it refuses, saying so' $true ($threw.Contains('full and -2 to -3 are all taken'))
        $threw = ''
        try { [void](New-RunDirectory -Parent $claimScratch -RunId 'full' -MaxTries 1) } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'with -MaxTries 1 it claims the one name or refuses, trying no other' $true ($threw.Contains('full is already taken'))
        Assert-SelfTestEqual 'no claim directory is left behind' 0 @(Get-ChildItem -LiteralPath $claimScratch -Force -Filter '.claim-*').Count

        # The race as it happens: two creators, each a process of its own, claim one name 25 times at once.
        $raceRoot = Join-Path $claimScratch 'race'
        $go = Join-Path $claimScratch 'go'
        # Each creator gets the function as text: a job is a process of its own, and the function is all it needs.
        $definition = (Get-Command New-RunDirectory -CommandType Function).Definition
        $racer = {
            param($definitionText, $root, $scratchDir, $id, $n)
            Set-Item -Path 'function:New-RunDirectory' -Value ([scriptblock]::Create($definitionText))
            [System.IO.File]::WriteAllText((Join-Path $scratchDir "ready-$n"), 'ready')
            $until = (Get-Date).AddSeconds(60)
            while (-not (Test-Path -LiteralPath (Join-Path $scratchDir 'go')) -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 2 }
            $got = @()
            for ($i = 0; $i -lt 25; $i++) { $got += (New-RunDirectory -Parent $root -RunId $id).RunId }
            $got
        }
        $jobs = @(1, 2 | ForEach-Object { Start-Job -ScriptBlock $racer -ArgumentList $definition, $raceRoot, $claimScratch, $base, $_ })
        $ids = @()
        try {
            # Both creators loaded and waiting, then one word starts them both.
            $until = (Get-Date).AddSeconds(90)
            while (@(Get-ChildItem -LiteralPath $claimScratch -Filter 'ready-*' -ErrorAction SilentlyContinue).Count -lt 2 -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 50 }
            [System.IO.File]::WriteAllText($go, 'go')
            $ids = @($jobs | Wait-Job -Timeout 120 | Receive-Job -ErrorAction SilentlyContinue)
        }
        finally { $jobs | Remove-Job -Force -ErrorAction SilentlyContinue }
        $dirs = @(Get-ChildItem -LiteralPath $raceRoot -Directory -ErrorAction SilentlyContinue)
        Assert-SelfTestEqual 'two creators racing for one name get 50 names between them, no two alike' '50|50' ('{0}|{1}' -f $ids.Count, @($ids | Sort-Object -Unique).Count)
        Assert-SelfTestEqual 'and 50 directories, every one claimed once, with no claim left behind' '50|0' ('{0}|{1}' -f @($dirs | Where-Object { $_.Name -notlike '.claim-*' }).Count, @($dirs | Where-Object { $_.Name -like '.claim-*' }).Count)
    }
    finally { Remove-Item -LiteralPath $claimScratch -Recurse -Force -ErrorAction SilentlyContinue }
    # The run's code only: what follows the -SelfTest dispatch, below this function.
    $mainCode = [System.IO.File]::ReadAllText($PSCommandPath)
    $mainCode = $mainCode.Substring($mainCode.LastIndexOf('if ($SelfTest) { exit (Invoke-SelfTest) }'))
    Assert-SelfTestEqual 'this runner claims its directory with New-RunDirectory, from the run id New-RunId makes' $true ($mainCode.Contains('$made = New-RunDirectory -Parent $ResultsRoot -RunId (New-RunId -When $tStart -Sha $sha)') -and $mainCode.Contains('$runId = $made.RunId'))
    Assert-SelfTestEqual 'before anything is named after the run, and never with New-Item -Force' $true ($mainCode.IndexOf('$runId = $made.RunId') -gt 0 -and $mainCode.IndexOf('$runId = $made.RunId') -lt $mainCode.IndexOf("`$archive = Join-Path `$runDir 'Source.zip'") -and -not $mainCode.Contains('New-Item -ItemType Directory -Force -Path $runDir'))
    $history = @(
        '2026-10-03 04:19:17  start  20261003-041915-ff55a603e9c2  HEAD  C:\x'
        '2026-10-03 04:23:15  end    20261003-041915-ff55a603e9c2  PASS  3 m 59 s'
        '2026-10-03 04:34:54  start  20261003-043453-01058213466b  HEAD  C:\x'
    ) -join "`r`n"
    Assert-SelfTestEqual 'a run with its end line has ended' $true (Test-RunEnded -History $history -RunId '20261003-041915-ff55a603e9c2')
    Assert-SelfTestEqual 'a run with only its start line has not' $false (Test-RunEnded -History $history -RunId '20261003-043453-01058213466b')
    Assert-SelfTestEqual 'a run the log never mentions has not' $false (Test-RunEnded -History $history -RunId '20261003-050000-0123456789ab')
    $owner = [pscustomobject]@{ runId = '20261118-203146-3ca41927bf3c'; pid = 4242; processStartUnix = 1795117906; ref = '3ca4192'; repo = 'C:\x'; vm = 'OutlookAI-Build'; startedLocal = '2026-11-18 20:32:20' }
    Assert-SelfTestEqual 'a queued run names the run that holds the lock' 'run 20261118-203146-3ca41927bf3c (pid 4242, 3ca4192 in C:\x, started 2026-11-18 20:32:20)' (Format-LockHolder -Owner $owner -Alive $true)
    Assert-SelfTestEqual 'but not one whose process has ended - an owner file a host that restarted left behind' 'another run' (Format-LockHolder -Owner $owner -Alive $false)
    Assert-SelfTestEqual 'nor an owner file it could not read' 'another run' (Format-LockHolder -Owner $null -Alive $true)
    $goneLine = Get-GoneRunLine -Owner $owner -Alive $false -History $history -RunId '20261120-093115-3ca41927bf3c' -VmName 'OutlookAI-Build'
    Assert-SelfTestEqual 'the run that takes the lock after a run whose process ended with no end line writes it a gone line' 'gone   20261118-203146-3ca41927bf3c  its process had ended with no end line; run 20261120-093115-3ca41927bf3c found its owner file as it took OutlookAI-Build' $goneLine
    Assert-SelfTestEqual 'which is no end line: a janitor still watching that run does its work' $false (Test-RunEnded -History ($history + "`r`n2026-11-20 09:32:42  " + $goneLine) -RunId '20261118-203146-3ca41927bf3c')
    Assert-SelfTestEqual 'no gone line for a run whose process runs, nor one that wrote its end line' '|' ('{0}|{1}' -f (Get-GoneRunLine -Owner $owner -Alive $true -History $history -RunId 'r' -VmName 'OutlookAI-Build'), (Get-GoneRunLine -Owner ([pscustomobject]@{ runId = '20261003-041915-ff55a603e9c2'; pid = 4242 }) -Alive $false -History $history -RunId 'r' -VmName 'OutlookAI-Build'))
    Assert-SelfTestEqual 'nor for a janitor''s record, nor the run''s own' '|' ('{0}|{1}' -f (Get-GoneRunLine -Owner ([pscustomobject]@{ runId = 'janitor for 20261118-203146-3ca41927bf3c'; pid = 4242 }) -Alive $false -History $history -RunId 'r' -VmName 'OutlookAI-Build'), (Get-GoneRunLine -Owner $owner -Alive $false -History $history -RunId '20261118-203146-3ca41927bf3c' -VmName 'OutlookAI-Build'))
    $detached = $null
    try {
        $made = Start-DetachedProcess ('"{0}" -NoProfile -NonInteractive -Command "Start-Sleep -Seconds 60"' -f (Get-Process -Id $PID).Path)
        Assert-SelfTestEqual 'a program started detached - the janitor - starts' 0 $made.ReturnValue
        $detached = Get-Process -Id $made.ProcessId
        Assert-SelfTestEqual 'below normal priority, which WMI alone would not give it' 6 $detached.BasePriority
    }
    finally { if ($null -ne $detached) { $detached.Kill() } }
    Assert-SelfTestTrue 'and the janitor is started that way' ($mainCode.Contains('$created = Start-DetachedProcess $janitorCommand'))
    $runOwner = '[ordered]@{ runId = $runId; pid = $PID; processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds(); ref = $Ref'
    Assert-SelfTestEqual 'a run''s owner file says when its process started, as a queue ticket does, and so does a janitor''s' $true ($mainCode.Contains($runOwner) -and $mainCode.Contains('[ordered]@{ runId = "janitor for $JanitorRunId"; pid = $PID; processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds();'))
    Assert-SelfTestEqual 'the gone line is written before the run writes its own owner file over the old one' $true ($mainCode.IndexOf('if ($goneLine) { Write-History $goneLine }') -gt 0 -and $mainCode.IndexOf('if ($goneLine) { Write-History $goneLine }') -lt $mainCode.IndexOf($runOwner))
    $leaseDecisions = [regex]::Matches($mainCode, 'Get-LeaseDecision \$lease "\$LeaseReasonPrefix \$runId" \(\[DateTimeOffset\]::UtcNow\.ToUnixTimeSeconds\(\)\) -IsAlive \$\{function:Test-TestbedTicketAlive\}\) -eq ''theirs''').Count
    Assert-SelfTestEqual 'a lease that is not a build run''s holds a member back only while its process lives, on a turn and under the claim alike' 2 $leaseDecisions
    Assert-SelfTestEqual 'a run and the janitor release a lease with the reason it was taken with' $true ($mainCode.Contains('-VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $runId"') -and $mainCode.Contains('-VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $JanitorRunId"'))
    Assert-SelfTestEqual 'the start names the VM it takes, for the processor budget, and its ticket, for the order the budget is given out in' $true ($mainCode.Contains('$start = Enter-TestbedStart -Look $look -Run $runId -VmName $name -Ticket $ticket'))
    Assert-SelfTestEqual 'and the janitor says who holds a lock as a queued run does, in one place' $true ($mainCode.Contains('$who = Get-LockHolder $ownerPath') -and -not $mainCode.Contains('"run $($o.runId) (pid'))

    Write-Host ''
    Write-Host '== the TRX reader =='
    $trxText = @'
<?xml version="1.0" encoding="utf-8"?>
<TestRun id="1" name="x" xmlns="http://microsoft.com/schemas/VisualStudio/TeamTest/2010">
  <Results>
    <UnitTestResult testName="T1.A.Passes" outcome="Passed" />
    <UnitTestResult testName="T1.A.Fails" outcome="Failed"><Output><ErrorInfo><Message>Assert.Equal() Failure
Expected: 1</Message></ErrorInfo></Output></UnitTestResult>
    <UnitTestResult testName="T1.A.Skips" outcome="NotExecuted" />
    <UnitTestResult testName="T1.A.Times" outcome="Timeout" />
  </Results>
  <ResultSummary outcome="Failed"><Counters total="4" executed="3" passed="1" failed="1" notExecuted="1" /></ResultSummary>
</TestRun>
'@
    $trx = ConvertFrom-TrxText $trxText
    Assert-SelfTestEqual 'every result is counted' 4 $trx.Counts['total']
    Assert-SelfTestEqual 'passed' 1 $trx.Counts['passed']
    Assert-SelfTestEqual 'failed' 1 $trx.Counts['failed']
    Assert-SelfTestEqual 'a NotExecuted result is a skip' 1 $trx.Counts['skipped']
    Assert-SelfTestEqual 'any other outcome is counted, not lost' 1 $trx.Counts['other']
    Assert-SelfTestEqual 'a failure carries the first line of its message' 'Assert.Equal() Failure' (@($trx.Failed | Where-Object { $_.name -eq 'T1.A.Fails' })[0].message)
    Assert-SelfTestEqual 'an outcome that is neither pass nor fail is listed with the failures' 'outcome Timeout' (@($trx.Failed | Where-Object { $_.name -eq 'T1.A.Times' })[0].message)
    Assert-SelfTestEqual 'the file''s own counters are kept beside the count' 4 $trx.Declared['total']
    Assert-SelfTestEqual 'the skipped test is named' 'T1.A.Skips' (@($trx.Skipped) -join ',')
    $both = Merge-TrxResults @([pscustomobject]@{ Label = ''; Result = $trx }, [pscustomobject]@{ Label = ''; Result = $trx })
    Assert-SelfTestEqual 'the suite''s two halves are one result: every count summed, every test under its own name' ('{0}|{1}|{2}|T1.A.Skips,T1.A.Skips|{3}' -f (2 * $trx.Counts['total']), (2 * $trx.Counts['passed']), (2 * $trx.Counts['failed']), (2 * @($trx.Failed).Count)) ('{0}|{1}|{2}|{3}|{4}' -f $both.Counts['total'], $both.Counts['passed'], $both.Counts['failed'], (@($both.Skipped) -join ','), @($both.Failed | Where-Object { $_.name -and -not $_.name.StartsWith('[') }).Count)

    Write-Host ''
    Write-Host '== the verdict =='
    $green = ConvertFrom-TrxText ($trxText -replace 'outcome="Failed"', 'outcome="Passed"' -replace 'outcome="Timeout"', 'outcome="Passed"')
    $empty = ConvertFrom-TrxText '<TestRun xmlns="http://microsoft.com/schemas/VisualStudio/TeamTest/2010"><Results /></TestRun>'
    Assert-SelfTestEqual 'a green suite and green self-tests is PASS' 'PASS' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a failed test is FAIL even if the guest said PASS' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $trx -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a filter that selected nothing is FAIL, not PASS' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $empty -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a requested suite with no TRX is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    $half = Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0 -TrxFaults @((Get-SuiteTrxFault 't3\suite-t3.trx' $null 2))
    Assert-SelfTestEqual 'half a suite is FAIL, however green, and says which half is missing' 'FAIL|True' ('{0}|{1}' -f $half.Verdict, $half.Why.Contains('t3\suite-t3.trx did not come back'))
    Assert-SelfTestEqual 'a half that came back with no test in it is as good as missing; a narrowed suite of none has its own words, and one with tests has no fault' 'b.trx holds no test||' ('{0}|{1}|{2}' -f (Get-SuiteTrxFault 'b.trx' $empty 2), (Get-SuiteTrxFault 'suite.trx' $empty 1), (Get-SuiteTrxFault 'suite.trx' $green 2))
    Assert-SelfTestEqual 'a failed self-test is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'FAIL' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 1).Verdict
    Assert-SelfTestEqual 'self-tests only, none selected, is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $null -SuiteRequested $false -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'self-tests only, all green, is PASS' 'PASS' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $null -SuiteRequested $false -SelfTestsRun 3 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a build failure is BUILD' 'BUILD' (Get-HostVerdict -GuestVerdict 'BUILD-FAILED' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a restore failure is BUILD' 'BUILD' (Get-HostVerdict -GuestVerdict 'RESTORE-FAILED' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a hung or crashed suite is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'SUITE-BROKEN' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'packages still missing after staging is INFRA - the revision was not tested' 'INFRA' (Get-HostVerdict -GuestVerdict 'PACKAGES-MISSING' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'no guest verdict at all is INFRA' 'INFRA' (Get-HostVerdict -GuestVerdict '' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a host-side error with no result back is INFRA' 'INFRA' (Get-HostVerdict -GuestVerdict '' -InfraError 'the VM did not resume' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'and names the error' 'the VM did not resume' (Get-HostVerdict -GuestVerdict '' -InfraError 'the VM did not resume' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Why
    $lockedLog = 'Exception calling "Open" with "4" argument(s): "The process cannot access the file ''C:\OutlookAI-Q5\run\results\run.log'' because it is being used by another process."'
    Assert-SelfTestEqual 'a host-side error after the results came back does not hide a failure - FAIL, not INFRA' 'FAIL' (Get-HostVerdict -GuestVerdict 'FAIL' -InfraError $lockedLog -Trx $trx -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'and a run whose results passed is PASS' 'PASS' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError $lockedLog -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'and a build failure is still BUILD' 'BUILD' (Get-HostVerdict -GuestVerdict 'BUILD-FAILED' -InfraError $lockedLog -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'packages that could not be staged are INFRA, naming why' $true ((Get-HostVerdict -GuestVerdict 'PACKAGES-MISSING' -InfraError 'nuget.org did not answer' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Why.Contains('nuget.org did not answer'))
    Assert-SelfTestEqual 'a guest refusal is REFUSED' 'REFUSED' (Get-HostVerdict -GuestVerdict 'REFUSED' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    $unfinished = 'the guest run did not finish within 60 minute(s)'
    Assert-SelfTestEqual 'a run that did not finish, whose TRX came back showing a failure, is FAIL - a test that failed failed' 'FAIL' (Get-HostVerdict -GuestVerdict '' -InfraError $unfinished -Trx $trx -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'and says that the run did not finish, and why' $true ((Get-HostVerdict -GuestVerdict '' -InfraError $unfinished -Trx $trx -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Why.Contains("did not finish: $unfinished"))
    Assert-SelfTestEqual 'but one whose TRX came back green is INFRA - the rest of that run was never seen' 'INFRA' (Get-HostVerdict -GuestVerdict '' -InfraError $unfinished -Trx $green -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'and one whose guest died with no word at all, TRX green, is INFRA too' 'INFRA' (Get-HostVerdict -GuestVerdict '' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'PASS alone exits 0' 'PASS' (@($ExitCodes.Keys | Where-Object { $ExitCodes[$_] -eq 0 }) -join ',')
    Assert-SelfTestEqual 'durations read as minutes and seconds' '4 m 05 s' (Format-Seconds 245)
    Assert-SelfTestEqual 'a duration never reads 60 seconds' '59 s|1 m 59 s' ((Format-Seconds 59.6), (Format-Seconds 119.6) -join '|')
    Assert-SelfTestEqual 'an include list arriving as one comma-joined string is split' @('Testbed/host/a.ps1', 'Testbed/guest/*') (Split-CommaList @('Testbed/host/a.ps1,Testbed/guest/*'))
    Assert-SelfTestEqual 'a real list is kept, spaces and empties dropped' @('x', 'y', 'z') (Split-CommaList @('x', ' y ,', 'z'))
    Assert-SelfTestEqual 'no list stays no list' 0 @(Split-CommaList @()).Count

    Write-Host ''
    Write-Host '== summary.json: every list is a JSON array at every length, of one entry too =='
    $oneFailure = ConvertFrom-TrxText ($trxText -replace 'outcome="Timeout"', 'outcome="Passed"' -replace 'outcome="NotExecuted"', 'outcome="Passed"')
    $twoFailures = ConvertFrom-TrxText ($trxText -replace 'outcome="Timeout"', 'outcome="Failed"')
    function Get-SummaryJson($Trx, [object[]] $SelfTests, [object[]] $BuildErrors) {
        $v = Get-HostVerdict -GuestVerdict 'FAIL' -InfraError '' -Trx $Trx -SuiteRequested ($null -ne $Trx) -SelfTestsRun @($SelfTests).Count -SelfTestsFailed 0
        $s = New-RunSummary -RunId '20261003-091919-d7e58af90183' -Verdict $v -Revision ([ordered]@{ ref = 'HEAD' }) -Filter 'Category!=Live' -Trx $Trx -SelfTests $SelfTests -SelfTestSkips @() -GuestVerdict 'FAIL' -HostError '' -BuildErrors $BuildErrors -PackagesStaged $false -Timings ([ordered]@{ total = 1.0 }) -GuestPhases ([ordered]@{}) -Results 'C:\x' -Vm 'OutlookAI-Build2'
        return ($s | ConvertTo-Json -Depth 6)
    }
    $j = Get-SummaryJson $oneFailure @() @()
    Assert-SelfTestEqual 'it names the pool member the run took' 'OutlookAI-Build2' (($j | ConvertFrom-Json).vm)
    Assert-SelfTestEqual 'one failed test is an array of one, not an object' $true ($j -match '"failed":\s*\[\s*\{')
    Assert-SelfTestEqual 'and reads back as an array' $true ((($j | ConvertFrom-Json).failed) -is [System.Array])
    Assert-SelfTestEqual 'no skipped test is an empty array, not null' $true ($j -match '"skipped":\s*\[\s*\]')
    Assert-SelfTestEqual 'no failed self-test is an empty array' $true ($j -match '"failures":\s*\[\s*\]')
    Assert-SelfTestEqual 'no build error is an empty array' $true ($j -match '"buildErrors":\s*\[\s*\]')
    Assert-SelfTestEqual 'its exit code is its verdict''s' 1 (($j | ConvertFrom-Json).exitCode)
    $j = Get-SummaryJson $twoFailures @([pscustomobject]@{ path = 'Testbed/x.ps1'; passed = $false }) @('a.cs(1,1): error CS1002: ; expected')
    Assert-SelfTestEqual 'two failed tests are an array of two' 2 @(($j | ConvertFrom-Json).failed).Count
    Assert-SelfTestEqual 'one skipped test is an array of one' $true ($j -match '"skipped":\s*\[\s*"T1\.A\.Skips"\s*\]')
    Assert-SelfTestEqual 'one failed self-test is an array of one' $true ($j -match '"failures":\s*\[\s*"Testbed/x\.ps1"\s*\]')
    Assert-SelfTestEqual 'one build error is an array of one' $true ($j -match '"buildErrors":\s*\[\s*"a\.cs')
    $j = Get-SummaryJson $null @() @()
    Assert-SelfTestEqual 'no TRX at all: no suite, and the test lists are still empty arrays' $true (($j -match '"suite":\s*null') -and ($j -match '"failed":\s*\[\s*\]') -and ($j -match '"skipped":\s*\[\s*\]'))

    Write-Host ''
    Write-Host '== the zone pass: the marked tests again in a second zone, in the verdict and both summaries =='
    Assert-SelfTestEqual 'the second zone is not the VM''s own' $true ($ZonePassTimeZone -ne $BuildVmTimeZone)
    $zoneKnown = $true
    try { [void][System.TimeZoneInfo]::FindSystemTimeZoneById($ZonePassTimeZone) } catch { $zoneKnown = $false }
    Assert-SelfTestEqual 'and Windows knows it, so the guest can switch to it' $true $zoneKnown
    function ZoneRecord([string] $State, [string] $Why = '') {
        return [pscustomobject]@{ timeZone = $ZonePassTimeZone; state = $State; why = $Why; filter = 'Category!=Live&TimeZone=Machine'; readBack = $ZonePassTimeZone; restoredTo = $BuildVmTimeZone }
    }
    function ZoneVerdict([string] $GuestVerdict = 'PASS', [object] $Trx = $green, [object] $ZonePass = (ZoneRecord 'passed'), [object] $ZoneTrx = $green, [bool] $Requested = $true, [string] $InfraError = '') {
        return (Get-HostVerdict -GuestVerdict $GuestVerdict -InfraError $InfraError -Trx $Trx -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0 -ZonePassRequested $Requested -ZonePass $ZonePass -ZoneTrx $ZoneTrx)
    }
    $zoneOneFailure = ConvertFrom-TrxText ($trxText -replace 'outcome="Timeout"', 'outcome="Passed"')
    Assert-SelfTestEqual 'a green suite and a green zone pass is PASS' 'PASS' (ZoneVerdict).Verdict
    Assert-SelfTestEqual 'a test that fails only in the zone pass is FAIL' 'FAIL' (ZoneVerdict -GuestVerdict 'FAIL' -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure).Verdict
    Assert-SelfTestEqual 'and the why names the zone it failed in' $true ((ZoneVerdict -GuestVerdict 'FAIL' -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure).Why.Contains("1 test(s) did not pass in $ZonePassTimeZone"))
    Assert-SelfTestEqual 'failures in both passes are both named' '2 test(s) did not pass; 1 test(s) did not pass in W. Europe Standard Time' (ZoneVerdict -GuestVerdict 'FAIL' -Trx $trx -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure).Why
    Assert-SelfTestEqual 'a zone pass that selected no test is no failure - an older revision marks none' 'PASS' (ZoneVerdict -ZonePass (ZoneRecord 'none-selected' 'no test this run selects is marked TimeZone=Machine') -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'nor is one whose TRX file holds no test' 'PASS' (ZoneVerdict -ZoneTrx $empty).Verdict
    Assert-SelfTestEqual 'a zone pass that could not switch the zone is FAIL, saying why' 'FAIL|True' ('{0}|{1}' -f (ZoneVerdict -GuestVerdict 'SUITE-BROKEN' -ZonePass (ZoneRecord 'broken' 'the VM did not reach the zone: Access is denied') -ZoneTrx $null).Verdict, (ZoneVerdict -GuestVerdict 'SUITE-BROKEN' -ZonePass (ZoneRecord 'broken' 'the VM did not reach the zone: Access is denied') -ZoneTrx $null).Why.Contains('did not complete: the VM did not reach the zone'))
    Assert-SelfTestEqual 'and a broken suite with a zone pass that never ran is still the suite''s fault' 'the suite hung, crashed or left no TRX file' (ZoneVerdict -GuestVerdict 'SUITE-BROKEN' -Trx $null -ZonePass (ZoneRecord 'skipped' 'the suite did not run to its end') -ZoneTrx $null).Why
    Assert-SelfTestEqual 'a requested zone pass that left no record is FAIL' 'FAIL' (ZoneVerdict -ZonePass $null -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'one that ran and brought back no TRX file is FAIL' 'FAIL' (ZoneVerdict -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'one that did not run although the suite did is FAIL' 'FAIL' (ZoneVerdict -ZonePass (ZoneRecord 'skipped' 'the suite did not run to its end') -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'a run that asked for none is judged without one' 'PASS' (ZoneVerdict -Requested $false -ZonePass $null -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'a run that did not finish, whose zone TRX came back failing, is FAIL - a test that failed failed' 'FAIL' (ZoneVerdict -GuestVerdict '' -InfraError $unfinished -ZonePass $null -ZoneTrx $zoneOneFailure).Verdict
    $z = New-RunSummary -RunId '20261117-120000-0123456789ab' -Verdict (ZoneVerdict -GuestVerdict 'FAIL' -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure) -Revision ([ordered]@{ ref = 'HEAD' }) -Filter 'Category!=Live' -Trx $green -SelfTests @() -SelfTestSkips @() -GuestVerdict 'FAIL' -HostError '' -BuildErrors @() -PackagesStaged $false -Timings ([ordered]@{ total = 1.0 }) -GuestPhases ([ordered]@{}) -Results 'C:\x' -ZonePassRequested $true -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure
    $j = $z | ConvertTo-Json -Depth 6
    Assert-SelfTestEqual 'summary.json: the zone pass''s one failed test is an array of one' $true ($j -match '"zonePass":\s*\{[\s\S]*"failed":\s*\[\s*\{')
    Assert-SelfTestEqual 'and reads back as one, with its zone, state and counts' "1|$ZonePassTimeZone|failed|4" ('{0}|{1}|{2}|{3}' -f @(($j | ConvertFrom-Json).zonePass.failed).Count, ($j | ConvertFrom-Json).zonePass.timeZone, ($j | ConvertFrom-Json).zonePass.state, ($j | ConvertFrom-Json).zonePass.suite.total)
    Assert-SelfTestEqual 'and its one skipped test an array of one' 1 @(($j | ConvertFrom-Json).zonePass.skipped).Count
    $j = (New-RunSummary -RunId '20261117-120000-0123456789ab' -Verdict (ZoneVerdict) -Revision ([ordered]@{ ref = 'HEAD' }) -Filter '' -Trx $null -SelfTests @() -SelfTestSkips @() -GuestVerdict 'PASS' -HostError '' -BuildErrors @() -PackagesStaged $false -Timings ([ordered]@{ total = 1.0 }) -GuestPhases ([ordered]@{}) -Results 'C:\x') | ConvertTo-Json -Depth 6
    Assert-SelfTestEqual 'a run that asked for no zone pass has none in summary.json' $true ($j -match '"zonePass":\s*null')
    $lines = @(Format-ZonePassLines -Requested $true -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure)
    Assert-SelfTestEqual 'summary.txt: the zone pass''s counts and filter' "zone pass  ${ZonePassTimeZone}: 4 total: 2 passed, 1 failed, 1 skipped - filter Category!=Live&TimeZone=Machine" $lines[0]
    Assert-SelfTestEqual 'and the zones a new process read in it and after it' "           a new process read '$ZonePassTimeZone' in it and '$BuildVmTimeZone' after it" $lines[1]
    Assert-SelfTestEqual 'a pass that selected nothing says so' "zone pass  ${ZonePassTimeZone}: no test this run selects is marked - filter Category!=Live&TimeZone=Machine" (@(Format-ZonePassLines -Requested $true -ZonePass (ZoneRecord 'none-selected') -ZoneTrx $null)[0])
    Assert-SelfTestEqual 'a broken one says why' "zone pass  ${ZonePassTimeZone}: broken - the VM did not reach the zone: x" (@(Format-ZonePassLines -Requested $true -ZonePass (ZoneRecord 'broken' 'the VM did not reach the zone: x') -ZoneTrx $null)[0])
    Assert-SelfTestEqual 'a run without the suite has none' 'zone pass  skipped, with the suite' (@(Format-ZonePassLines -Requested $false -ZonePass $null -ZoneTrx $null)[0])
    $list = New-Object System.Collections.Generic.List[string]
    Add-FailedTests -Lines $list -Title 'FAILED IN THE ZONE PASS' -Failed @($zoneOneFailure.Failed) -TrxFile 'vm\trx\zone.trx'
    Assert-SelfTestEqual 'summary.txt lists the zone pass''s failed tests under their own title' 'FAILED IN THE ZONE PASS|  T1.A.Fails|      Assert.Equal() Failure' (@($list | Where-Object { $_ }) -join '|')
    $list = New-Object System.Collections.Generic.List[string]
    Add-FailedTests -Lines $list -Title 'FAILED TESTS' -Failed @() -TrxFile 'vm\trx\suite.trx'
    Assert-SelfTestEqual 'and adds nothing when none failed' 0 $list.Count

    Write-Host ''
    Write-Host '== the private list of personal data: staged when found, and a run without it says so =='
    $pdRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-buildvm-pd-' + [guid]::NewGuid().ToString('N'))
    try {
        $checkoutDir = Join-Path $pdRoot 'worktree'
        $mainDir = Join-Path $pdRoot 'main'
        New-Item -ItemType Directory -Force -Path (Join-Path $mainDir '.work\personal-data') | Out-Null
        New-Item -ItemType Directory -Force -Path $checkoutDir | Out-Null
        Assert-SelfTestEqual 'neither checkout has one: none' $true ($null -eq (Find-PrivateList $checkoutDir $mainDir))
        [System.IO.File]::WriteAllText((Join-Path $mainDir $PrivateListRelative), '{}')
        Assert-SelfTestEqual 'an agent''s worktree finds the main checkout''s' (Join-Path $mainDir $PrivateListRelative) (Find-PrivateList $checkoutDir $mainDir)
        New-Item -ItemType Directory -Force -Path (Join-Path $checkoutDir '.work\personal-data') | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $checkoutDir $PrivateListRelative), '{}')
        Assert-SelfTestEqual 'and its own first, when it has one' (Join-Path $checkoutDir $PrivateListRelative) (Find-PrivateList $checkoutDir $mainDir)
    }
    finally { if (Test-Path -LiteralPath $pdRoot) { Remove-Item -LiteralPath $pdRoot -Recurse -Force } }
    $none = Get-PersonalDataState $false '' $null @('C:\a\.work\personal-data\identifiers.json')
    Assert-SelfTestEqual 'no list: not checked, in summary.json' 'not checked: no private list' $none.State
    Assert-SelfTestEqual 'and on the summary''s first line' $true ([string]$none.Headline).Contains('NOT checked')
    Assert-SelfTestEqual 'and in its own line, naming where it looked' $true ($none.Line.StartsWith('personal   NOT CHECKED') -and $none.Line.Contains('C:\a\.work'))
    Assert-SelfTestEqual 'staged but not placed: not checked either' 'not checked: staged, not placed' (Get-PersonalDataState $false 'C:\a\x.json' 'absent' @()).State
    $ok = Get-PersonalDataState $false 'C:\a\x.json' 'placed' @()
    Assert-SelfTestEqual 'staged and placed: checked, nothing on the first line' 'checked |' "$($ok.State) |$($ok.Headline)"
    Assert-SelfTestEqual 'self-tests skipped: nothing to say' 'self-tests skipped' (Get-PersonalDataState $true '' $null @()).State
    Assert-SelfTestEqual 'the guest stages it where this stages it' $true ([System.IO.File]::ReadAllText((Join-Path $PSScriptRoot "..\guest\$GuestScriptName")).Contains("'$GuestPrivateListRelative'"))
    $ownText = [System.IO.File]::ReadAllText($PSCommandPath)
    # Each needle is split in two, so that these lines cannot find themselves.
    $retry = $ownText.IndexOf('$code = Invoke-GuestRun' + ' -Attempt 2')
    $restage = if ($retry -gt 0) { $ownText.LastIndexOf('if ($privateList) {' + ' Copy-Item', $retry) } else { -1 }
    Assert-SelfTestEqual 'and stages it again before a second attempt, which expands the source afresh' $true ($retry -gt 0 -and $restage -gt $ownText.LastIndexOf('Add-GuestPackages' + ' $packageFeed', $retry))
    $j = New-RunSummary -RunId 'x' -Verdict ([pscustomobject]@{ Verdict = 'PASS'; Why = '' }) -Revision ([ordered]@{}) -Filter '' -Trx $null -SelfTests @() -SelfTestSkips @() -GuestVerdict 'PASS' -HostError '' -BuildErrors @() -PackagesStaged $false -Timings ([ordered]@{}) -GuestPhases ([ordered]@{}) -Results 'C:\x' -Vm 'OutlookAI-Build' -PersonalData $none.State
    Assert-SelfTestEqual 'summary.json carries the state' 'not checked: no private list' $j.personalData

    Write-Host ''
    Write-Host '== the guest log is read with sharing, and a locked one is Busy, never an error =='
    # Real files, in a scratch directory under %TEMP%, because what is held here is how Windows shares a file.
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-runner-selftest-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Force -Path $scratch | Out-Null
    try {
        $log = Join-Path $scratch 'run.log'
        $done = Join-Path $scratch 'done.txt'
        [System.IO.File]::WriteAllText($log, "first`r`nsecond`r`npartial", (New-Object System.Text.UTF8Encoding($true)))
        $p = & $PollGuestBlock $log 0 $PID $done
        Assert-SelfTestEqual 'whole lines are read, the byte order mark dropped' "first`r`nsecond`r`n" $p.Text
        Assert-SelfTestEqual 'the half-written last line is left for the next poll (3 + 7 + 8 bytes read)' 18 $p.Next
        Assert-SelfTestEqual 'a live script is Alive, not Done, not Busy' 'True|False|False' ('{0}|{1}|{2}' -f $p.Alive, $p.Done, $p.Busy)
        $p = & $PollGuestBlock $log 18 $PID $done
        Assert-SelfTestEqual 'nothing new until that line ends, and the offset stays' '18|' ('{0}|{1}' -f $p.Next, $p.Text)
        # The log held so that nobody else may read it, as Windows PowerShell 5.1's Add-Content does while it appends.
        $holder = [System.IO.File]::Open($log, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        try {
            $threw = ''
            $p = $null
            try { $p = & $PollGuestBlock $log 0 $PID $done } catch { $threw = $_.Exception.Message }
            Assert-SelfTestEqual 'a log nobody else may open does not throw' '' $threw
            Assert-SelfTestEqual 'it reads as Busy, with nothing read and the offset kept' 'True|0|' ('{0}|{1}|{2}' -f $p.Busy, $p.Next, $p.Text)
            Assert-SelfTestEqual 'and the run is not taken for finished' $false $p.Done
        }
        finally { $holder.Dispose() }
        # As the guest's Say appends: through FileShare.ReadWrite.
        $holder = [System.IO.File]::Open($log, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
        try {
            $p = & $PollGuestBlock $log 0 $PID $done
            Assert-SelfTestEqual 'beside the guest''s own writer, which shares, the log reads - not Busy' 'False|18' ('{0}|{1}' -f $p.Busy, $p.Next)
            Assert-SelfTestEqual 'and so does the fallback read' $true (([string](& $ReadGuestLogBlock $log)).Contains('second'))
        }
        finally { $holder.Dispose() }
        [System.IO.File]::WriteAllText($done, '')
        $p = & $PollGuestBlock $log 0 $PID $done
        Assert-SelfTestEqual 'a done.txt not yet written to is not the end: Busy, and read again' 'False|True' ('{0}|{1}' -f $p.Done, $p.Busy)
        [System.IO.File]::WriteAllText($done, '1')
        $p = & $PollGuestBlock $log 0 $PID $done
        Assert-SelfTestEqual 'done.txt ends the wait, and its exit code is read' 'True|1' ('{0}|{1}' -f $p.Done, $p.Code)
        $t0 = Get-Date
        $p = & $PollGuestBlock $log 0 $PID $done 60
        Assert-SelfTestEqual 'a call that may wait 60 s answers at once when the run is done' 'True|1|True' ('{0}|{1}|{2}' -f $p.Done, $p.Code, (((Get-Date) - $t0).TotalSeconds -lt 30))
        $t0 = Get-Date
        $p = & $PollGuestBlock $log 0 ([int]::MaxValue) (Join-Path $scratch 'absent.txt') 60
        Assert-SelfTestEqual 'and when the script has ended without it' 'False|False|True' ('{0}|{1}|{2}' -f $p.Done, $p.Alive, (((Get-Date) - $t0).TotalSeconds -lt 30))
        $t0 = Get-Date
        $p = & $PollGuestBlock $log 0 $PID (Join-Path $scratch 'absent.txt') 1
        Assert-SelfTestEqual 'one that goes on is waited for as long as was said, and its log is read then' 'False|True|True|True' ('{0}|{1}|{2}|{3}' -f $p.Done, $p.Alive, $p.Text.Contains('second'), (((Get-Date) - $t0).TotalSeconds -ge 1))
        $s = & $GuestStateBlock $PID $done
        Assert-SelfTestEqual 'the state block Wait-GuestDone asks: alive, and done' 'True|True' ('{0}|{1}' -f $s.Alive, $s.Done)
        Assert-SelfTestEqual 'and no done.txt is not done' $false (& $GuestStateBlock $PID (Join-Path $scratch 'absent.txt')).Done
        $holder = [System.IO.File]::Open($log, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try { Assert-SelfTestEqual 'the fallback read of a log works beside another reader' $true (([string](& $ReadGuestLogBlock $log)).Contains('second')) }
        finally { $holder.Dispose() }
        Assert-SelfTestEqual 'the fallback read of a log that is not there is null, not an error' $true ($null -eq (& $ReadGuestLogBlock (Join-Path $scratch 'absent.log')))
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue }

    Write-Host ''
    Write-Host '== a run that stops before it has a VM =='
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('build-run-stopped-' + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $scratch)
    try {
        Assert-SelfTestEqual 'says why, and that it is no verdict' 'the lock could not be read (INFRA, exit 3)' (Write-StoppedBeforeVm -RunDir $scratch -RunId 'r1' -Why 'the lock could not be read')
        Assert-SelfTestEqual 'and leaves a summary.txt, as every other run does' '== r1 - INFRA (exit 3) - the lock could not be read ==' ([System.IO.File]::ReadAllText((Join-Path $scratch 'summary.txt')).Trim())
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue }
    $takeAt = $mainCode.IndexOf('try { $lock = Enter-PoolVm')
    $takeText = $mainCode.Substring($takeAt, $mainCode.IndexOf('Set-TestbedRunnerPriority $true', $takeAt) - $takeAt)
    Assert-SelfTestEqual 'both ways out while it takes a VM do' @(2, 2) @([regex]::Matches($takeText, 'Say \(Write-StoppedBeforeVm ').Count, [regex]::Matches($takeText, '(?m)^\s*exit ').Count)
    Assert-SelfTestTrue 'and a lease it had is let go' ($takeText.Contains('if ($leaseTaken) {') -and $takeText.Contains('-VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $runId"'))

    $sessionAt = $mainCode.IndexOf('function Get-VmSession(')
    $sessionText = $mainCode.Substring($sessionAt, $mainCode.IndexOf('function Invoke-GuestRun(') - $sessionAt)
    Assert-SelfTestTrue 'the run''s session on the VM is opened anew once it has broken, in one place, and every call and the fetch ask for it there' ($sessionText.Contains("[string]`$script:session.State -eq 'Opened'") -and $sessionText.Contains('Invoke-Command -Session (Get-VmSession $Minutes)') -and ([regex]::Matches($mainCode, 'Open-TestbedSession -VMName \$BuildVmName')).Count -eq 1 -and $mainCode.IndexOf('[void](Get-VmSession $TestbedConnectMinutes)') -ge 0 -and $mainCode.LastIndexOf('[void](Get-VmSession $TestbedConnectMinutes)') -gt $mainCode.IndexOf('if ($infraError) { Wait-GuestDone -Minutes 5 }') -and $mainCode.Contains('Copy-Item -FromSession (Get-VmSession)') -and -not [regex]::IsMatch($mainCode, '-(From|To)Session \$session'))

    Write-Host ''
    Write-Host '== every Hyper-V call names the build VM, and none stops, removes or checkpoints one =='
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $forbidden = @('Stop-VM', 'Restart-VM', 'Remove-VM', 'Remove-VMSnapshot', 'Remove-VMCheckpoint', 'Checkpoint-VM', 'Suspend-VM', 'Set-VM', 'Set-VMProcessor', 'Set-VMMemory', 'Export-VM', 'Import-VM', 'Rename-VM', 'Stop-Process')
    $vmCommands = @('Get-VM', 'Start-VM', 'Restore-VMSnapshot', 'Get-VMSnapshot', 'Get-VMIntegrationService', 'Open-TestbedSession', 'Save-VM')
    $used = @()
    $loose = @()
    foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $name = $c.GetCommandName()
        if (-not $name) { continue }
        if ($forbidden -contains $name) { $used += "$name (line $($c.Extent.StartLineNumber))" }
        if ($vmCommands -contains $name) {
            $elements = @($c.CommandElements)
            for ($i = 1; $i -lt $elements.Count; $i++) {
                if ($elements[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and @('Name', 'VMName', 'VMId', 'Id') -contains $elements[$i].ParameterName) {
                    $value = ''
                    if ($i + 1 -lt $elements.Count) { $value = $elements[$i + 1].Extent.Text }
                    # The one lookup by another variable: Get-VM -Name $Name inside Find-PoolVm, which
                    # refuses any name that is not a build VM of the pool before Hyper-V is asked.
                    $enclosing = $c.Parent
                    while ($null -ne $enclosing -and $enclosing -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $enclosing = $enclosing.Parent }
                    $inFindPoolVm = ($null -ne $enclosing -and $enclosing.Name -eq 'Find-PoolVm')
                    $ok = ($value -eq '$BuildVmName') -or ($name -eq 'Get-VMSnapshot' -and $elements[$i].ParameterName -eq 'Name' -and $value -eq '$BaseCheckpointName') -or ($name -eq 'Get-VMIntegrationService' -and $elements[$i].ParameterName -eq 'Name') -or ($name -eq 'Get-VM' -and $value -eq '$Name' -and $inFindPoolVm)
                    if (-not $ok) { $loose += "$name -$($elements[$i].ParameterName) $value (line $($c.Extent.StartLineNumber))" }
                }
            }
        }
    }
    Assert-SelfTestEqual 'no command that stops, removes, reconfigures or checkpoints a VM, and no Stop-Process' '' ($used -join '; ')
    Assert-SelfTestEqual 'every -Name / -VMName handed to a VM command is $BuildVmName (or the base checkpoint''s name, or the pool lookup''s)' '' ($loose -join '; ')
    $vmLookups = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-VM' }, $true))
    Assert-SelfTestEqual 'a VM is looked up in exactly one place, Find-PoolVm' 1 $vmLookups.Count
    $findPoolVm = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Find-PoolVm' }, $true))
    Assert-SelfTestEqual 'and it refuses a name that is no build VM before it asks Hyper-V' $true ($findPoolVm.Count -eq 1 -and $findPoolVm[0].Body.Extent.Text.IndexOf('Test-IsBuildVmName') -ge 0 -and $findPoolVm[0].Body.Extent.Text.IndexOf('Test-IsBuildVmName') -lt $findPoolVm[0].Body.Extent.Text.IndexOf('Get-VM '))
    # The run's code only: this self-test asks the narrow queries too, to see them refuse.
    function Get-RunCalls([string] $Command) {
        return @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq $Command }, $true) | Where-Object {
                $up = $_.Parent
                while ($null -ne $up -and -not ($up -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $up.Name -eq 'Invoke-SelfTest')) { $up = $up.Parent }
                $null -eq $up
            })
    }
    $getVms = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-PoolVms' }, $true))
    Assert-SelfTestEqual 'members are found by name in exactly one place, Get-PoolVms, which refuses a name that is no build VM before it asks' $true ((Get-RunCalls 'Get-TestbedVms').Count -eq 1 -and $getVms.Count -eq 1 -and $getVms[0].Body.Extent.Text.IndexOf('Test-IsBuildVmName') -ge 0 -and $getVms[0].Body.Extent.Text.IndexOf('Test-IsBuildVmName') -lt $getVms[0].Body.Extent.Text.IndexOf('Get-TestbedVms'))
    Assert-SelfTestEqual 'and the state and the heartbeat by the held member''s id, one place each' '1|1' ("{0}|{1}" -f (Get-RunCalls 'Get-TestbedVmStateById').Count, (Get-RunCalls 'Wait-TestbedHeartbeat').Count)
    Assert-SelfTestEqual 'Get-VMIntegrationService is asked nothing' 0 (Get-RunCalls 'Get-VMIntegrationService').Count

    Write-Host ''
    Write-Host '== a run that waits asks Hyper-V nothing (TestbedPool.ps1) =='
    $poolTextForAlive = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TestbedPool.ps1'))
    Assert-SelfTestEqual 'a waiting run looks again at most every 30 s; a running one asks its guest every 15 s and a heartbeat every 2 s' '30|15|2' "$TestbedWaitSeconds|$TestbedGuestPollSeconds|$TestbedHeartbeatSeconds"
    $enterPoolVm = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Enter-PoolVm' }, $true))
    $body = ''
    if ($enterPoolVm.Count -eq 1) { $body = $enterPoolVm[0].Body.Extent.Text }
    $at = @{}
    foreach ($mark in @('Get-PoolVms $Candidates', 'Find-PoolVm $Candidates[$i]', '$ticket = Join-TestbedQueue', 'while ($true)', '$ahead = Get-TestbedQueueTurn', 'Get-TestbedLease -VMName $name', '[System.IO.File]::Open($script:lockPath', '[void](Wait-TestbedChange)', 'finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }')) { $at[$mark] = $body.IndexOf($mark) }
    Assert-SelfTestEqual 'which members are on this host, their ids and virtual processors are asked once, before the queue is joined' $true ($at['Get-PoolVms $Candidates'] -ge 0 -and $at['Find-PoolVm $Candidates[$i]'] -gt $at['Get-PoolVms $Candidates'] -and $at['$ticket = Join-TestbedQueue'] -gt $at['Find-PoolVm $Candidates[$i]'] -and $at['while ($true)'] -gt $at['$ticket = Join-TestbedQueue'])
    Assert-SelfTestEqual 'and never in a turn: no Hyper-V call after the turns begin' $true ($body.LastIndexOf('Get-PoolVms') -lt $at['while ($true)'] -and $body.LastIndexOf('Find-PoolVm') -lt $at['while ($true)'] -and $body.IndexOf('Get-VM') -lt 0)
    Assert-SelfTestEqual 'each turn reads its place in the queue, then a member''s lease and the member''s lock - the memory is the gate''s budget, at the start' $true ($at['$ahead = Get-TestbedQueueTurn'] -gt $at['while ($true)'] -and $at['Get-TestbedLease -VMName $name'] -gt $at['$ahead = Get-TestbedQueueTurn'] -and $at['[System.IO.File]::Open($script:lockPath'] -gt $at['Get-TestbedLease -VMName $name'] -and -not $body.Contains('Get-HostAvailableBytes') -and -not $body.Contains('MemoryStartup'))
    $alive = [regex]::Match($poolTextForAlive, '(?s)function Test-TestbedTicketAlive \{.*?\n\}').Value
    Assert-SelfTestEqual 'a run''s liveness is asked of its one process by its id, never by listing processes' $true ($alive.Contains('[System.Diagnostics.Process]::GetProcessById(') -and -not $alive.Contains('Get-Process'))
    Assert-SelfTestEqual 'between turns it sleeps on the testbed''s files, never on a timer of its own, and leaves the queue on every path' $true ($at['[void](Wait-TestbedChange)'] -gt $at['[System.IO.File]::Open($script:lockPath'] -and $body.IndexOf('Start-Sleep') -lt 0 -and $at['finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }'] -gt $at['[void](Wait-TestbedChange)'])
    $memory = Get-HostAvailableBytes
    $poolText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TestbedPool.ps1'))
    $memAt = $poolText.IndexOf('function Get-HostAvailableBytes')
    $memBody = ''
    if ($memAt -ge 0) { $memBody = $poolText.Substring($memAt, [Math]::Min(2500, $poolText.Length - $memAt)) }
    Assert-SelfTestEqual 'the host''s memory is read without WMI, from GlobalMemoryStatusEx, and answers' $true ($memory -gt 0 -and $memBody.Contains('GlobalMemoryStatusEx') -and -not $memBody.Contains('Get-CimInstance'))
    $runText = [System.IO.File]::ReadAllText($PSCommandPath)
    $guestRun = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-GuestRun' }, $true))
    $guestDone = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Wait-GuestDone' }, $true))
    Assert-SelfTestEqual 'a running run asks its guest every 15 s, and so does the wait for a guest that outlives its run' $true ($guestRun.Count -eq 1 -and $guestRun[0].Body.Extent.Text.Contains('-ArgumentList @($logPath, $offset, $guestPid, $donePath, $TestbedGuestPollSeconds) -Block $PollGuestBlock') -and $guestDone.Count -eq 1 -and $guestDone[0].Body.Extent.Text.Contains('Start-Sleep -Seconds $TestbedGuestPollSeconds') -and -not $guestRun[0].Body.Extent.Text.Contains('Start-Sleep -Seconds 3'))
    $waitAt = $poolText.IndexOf('function Wait-TestbedHeartbeat')
    $waitBody = ''
    if ($waitAt -ge 0) { $waitBody = $poolText.Substring($waitAt, [Math]::Min(600, $poolText.Length - $waitAt)) }
    Assert-SelfTestEqual 'the heartbeat is one narrow query every 2 s' $true ($waitBody.Contains('while (-not (Test-TestbedHeartbeat $Id))') -and $waitBody.Contains('Start-Sleep -Seconds $TestbedHeartbeatSeconds'))
    $restoreBase = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Restore-Base' }, $true))
    $restoreText = ''
    if ($restoreBase.Count -eq 1) { $restoreText = $restoreBase[0].Body.Extent.Text }
    Assert-SelfTestEqual 'a running VM is saved before the checkpoint is restored over it' $true ($restoreText.IndexOf("if (`$state -eq 'Running' -or `$state -eq 'Paused')") -ge 0 -and $restoreText.IndexOf('Save-VM -VM $vm') -gt 0 -and $restoreText.IndexOf('Save-VM -VM $vm') -lt $restoreText.IndexOf('Restore-VMSnapshot'))
    $runnerLock = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Enter-RunnerLock' }, $true))
    Assert-SelfTestEqual 'the janitor waits on its run''s process handle, and for a lock on the testbed''s files' $true ($runText.Contains('$ended = $watched.WaitForExit(60000)') -and $runnerLock.Count -eq 1 -and $runnerLock[0].Body.Extent.Text.Contains('[void](Wait-TestbedChange)') -and -not $runnerLock[0].Body.Extent.Text.Contains('Start-Sleep'))
    Assert-SelfTestEqual 'a VM''s state is Hyper-V''s EnabledState in Get-VM''s words: running, off, saved, paused, and the rest on the way' 'Running|Off|Saved|Paused|Saved|Paused|Starting|Saving|EnabledState 1' ((@(2, 3, 6, 9, 32769, 32768, 10, 32773, 1) | ForEach-Object { ConvertFrom-TestbedEnabledState $_ }) -join '|')
    $threw = ''
    try { [void](Get-TestbedVms -Name @("OutlookAI-Build' OR ElementName LIKE '%")) } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'the narrow queries refuse a name that is not plain, before they ask' $true ($threw.Contains('not a plain VM name'))
    $threw = ''
    try { [void](Get-TestbedVmStateById "x' OR Name LIKE '%") } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'and an id that is no GUID' $true ($threw.Contains('not a VM id'))
    Assert-SelfTestEqual 'and ask nothing for no name' 0 @(Get-TestbedVms -Name @()).Count
    # A question that fails is not a "no". Hyper-V is stood in for, without the pause between two tries.
    & {
        $TestbedAskPauseSeconds = 0
        $script:TestbedCimSession = 'a stand-in'
        $id = '11111111-2222-3333-4444-555555555555'
        $hyperV = @{ Asked = 0; Fail = 0; Rows = @(); All = @() }
        function New-CimSession { param($SessionOption) return 'a stand-in' }
        function Get-CimInstance {
            param($CimSession, $Namespace, $Query, $ErrorAction)
            $hyperV.Asked++
            if ($hyperV.Asked -le $hyperV.Fail) { throw 'the RPC server is unavailable' }
            if ($Query -match ' WHERE ') { return $hyperV.Rows }
            return $hyperV.All
        }
        $askFor = {
            param([int] $fail, [object[]] $rows, [object[]] $all, [scriptblock] $question)
            $hyperV.Asked = 0; $hyperV.Fail = $fail; $hyperV.Rows = $rows; $hyperV.All = $all
            $answer = ''
            try { $answer = @(& $question) -join ',' } catch { $answer = "threw $($_.Exception.Message)" }
            return "$answer|$($hyperV.Asked)"
        }
        $vmRow = [pscustomobject]@{ Name = $id; ElementName = 'OutlookAI-Build'; EnabledState = 6 }
        $hostRow = [pscustomobject]@{ Name = 'A-PC'; ElementName = 'A-PC'; EnabledState = 2 }
        $whichVm = { Get-TestbedVms -Name @('OutlookAI-Build') | ForEach-Object { "$($_.Name) $($_.State)" } }
        Assert-SelfTestEqual 'a VM that is there is found with one question' 'OutlookAI-Build Saved|1' (& $askFor 0 @($vmRow) @() $whichVm)
        Assert-SelfTestEqual 'a question that throws once is asked again, and answered' 'OutlookAI-Build Saved|2' (& $askFor 1 @($vmRow) @() $whichVm)
        Assert-SelfTestEqual 'one that throws three times throws what Hyper-V said, and is no answer' 'threw the RPC server is unavailable|3' (& $askFor 9 @($vmRow) @() $whichVm)
        Assert-SelfTestEqual 'a name with no row is there after all when the whole list holds it' 'OutlookAI-Build Saved|2' (& $askFor 0 @() @($hostRow, $vmRow) $whichVm)
        Assert-SelfTestEqual 'there is no such VM only when that list, this PC itself in it, lacks it too' '|2' (& $askFor 0 @() @($hostRow) $whichVm)
        Assert-SelfTestTrue 'and an empty list is no answer, however often it comes' ((& $askFor 0 @() @() $whichVm) -like "threw Hyper-V's answer lacks the row every answer holds*|4")
        $ownRow = [pscustomobject]@{ ElementName = 'OutlookAI-Build'; VirtualSystemType = 'Microsoft:Hyper-V:System:Realized' }
        $checkpointRow = [pscustomobject]@{ ElementName = 'CP-A'; VirtualSystemType = 'Microsoft:Hyper-V:Snapshot:Realized' }
        $whichCheckpoints = { Get-TestbedCheckpointNames $id }
        Assert-SelfTestEqual 'a VM''s checkpoints are named, itself left out' 'CP-A|1' (& $askFor 0 @($ownRow, $checkpointRow) @() $whichCheckpoints)
        Assert-SelfTestEqual 'a VM that has none has none' '|1' (& $askFor 0 @($ownRow) @() $whichCheckpoints)
        Assert-SelfTestTrue 'and an answer without the VM itself is no answer' ((& $askFor 0 @() @() $whichCheckpoints) -like "threw Hyper-V's answer lacks the row every answer holds*|3")
    }
    $script:TestbedCimSession = $null
    $silenced = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and @('Get-VM', 'Get-VMSnapshot') -contains $n.GetCommandName() }, $true) | Where-Object { $_.Extent.Text -match 'SilentlyContinue' })
    Assert-SelfTestEqual 'and this runner silences no question about its VM or its checkpoint' 0 $silenced.Count
    $t = { param($name, $run, [string[]] $wants) [pscustomobject]@{ Name = $name; Run = $run; Candidates = $wants } }
    $pool = @('OutlookAI-Build', 'OutlookAI-Build2', 'OutlookAI-Build3')
    $turn = Select-TestbedQueueTurn -Tickets @((& $t '01-1.json' 'early' $pool), (& $t '02-2.json' 'mine' $pool)) -Mine '02-2.json' -Candidates $pool
    Assert-SelfTestEqual 'a run behind one that wants the whole pool may try no member yet' 'early|early|early' (@($pool | ForEach-Object { $turn[$_] }) -join '|')
    $turn = Select-TestbedQueueTurn -Tickets @((& $t '01-1.json' 'pinned' @('OutlookAI-Build2')), (& $t '02-2.json' 'mine' $pool)) -Mine '02-2.json' -Candidates $pool
    Assert-SelfTestEqual 'behind a run pinned to one member, it may try the others - no member waits on another''s queue' 'OutlookAI-Build2' (@($turn.Keys) -join '|')
    $turn = Select-TestbedQueueTurn -Tickets @((& $t '02-2.json' 'mine' $pool), (& $t '03-3.json' 'later' $pool)) -Mine '02-2.json' -Candidates $pool
    Assert-SelfTestEqual 'a run with nobody before it may try every member, whoever queued after it' 0 $turn.Count
    $turn = Select-TestbedQueueTurn -Tickets @((& $t '01-1.json' 'early' @('outlookai-build3')), (& $t '02-2.json' 'mine' $pool)) -Mine '02-2.json' -Candidates $pool
    Assert-SelfTestEqual 'names are compared as Hyper-V compares them' 'OutlookAI-Build3' (@($turn.Keys) -join '|')
    $turn = Select-TestbedQueueTurn -Tickets @((& $t '02-2.json' 'mine' $pool), (& $t '01-1.json' 'early' $pool)) -Mine '02-2.json' -Candidates $pool
    Assert-SelfTestEqual 'queue order is the tickets'' names, whatever order they are read in' 3 $turn.Count

    Write-Host ''
    Write-Host '== a revision''s packages, ready before the VM is taken (PackageFeedStore.ps1) =='
    $feedFile = { param($path, $text) [pscustomobject]@{ Path = $path; Text = $text } }
    $feedProject = '<Project Sdk="Some.Sdk"><PropertyGroup><TargetFramework>net11.0</TargetFramework><OneVersion>1.0.0</OneVersion></PropertyGroup><ItemGroup><PackageReference Include="One" Version="$(OneVersion)" /></ItemGroup></Project>'
    $feedTargets = '<Project><ItemGroup><Wrapper Include="A" /></ItemGroup></Project>'
    $feedKeyOf = { param($project, $targets, $more, $sdk) Get-PackageFeedKey -Files @(@((& $feedFile 'McpServer/X/X.csproj' $project), (& $feedFile 'Tools/Build/Y.targets' $targets)) + @($more)) -SdkVersion $sdk }
    $feedKey = & $feedKeyOf $feedProject $feedTargets @() '11.0.100'
    Assert-SelfTestEqual 'a key is 64 hex digits' $true ($feedKey -cmatch '^[0-9a-f]{64}$')
    $sameKeys = @(
        (& $feedKeyOf $feedProject $feedTargets @() " 11.0.100`n"),
        (& $feedKeyOf $feedProject $feedTargets.Replace('"A"', '"B"') @() '11.0.100'),
        (& $feedKeyOf $feedProject.Replace('<ItemGroup>', "<!-- why -->`r`n  <ItemGroup>`r`n    <ProjectReference Include=`"..\Z\Z.csproj`" />") $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject.Replace('Include="One" Version="$(OneVersion)"', 'Version="$(OneVersion)" Include="One"') $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject $feedTargets @((& $feedFile 'McpServer/Second/Second.csproj' $feedProject), (& $feedFile 'README.md' 'x'), (& $feedFile 'OutlookAI.csproj' $feedProject.Replace('"One"', '"Two"'))) '11.0.100'))
    Assert-SelfTestEqual 'one set of packages is one key: another wrapper, comment, project reference, attribute order, a second project alike, a document and the add-in change none' $feedKey (@($sameKeys | Sort-Object -Unique) -join '|')
    $otherKeys = @(
        (& $feedKeyOf $feedProject.Replace('"One"', '"Two"') $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject.Replace('1.0.0', '1.0.1') $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject.Replace('net11.0', 'net48') $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject.Replace('Some.Sdk', 'Some.Sdk.Web') $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject.Replace('<ItemGroup>', '<ItemGroup Condition="''$(TargetFramework)'' == ''net48''">') $feedTargets @() '11.0.100'),
        (& $feedKeyOf $feedProject $feedTargets.Replace('Wrapper', 'PackageVersion') @() '11.0.100'),
        (& $feedKeyOf $feedProject $feedTargets @((& $feedFile 'deep/NuGet.Config' '<configuration />')) '11.0.100'),
        (& $feedKeyOf $feedProject 'no XML' @() '11.0.100'),
        (& $feedKeyOf $feedProject $feedTargets @() '11.0.101'))
    Assert-SelfTestEqual 'a changed package, version behind a property, framework, SDK, condition, target file, NuGet file, unreadable file or SDK version is each another' 10 @(@($feedKey) + $otherKeys | Sort-Object -Unique).Count
    Assert-SelfTestEqual 'a file''s lines are told apart by their characters, the same in both shells' 'PackageReference(Include=a-b)[]|PackageReference(Include=ab)[]' (@(Get-PackageDecisions '<Project><ItemGroup><PackageReference Include="ab" /><PackageReference Include="a-b" /></ItemGroup></Project>') -join '|')
    Assert-SelfTestThrows 'a commit with no project gets no key, and no entry that others would share' { Get-PackageFeedKey -Files @(& $feedFile 'Tools/Build/Y.targets' $feedTargets) -SdkVersion '11.0.100' } 'names no project'
    Assert-SelfTestThrows 'nor does an SDK that did not name its version' { & $feedKeyOf $feedProject $feedTargets @() '' } 'did not name its version'
    $feedScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-feedstore-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        New-Item -ItemType Directory -Force -Path (Join-Path $feedScratch 'in') | Out-Null
        foreach ($n in @('one.1.0.0.nupkg', 'two.2.0.0.nupkg', 'three.3.0.0.nupkg')) { [System.IO.File]::WriteAllText((Join-Path $feedScratch "in\$n"), "package $n") }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $feedZip = Join-Path $feedScratch 'made.zip'
        [System.IO.Compression.ZipFile]::CreateFromDirectory((Join-Path $feedScratch 'in'), $feedZip)
        $feedStore = Join-Path $feedScratch 'store'
        $feedCopy = Join-Path $feedScratch 'copy.zip'
        Assert-SelfTestEqual 'a store without the key says so' 'no run has staged them yet' (Copy-StoredPackageFeed -StoreRoot $feedStore -Key $feedKey -To $feedCopy)
        Save-PackageFeed -StoreRoot $feedStore -Key $feedKey -Archive $feedZip -MadeBy 'selftest'
        Assert-SelfTestEqual 'what was stored comes back, byte for byte' '|True' ('{0}|{1}' -f (Copy-StoredPackageFeed -StoreRoot $feedStore -Key $feedKey -To $feedCopy), ((Get-FileSha256 $feedCopy) -ceq (Get-FileSha256 $feedZip)))
        $feedEntry = Get-PackageFeedEntry $feedStore $feedKey
        Assert-SelfTestEqual 'an entry is its two files, and nothing of its making is left' 'feed.json,NuGet.zip|1' ('{0}|{1}' -f (@(Get-ChildItem -LiteralPath $feedEntry.Folder | Sort-Object Name | ForEach-Object { $_.Name }) -join ','), @(Get-ChildItem -LiteralPath $feedStore -Directory).Count)
        $sharedStart = $feedKey.Substring(0, 24) + ('0' * 40)
        Assert-SelfTestEqual 'a key that only begins alike is refused by the record''s whole key' 'the stored record is of another key' (Copy-StoredPackageFeed -StoreRoot $feedStore -Key $sharedStart -To $feedCopy)
        $feedBytes = [System.IO.File]::ReadAllBytes($feedEntry.Archive)
        $feedBytes[40] = $feedBytes[40] -bxor 1
        [System.IO.File]::WriteAllBytes($feedEntry.Archive, $feedBytes)
        Assert-SelfTestEqual 'a stored archive with one bit changed is refused, and no copy of it is left' 'the stored archive is not the file its record names|False' ('{0}|{1}' -f (Copy-StoredPackageFeed -StoreRoot $feedStore -Key $feedKey -To $feedCopy), (Test-Path -LiteralPath $feedCopy))
        Save-PackageFeed -StoreRoot $feedStore -Key $feedKey -Archive $feedZip -MadeBy 'selftest'
        Assert-SelfTestEqual 'a new staging takes its place' '' (Copy-StoredPackageFeed -StoreRoot $feedStore -Key $feedKey -To $feedCopy)
        $feedPart = Join-Path $feedScratch 'part.zip'
        $guestFeed = Join-Path $feedScratch 'guest-feed'
        New-Item -ItemType Directory -Force -Path $guestFeed | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $guestFeed 'two.2.0.0.nupkg'), 'the base checkpoint''s own')
        $feedLacking = @(Get-ArchiveFileNames $feedCopy | Where-Object { @(& $FeedNamesBlock $guestFeed) -notcontains $_ })
        Assert-SelfTestEqual 'an archive of what a machine lacks holds that and no more' '2|one.1.0.0.nupkg,three.3.0.0.nupkg' ('{0}|{1}' -f (New-ArchiveOfFiles -From $feedCopy -Names $feedLacking -To $feedPart), (@(Get-ArchiveFileNames $feedPart | Sort-Object) -join ','))
        Assert-SelfTestEqual 'and the machine''s feed takes it, leaving what it had' "2|3|the base checkpoint's own|package three.3.0.0.nupkg" ('{0}|{1}|{2}|{3}' -f (& $AddPackagesBlock $feedPart $guestFeed), @(& $FeedNamesBlock $guestFeed).Count, [System.IO.File]::ReadAllText((Join-Path $guestFeed 'two.2.0.0.nupkg')), [System.IO.File]::ReadAllText((Join-Path $guestFeed 'three.3.0.0.nupkg')))
    }
    finally { if (Test-Path -LiteralPath $feedScratch) { Remove-Item -LiteralPath $feedScratch -Recurse -Force } }
    $ownForFeed = [System.IO.File]::ReadAllText($PSCommandPath)
    $readyAt = $ownForFeed.LastIndexOf('$packageFeed = Get-PackageFeed -RepoRoot $repo -Sha $sha -StoreRoot $packageStore -OutDir $feedDir -MadeBy $runId -Before' + 'Staging')
    $storeText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'PackageFeedStore.ps1'))
    Assert-SelfTestEqual 'and once a machine found the stored ones wanting, they are staged afresh and take their place, under the key''s lock' '1|True|True' ('{0}|{1}|{2}' -f [regex]::Matches($ownForFeed, '-LockMinutes 1 -Fre[s]h').Count, $storeText.Contains('elseif ($null -ne $lock) { $why = Copy-StoredPackageFeed'), ($storeText.IndexOf('try { Save-PackageFeed -StoreRoot') -gt $storeText.IndexOf('elseif ($null -ne $lock) { $why = Copy-StoredPackageFeed')))
    Assert-SelfTestEqual 'the packages are ready before the run queues for a VM, and a staging waits at the gate first' $true ($readyAt -gt 0 -and $readyAt -lt $ownForFeed.LastIndexOf('try { $lock = Enter-' + 'PoolVm') -and $ownForFeed.IndexOf('Wait-TestbedGate -Run $runId', $readyAt) -gt $readyAt)

    Write-Host ''
    Write-Host '== the queue''s files, on a scratch directory =='
    $queueScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-queue-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedQueueDirectoryOverride = $queueScratch
    try {
        $first = Join-TestbedQueue -Run 'r-first' -What 'self-test, first' -Candidates $pool
        Start-Sleep -Milliseconds 20
        $second = Join-TestbedQueue -Run 'r-second' -What 'self-test, second' -Candidates @('OutlookAI-Build2')
        Assert-SelfTestEqual 'a ticket is named for when it joined, so the names sort in queue order' $true ([string]::CompareOrdinal($first.Name, $second.Name) -lt 0 -and $first.Name.EndsWith("-$PID.json"))
        Assert-SelfTestEqual 'and holds its run and the members it wants, as an array at every length' 'r-second|True' ("{0}|{1}" -f ([System.IO.File]::ReadAllText($second.Path) | ConvertFrom-Json).run, ([System.IO.File]::ReadAllText($second.Path) -match '"candidates":\s*\['))
        $turn = Get-TestbedQueueTurn -Ticket $second -Run 'r-second' -Candidates @('OutlookAI-Build2')
        Assert-SelfTestEqual 'a live ticket before its own holds back the member both want' 'r-first' $turn['OutlookAI-Build2']
        Assert-SelfTestEqual 'the first ticket has nobody before it' 0 (Get-TestbedQueueTurn -Ticket $first -Run 'r-first' -Candidates $pool).Count
        $dead = Join-Path $queueScratch ('{0:D19}-4242.json' -f 1L)
        [System.IO.File]::WriteAllText($dead, (ConvertTo-Json -InputObject ([ordered]@{ pid = $PID; processStartUnix = 1; run = 'r-stopped'; what = 'x'; candidates = @($pool); joinedUnix = 1 })))
        $turn = Get-TestbedQueueTurn -Ticket $first -Run 'r-first' -Candidates $pool
        Assert-SelfTestEqual 'the ticket of a run that has ended holds nothing back, and is deleted' '0|False' ("{0}|{1}" -f $turn.Count, (Test-Path -LiteralPath $dead))
        $ahead = Join-TestbedQueue -Run 'r-clone' -What 'self-test, ahead' -Candidates @('OutlookAI-Build') -Ahead
        Assert-SelfTestEqual 'a ticket that goes ahead sorts before every other' $true ([string]::CompareOrdinal($ahead.Name, $first.Name) -lt 0)
        Assert-SelfTestEqual 'and holds back the member it wants from the first run' 'r-clone' (Get-TestbedQueueTurn -Ticket $first -Run 'r-first' -Candidates $pool)['OutlookAI-Build']
        Exit-TestbedQueue $ahead
        Remove-Item -LiteralPath $first.Path -Force
        [void](Get-TestbedQueueTurn -Ticket $first -Run 'r-first' -Candidates $pool)
        Assert-SelfTestEqual 'a run whose ticket has gone writes it again under its name, and keeps its place' $true (Test-Path -LiteralPath $first.Path)
        Exit-TestbedQueue $first
        Exit-TestbedQueue $second
        Assert-SelfTestEqual 'leaving the queue deletes the ticket' 0 @(Get-ChildItem -LiteralPath $queueScratch -Filter '*.json').Count

        # A ticket that goes between the list and the read: a live run's, which leaves the queue, and an ended
        # run's, which another run deletes.
        $gone = Join-TestbedQueue -Run 'r-gone' -What 'self-test, gone before the read' -Candidates $pool
        $ended = Join-Path $queueScratch ('{0:D19}-4343.json' -f 2L)
        [System.IO.File]::WriteAllText($ended, (ConvertTo-Json -InputObject ([ordered]@{ pid = $PID; processStartUnix = 1; run = 'r-ended'; what = 'x'; candidates = @($pool); joinedUnix = 1 })))
        Start-Sleep -Milliseconds 20
        $kept = Join-TestbedQueue -Run 'r-kept' -What 'self-test, still there' -Candidates $pool
        $listed = @(Get-TestbedStateFiles $queueScratch)
        [System.IO.File]::Delete($gone.Path)
        [System.IO.File]::Delete($ended)
        $threw = ''
        $read = @()
        try { $read = @(Read-TestbedLiveRecords -Paths $listed) } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'a ticket deleted between the list and the read counts as gone, and nothing throws' '3||r-kept' ("{0}|{1}|{2}" -f $listed.Count, $threw, ((@($read | ForEach-Object { [string]$_.Record.run })) -join ','))
        $threw = ''
        $removed = @()
        try { $removed = @((Remove-TestbedStateFile $kept.Path), (Remove-TestbedStateFile $kept.Path), (Remove-TestbedStateFile (Join-Path $queueScratch 'never-there.json'))) } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'and a ticket two runs delete at once is deleted once, the second told it was gone - never a throw' 'True|False|False|' ("{0}|{1}" -f ($removed -join '|'), $threw)
        $pending = Join-Path $queueScratch 'pending-delete.json'
        [System.IO.File]::WriteAllText($pending, '{}')
        $hold = [System.IO.File]::Open($pending, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
        $threw = ''
        $whilePending = $null
        try { [System.IO.File]::Delete($pending); $whilePending = Remove-TestbedStateFile $pending } catch { $threw = $_.Exception.Message } finally { $hold.Dispose() }
        Assert-SelfTestEqual 'nor for one already pending delete, which made Remove-Item say "Access is denied" under Windows PowerShell 5.1' 'False|' ("{0}|{1}" -f $whilePending, $threw)
        # The same race as it happens: other runs join and leave, and their turns delete the tickets of runs that
        # have ended, which this run's turns delete too, while 100 turns read the queue. Remove-Item throws in
        # more than a quarter of such turns. No run deletes the ticket of a run that lives, so the churn leaves
        # this run's own alone.
        $me = Join-TestbedQueue -Run 'r-me' -What 'self-test, under churn' -Candidates $pool
        $churn = Start-Job -ArgumentList $queueScratch -ScriptBlock {
            param($dir)
            $startUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()
            $until = (Get-Date).AddSeconds(60)
            $i = 0
            while ((Get-Date) -lt $until) {
                $i++
                $json = '{"pid": 1, "processStartUnix": 1, "run": "r-churn-ended", "candidates": ["OutlookAI-Build"]}'
                if ($i % 2 -eq 0) { $json = '{"pid": ' + $PID + ', "processStartUnix": ' + $startUnix + ', "run": "r-churn-live", "candidates": ["OutlookAI-Build"]}' }
                try { [System.IO.File]::WriteAllText((Join-Path $dir ('{0:D19}-{1}.json' -f (100 + ($i % 30)), $i)), $json) } catch { }
                foreach ($f in [System.IO.Directory]::GetFiles($dir, '*.json')) {
                    if ([System.IO.Path]::GetFileName($f) -notmatch '^0{16}1\d\d-\d+\.json$') { continue }
                    if ((Get-Random -Maximum 3) -eq 0) { try { [System.IO.File]::Delete($f) } catch { } }
                }
            }
        }
        $threw = 0
        $firstThrow = ''
        $turns = 0
        try {
            $wait = (Get-Date).AddSeconds(30)
            while (@(Get-TestbedStateFiles $queueScratch).Count -lt 5 -and (Get-Date) -lt $wait) { Start-Sleep -Milliseconds 100 }
            for ($n = 0; $n -lt 100; $n++) {
                $turns++
                try { [void](Get-TestbedQueueTurn -Ticket $me -Run 'r-me' -Candidates $pool) }
                catch {
                    $threw++
                    if (-not $firstThrow) { $firstThrow = "$($_.Exception.GetType().FullName): $($_.Exception.Message) at: $($_.InvocationInfo.Line.Trim())" }
                }
            }
        }
        finally { $churn | Stop-Job -PassThru | Remove-Job -Force }
        Assert-SelfTestEqual 'and a queue whose tickets come and go while 100 turns read it throws in none' '100|0|' ("{0}|{1}|{2}" -f $turns, $threw, $firstThrow)
        Assert-SelfTestEqual 'and the run''s own ticket is still there, for the runs after it' $true ([System.IO.File]::Exists($me.Path))
        # A turn whose own ticket cannot be written now goes on without it. A folder of its name, which no file can
        # be written over, stands in for a ticket that is still pending delete.
        $blocked = Join-TestbedQueue -Run 'r-blocked' -What 'self-test, its own ticket not writable' -Candidates $pool
        [System.IO.File]::Delete($blocked.Path)
        [void][System.IO.Directory]::CreateDirectory($blocked.Path)
        $threw = ''
        try { [void](Get-TestbedQueueTurn -Ticket $blocked -Run 'r-blocked' -Candidates $pool) } catch { $threw = "$($_.Exception.GetType().FullName): $($_.Exception.Message)" }
        [System.IO.Directory]::Delete($blocked.Path)
        Assert-SelfTestEqual 'a turn whose own ticket cannot be written again now does not throw: the next turn writes it' '' $threw
        Exit-TestbedQueue $me
        $pool2 = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TestbedPool.ps1'))
        $load2 = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'TestbedLoad.ps1'))
        $shared = @()
        foreach ($pair in @(@($pool2, 'Exit-TestbedQueue'), @($pool2, 'Read-TestbedLiveRecords'), @($pool2, 'Get-TestbedQueueBefore'), @($pool2, 'Get-TestbedQueueTurn'), @($load2, 'Set-TestbedPauseOff'), @($load2, 'Remove-TestbedWaiting'), @($load2, 'Get-TestbedWaiting'))) {
            $fn = @([System.Management.Automation.Language.Parser]::ParseInput($pair[0], [ref] $null, [ref] $null).FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $pair[1] }, $true))
            $body = ''
            if ($fn.Count -eq 1) { $body = $fn[0].Body.Extent.Text }
            $shared += ("{0}:{1}" -f $pair[1], ($body.Length -gt 0 -and -not $body.Contains('Remove-Item') -and -not $body.Contains('Get-ChildItem')))
        }
        Assert-SelfTestEqual 'the shared files are listed and deleted only through the helpers: no Remove-Item, no Get-ChildItem' 'Exit-TestbedQueue:True|Read-TestbedLiveRecords:True|Get-TestbedQueueBefore:True|Get-TestbedQueueTurn:True|Set-TestbedPauseOff:True|Remove-TestbedWaiting:True|Get-TestbedWaiting:True' ($shared -join '|')
    }
    finally {
        $script:TestbedQueueDirectoryOverride = ''
        Remove-Item -LiteralPath $queueScratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    $t0 = Get-Date
    $changed = Wait-TestbedChange -Seconds 1
    Assert-SelfTestEqual 'with nothing changing, the wait ends when its time is up' 'False|True' ("{0}|{1}" -f $changed, (((Get-Date) - $t0).TotalSeconds -lt 5))
    $poke = Join-Path (Split-Path -Parent (Get-BuildRunnerDirectory)) ('selftest-poke-' + [guid]::NewGuid().ToString('N') + '.json')
    $job = Start-Job -ArgumentList $poke -ScriptBlock { param($p) Start-Sleep -Seconds 2; [System.IO.File]::WriteAllText($p, '{}') }
    try {
        $t0 = Get-Date
        $changed = Wait-TestbedChange -Seconds 60
        Assert-SelfTestEqual 'a file of the testbed''s state written meanwhile ends it at once, not at its time limit' 'True|True' ("{0}|{1}" -f $changed, (((Get-Date) - $t0).TotalSeconds -lt 45))
    }
    finally {
        Wait-Job $job -Timeout 60 | Out-Null
        Remove-Job $job -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $poke -Force -ErrorAction SilentlyContinue
    }

    Write-Host ''
    Write-Host '== the gate (TestbedLoad.ps1): looked at before any member is touched, the start decided under its claim =='
    $enterPoolVm = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Enter-PoolVm' }, $true))
    $body = ''
    if ($enterPoolVm.Count -eq 1) { $body = $enterPoolVm[0].Body.Extent.Text }
    $at = @{}
    foreach ($mark in @('$look = Test-TestbedGate', 'if (-not $look.Go) { $gated = $true', '[System.IO.File]::Open($script:lockPath', '$start = Enter-TestbedStart -Look $look -Run $runId', 'if (-not $start.Go) { $held.Dispose()', '$claim = Enter-TestbedLeaseClaim -VMName $name', "'Set-TestbedLease.ps1') -VMName `$name", 'Register-TestbedStart -Start $start', 'finally { Exit-TestbedStart $start }', 'finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }', '$ahead = Get-TestbedQueueTurn')) { $at[$mark] = $body.IndexOf($mark) }
    Assert-SelfTestEqual 'every turn looks at the switch and the load before it opens any member''s lock' $true ($at['$look = Test-TestbedGate'] -ge 0 -and $at['$look = Test-TestbedGate'] -lt $at['[System.IO.File]::Open($script:lockPath'])
    Assert-SelfTestEqual 'and a turn the gate holds back opens none' $true ($at['if (-not $look.Go) { $gated = $true'] -gt $at['$look = Test-TestbedGate'] -and $at['if (-not $look.Go) { $gated = $true'] -lt $at['[System.IO.File]::Open($script:lockPath'])
    Assert-SelfTestEqual 'the start is decided after the lock is had and before the lease is taken' $true ($at['$start = Enter-TestbedStart -Look $look -Run $runId'] -gt $at['[System.IO.File]::Open($script:lockPath'] -and $at['$start = Enter-TestbedStart -Look $look -Run $runId'] -lt $at['$claim = Enter-TestbedLeaseClaim -VMName $name'])
    Assert-SelfTestEqual 'a run told to wait lets the lock go' $true ($at['if (-not $start.Go) { $held.Dispose()'] -gt $at['$start = Enter-TestbedStart -Look $look -Run $runId'])
    Assert-SelfTestEqual 'its start is written once the lease is its, and the claim let go on every path' $true ($at['Register-TestbedStart -Start $start'] -gt $at["'Set-TestbedLease.ps1') -VMName `$name"] -and $at['finally { Exit-TestbedStart $start }'] -gt $at['Register-TestbedStart -Start $start'])
    Assert-SelfTestEqual 'and a run that waited is no longer listed as waiting once it stops' $true ($at['finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }'] -gt $at['finally { Exit-TestbedStart $start }'])
    Assert-SelfTestEqual 'the gate comes before the turn''s place in the queue, so a turn it holds back keeps the ticket and touches nothing else' $true ($at['$look = Test-TestbedGate'] -ge 0 -and $at['$look = Test-TestbedGate'] -lt $at['$ahead = Get-TestbedQueueTurn'] -and $at['$ahead = Get-TestbedQueueTurn'] -lt $at['[System.IO.File]::Open($script:lockPath'])
    $raised = [regex]::Matches([System.IO.File]::ReadAllText($PSCommandPath), '(?m)^\s*(?:finally \{ )?(try \{ \$lock = Enter-PoolVm|Set-TestbedRunnerPriority \$(?:true|false)|try \{ \$packageFeed = Get-PackageFeed|\$lock\.Dispose\(\))')
    Assert-SelfTestEqual 'the runner is at normal priority from the machine it takes to the one it lets go, but for a staging meanwhile' 'try { $lock = Enter-PoolVm|Set-TestbedRunnerPriority $true|Set-TestbedRunnerPriority $false|try { $packageFeed = Get-PackageFeed|Set-TestbedRunnerPriority $true|$lock.Dispose()|Set-TestbedRunnerPriority $false' (@($raised | ForEach-Object { $_.Groups[1].Value }) -join '|')
    Assert-SelfTestEqual 'the gate''s time is apart from the queue''s in summary.txt''s time line' $true ([System.IO.File]::ReadAllText($PSCommandPath).Contains("foreach (`$k in @('gate', 'queue', "))

    Write-Host ''
    Write-Host '== this file, the guest script and testbed.json agree =='
    $repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    $testbedPath = Join-Path $repoRoot 'Testbed\testbed.json'
    $guestPath = Join-Path $repoRoot (Join-Path 'Testbed\guest' $GuestScriptName)
    $buildVm = $null
    $testbedJson = $null
    if (Test-Path -LiteralPath $testbedPath) { $testbedJson = [System.IO.File]::ReadAllText($testbedPath) | ConvertFrom-Json; $buildVm = $testbedJson.buildVm }
    Assert-SelfTestEqual 'testbed.json has a buildVm block' $true ($null -ne $buildVm)
    if ($null -ne $buildVm) {
        Assert-SelfTestEqual 'testbed.json names the same VM as the pool''s source' $BuildVmPool[0] $buildVm.vmName
        Assert-SelfTestEqual 'and the same computer name' $BuildVmComputerName $buildVm.computerName
        Assert-SelfTestEqual 'and the same base checkpoint' $BaseCheckpointName $buildVm.runnerBaseCheckpoint
        Assert-SelfTestEqual 'and the base checkpoint is one of its checkpoints' $true (@($buildVm.checkpoints) -contains $BaseCheckpointName)
        Assert-SelfTestEqual 'and the same time zone' $BuildVmTimeZone $buildVm.timeZone
        Assert-SelfTestEqual 'and the same run directory' $GuestRunRoot $buildVm.guest.runRoot
        Assert-SelfTestEqual 'and the same offline feed' $GuestFeedRoot $buildVm.guest.offlineFeed
    }
    # TestbedPool.ps1 lists the pools, testbed.json's vmPools has each clone. They must agree, and each clone must rest
    # on the checkpoint its source's runner restores: copied from the source at it, or made on the clone by the
    # source's own steps, each recorded in madeOnTheClone with the checkpoint it was made from, and each one the
    # source has too.
    $vmPools = $null
    if ($null -ne $testbedJson) { $vmPools = $testbedJson.vmPools }
    Assert-SelfTestEqual 'testbed.json has a vmPools block' $true ($null -ne $vmPools)
    if ($null -ne $vmPools) {
        foreach ($pool in $TestbedPools.Keys) {
            $record = $vmPools.$pool
            $clones = @()
            $recorded = @()
            if ($null -ne $record) { $clones = @(@($record.clones) | Where-Object { $null -ne $_ }); $recorded = @([string]$record.source) + @($clones | ForEach-Object { [string]$_.vmName }) }
            Assert-SelfTestEqual "the $pool pool is the one testbed.json records, its source first" (@($TestbedPools[$pool]) -join '|') ($recorded -join '|')
            $from = ''
            if ($pool -eq 'build' -and $null -ne $buildVm) { $from = [string]$buildVm.runnerBaseCheckpoint }
            elseif ($null -ne $testbedJson.frozenClocks -and $null -ne $record) { $from = [string]$testbedJson.frozenClocks.([string]$record.source).checkpoint }
            foreach ($clone in $clones) {
                $steps = @(@($clone.madeOnTheClone) | Where-Object { $null -ne $_ })
                $reached = [string]$clone.fromCheckpoint
                for ($k = 0; $k -lt $steps.Count -and $reached -ne $from; $k++) {
                    $next = @($steps | Where-Object { [string]$_.from -eq $reached })
                    if ($next.Count -ne 1) { break }
                    $reached = [string]$next[0].checkpoint
                }
                Assert-SelfTestEqual "$($clone.vmName) rests on the checkpoint its source's runner restores ($from), copied from the source at it or made on the clone from its copy" "$from|$from" "$reached|$($clone.checkpoint)"
                $sourceHas = @()
                if ($pool -eq 'build' -and $null -ne $buildVm) { $sourceHas = @($buildVm.checkpoints) }
                foreach ($m in $steps) {
                    Assert-SelfTestEqual "and $($m.checkpoint), made on $($clone.vmName), is a checkpoint its source has too" $true ($sourceHas -contains [string]$m.checkpoint)
                }
            }
        }
    }
    $guestText = ''
    if (Test-Path -LiteralPath $guestPath) { $guestText = [System.IO.File]::ReadAllText($guestPath) }
    Assert-SelfTestEqual 'the guest script exists beside this one' $true ($guestText.Length -gt 0)
    Assert-SelfTestEqual 'its run directory is this one' $true ($guestText.Contains("[string]   `$RunRoot = '$GuestRunRoot'"))
    Assert-SelfTestEqual 'its offline feed is this one' $true ($guestText.Contains("[string]   `$OfflineFeed = '$GuestFeedRoot'"))
    Assert-SelfTestEqual 'its guard names this computer' $true ($guestText.Contains("[string]   `$ExpectedComputerName = '$BuildVmComputerName'"))
    Assert-SelfTestEqual 'and this account' $true ($guestText.Contains("[string[]] `$ExpectedUser = @('$BuildVmUser')"))
    $guestAst = [System.Management.Automation.Language.Parser]::ParseInput($guestText, [ref] $null, [ref] $null)
    $halvesText = @($guestAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-SuiteHalves' }, $true) | ForEach-Object { $_.Extent.Text }) -join ''
    $written = @([regex]::Matches($halvesText, "Trx = '([^']+)'") | ForEach-Object { $_.Groups[1].Value })
    Assert-SelfTestEqual 'it writes the TRX files this file reads: one for a narrowed suite, then the whole suite''s two' (@(@(Get-SuiteTrxFiles 'FullyQualifiedName~X') + @(Get-SuiteTrxFiles '')) -join '|') ($written -join '|')
    Assert-SelfTestEqual 'it reads the zone pass''s zone from the request this file writes' $true ($guestText.Contains('zonePassTimeZone') -and $guestText.Contains('Set-TimeZone -Id $zone'))

    Write-Host ''
    Write-Host 'NOT COVERED HERE, because it needs Hyper-V and the VM: the lock, the lease, the restore, the resume,'
    Write-Host 'PowerShell Direct, the copy, the detached guest run, the package staging and the fetch. A real run covers them.'
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# Shared by a run and its janitor: the lock, the history and the VM.
# =============================================================================================
. (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
$lockDir = Get-BuildRunnerDirectory
$lockPath = ''
$ownerPath = ''
$historyPath = Join-Path $lockDir 'runs.log'
$vm = $null
$checkpoint = $null

# The pool member this run or janitor holds from here on: its name, and its lock and owner file.
function Use-PoolVm([string] $Name) {
    $script:BuildVmName = $Name
    $names = Get-BuildRunnerLockNames $Name
    $script:lockPath = Join-Path $lockDir $names.Lock
    $script:ownerPath = Join-Path $lockDir $names.Owner
}

# Who holds a member's lock, from its owner file. A queued run and the janitor say it while they wait.
function Read-LockOwner([string] $OwnerFile) {
    try { return ([System.IO.File]::ReadAllText($OwnerFile) | ConvertFrom-Json) } catch { return $null }
}
function Get-LockHolder([string] $OwnerFile) {
    $o = Read-LockOwner $OwnerFile
    return (Format-LockHolder -Owner $o -Alive ($null -ne $o -and (Test-TestbedTicketAlive $o)))
}

# Takes a build VM that is free, or waits for one. Which members are on this PC, their ids and their processors
# are asked once, before the wait. Then the run joins the queue, and each turn:
#   1. looks at the gate (TestbedLoad.ps1): the pause switch and the load. While it is closed the turn touches no
#      member; the run keeps its ticket, and so its place;
#   2. tries, in pool order, the members that no earlier run in the queue wants. One that is leased by hand, or
#      whose lock a run holds, is passed over. That reads files and asks Hyper-V nothing;
#   3. with a lock had, decides the start under the gate's claim (Enter-TestbedStart): the switch again, the VMs
#      other runs just took, this PC's processors and memory. A run told to wait lets the lock go;
#   4. reads the lease again and takes it in one step (Enter-TestbedLeaseClaim), so that a lease somebody took by
#      hand in between still holds.
# Between turns it sleeps until a lock's owner file, a lease, a ticket or the switch changes, or 30 s pass. Once a
# minute it says what holds each member back. Returns the lock; $null when the time ran out, with the reasons in
# $script:queueWhy; throws when no candidate is on this PC. $script:gateLook is the look the run went on,
# $script:gateStart its start, $script:gateSeconds what the gate cost.
function Enter-PoolVm([string[]] $Candidates, [int] $TimeoutMinutes) {
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $lastSaid = [DateTime]::MinValue
    $queued = $false
    $since = $null
    # Asked once, before the wait: which members are on this PC and their ids, in one query, and then each one's
    # processors, which the gate counts for the runs after this one. It counts 4 where Hyper-V does not say.
    $ids = @{}
    foreach ($row in @(Get-PoolVms $Candidates)) { if (-not $ids.ContainsKey($row.Name)) { $ids[$row.Name] = $row.Id } }
    $here = @($Candidates | Where-Object { $ids.ContainsKey($_) })
    if ($here.Count -eq 0) { throw "no build VM of the pool is on this host ($($Candidates -join ', ')); Testbed/README.md section 1c builds OutlookAI-Build." }
    $processors = @{}
    for ($i = 0; $i -lt $Candidates.Count; $i++) {
        if ($here -notcontains $Candidates[$i]) { continue }
        $found = @()
        try { $found = @(Find-PoolVm $Candidates[$i]) } catch { Say "queue: how many processors $($Candidates[$i]) has is not known: $($_.Exception.Message)" }
        if ($found.Count -ne 1) { continue }
        $processors[$Candidates[$i]] = [int]$found[0].ProcessorCount
    }
    $ticket = Join-TestbedQueue -Run $runId -What "Invoke-TestsOnBuildVm run $runId, $Ref in $repo" -Candidates $here
    try {
        while ($true) {
            $why = New-Object System.Collections.Generic.List[string]
            $gated = $false
            $t0 = Get-Date
            if ($null -eq $script:gateLook) { Say "gate: the pause switch, then the host's load over the last $TestbedLoadWindowSeconds s (Testbed/host/TestbedLoad.ps1)" }
            $look = Test-TestbedGate
            $script:gateLook = $look
            $script:gateSeconds += ((Get-Date) - $t0).TotalSeconds
            if ($look.Note -and -not $script:gateNoted) { Say "gate: $($look.Note)"; $script:gateNoted = $true }
            if (-not $look.Go) { $gated = $true; $why.Add($look.Why) }
            else {
                $ahead = Get-TestbedQueueTurn -Ticket $ticket -Run $runId -Candidates $here
                for ($i = 0; $i -lt $Candidates.Count; $i++) {
                    $name = $Candidates[$i]
                    if ($here -notcontains $name) { $why.Add("$name is not on this host"); continue }
                    if ($ahead.ContainsKey($name)) { $why.Add("$name is wanted first by run $($ahead[$name]), queued before this one"); continue }
                    $lease = Get-TestbedLease -VMName $name
                    if ($null -ne $lease -and -not ([string]$lease.reason).StartsWith($LeaseReasonPrefix) -and (Get-LeaseDecision $lease "$LeaseReasonPrefix $runId" ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'theirs') { $why.Add("$name is leased by hand until $($lease.expiresUtc) - '$($lease.reason)'"); continue }
                    Use-PoolVm $name
                    $held = $null
                    try { $held = [System.IO.File]::Open($script:lockPath, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None) }
                    catch [System.IO.IOException] { $why.Add("$name is busy with $(Get-LockHolder $script:ownerPath)"); continue }
                    $script:BuildVmId = $ids[$name]
                    # The start itself, under the gate's claim, this member's lock held for that moment only.
                    $start = Enter-TestbedStart -Look $look -Run $runId -VmName $name -Ticket $ticket
                    if (-not $start.Go) { $held.Dispose(); $gated = $true; $why.Clear(); $why.Add($start.Why); break }
                    $byHand = $null
                    try {
                        $claim = Enter-TestbedLeaseClaim -VMName $name
                        try {
                            $lease = Get-TestbedLease -VMName $name
                            if ($null -ne $lease -and -not ([string]$lease.reason).StartsWith($LeaseReasonPrefix) -and (Get-LeaseDecision $lease "$LeaseReasonPrefix $runId" ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'theirs') { $byHand = $lease }
                            else {
                                $leaseOutput = & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $name -Minutes ([Math]::Min(480, $RunTimeoutMinutes + 20)) -Reason "$LeaseReasonPrefix $runId"
                                $script:leaseTaken = $true
                                Write-Verbose ([string]$leaseOutput)
                                Register-TestbedStart -Start $start -Run $runId -VmName $name -VmProcessors ([int]$processors[$name])
                                $script:gateStart = $start
                            }
                        }
                        finally { $claim.Dispose() }
                    }
                    finally { Exit-TestbedStart $start }
                    if ($null -ne $byHand) {
                        $held.Dispose()
                        $why.Add("$name is leased by hand until $($byHand.expiresUtc) - '$($byHand.reason)'")
                        continue
                    }
                    return $held
                }
            }
            $script:queueWhy = $why -join '; '
            if ($null -eq $since) { $since = Get-Date }
            if ((Get-Date) -ge $deadline) { return $null }
            if (((Get-Date) - $lastSaid).TotalSeconds -ge 60) {
                if (-not $queued) { Say "queued: $($script:queueWhy)" } else { Say (Format-TestbedWaitLine -Since $since -Why $script:queueWhy -First $false) }
                Set-TestbedWaiting -What "Invoke-TestsOnBuildVm run $runId, $Ref in $repo" -Why $script:queueWhy -Since $since
                $queued = $true
                $lastSaid = Get-Date
            }
            $t0 = Get-Date
            [void](Wait-TestbedChange)
            if ($gated) { $script:gateSeconds += ((Get-Date) - $t0).TotalSeconds }
        }
    }
    finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }
}

# The janitor's wait for its VM's lock: it sleeps until a lock's owner file changes, or 30 s pass.
function Enter-RunnerLock([int] $TimeoutMinutes) {
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $lastSaid = [DateTime]::MinValue
    $queued = $false
    while ($true) {
        try {
            return [System.IO.File]::Open($lockPath, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        }
        catch [System.IO.IOException] {
            if ((Get-Date) -ge $deadline) { return $null }
            if (((Get-Date) - $lastSaid).TotalSeconds -ge 60) {
                $who = Get-LockHolder $ownerPath
                if (-not $queued) { Say "queued: the build VM is busy with $who" } else { Say "  still waiting for $who" }
                $queued = $true
                $lastSaid = Get-Date
            }
            [void](Wait-TestbedChange)
        }
    }
}

# One line of runs.log, to which every run and janitor of the pool appends. Written with sharing and tried again:
# Windows PowerShell 5.1's Add-Content shuts every other writer out, so with several runs ending at once an end line
# would be lost, and a janitor takes a run without one for a run that was stopped.
function Write-History([string] $Line) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes(("{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $Line) + [Environment]::NewLine)
    for ($attempt = 1; $attempt -le 20; $attempt++) {
        try {
            $fs = [System.IO.File]::Open($historyPath, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
            try { $fs.Write($bytes, 0, $bytes.Length) } finally { $fs.Dispose() }
            return
        }
        catch { Start-Sleep -Milliseconds (50 * $attempt) }
    }
}

# The one place a VM is looked up: a member of the build pool, by name, refused before Hyper-V is asked when it is
# none, and checked again on what Hyper-V returns. Throws when Hyper-V does not answer, or has none of that name.
function Find-PoolVm([string] $Name) {
    if (-not (Test-IsBuildVmName $Name)) { throw "'$Name' is not a build VM of the pool ($($BuildVmPool -join ', ')). Refusing to look it up." }
    return @(Invoke-TestbedQuestion { Get-VM -Name $Name -ErrorAction Stop } | Where-Object { Test-IsBuildVmName $_.Name })
}

function Get-BuildVm {
    $found = @(Find-PoolVm $BuildVmName)
    if ($found.Count -ne 1) { throw "expected one VM named '$BuildVmName' on this host and found $($found.Count). Testbed/README.md section 1c builds OutlookAI-Build; New-TestbedClone.ps1 makes its clones." }
    return $found[0]
}

# The members by name, in one query for all: name, id and state. A name that is no build VM is refused before Hyper-V
# is asked.
function Get-PoolVms([string[]] $Names) {
    foreach ($n in @($Names)) { if (-not (Test-IsBuildVmName $n)) { throw "'$n' is not a build VM of the pool ($($BuildVmPool -join ', ')). Refusing to ask about it." } }
    return @(Get-TestbedVms -Name $Names | Where-Object { Test-IsBuildVmName $_.Name })
}

# The Hyper-V id of the member this run or janitor holds, asked once and through the pool's allowlist.
function Get-BuildVmId {
    if ($script:BuildVmId) { return $script:BuildVmId }
    $rows = @(Get-PoolVms @($BuildVmName))
    if ($rows.Count -ne 1) { throw "expected one VM named '$BuildVmName' on this host and found $($rows.Count). Testbed/README.md section 1c builds OutlookAI-Build; New-TestbedClone.ps1 makes its clones." }
    $script:BuildVmId = [string]$rows[0].Id
    return $script:BuildVmId
}

# The state of the member this run or janitor holds, by its id.
function Get-BuildVmState {
    $state = Get-TestbedVmStateById (Get-BuildVmId)
    if (-not $state) { throw "Hyper-V no longer has '$BuildVmName' (id $(Get-BuildVmId)) on this host." }
    return [string]$state
}

function Get-BaseCheckpoint {
    $found = @(Invoke-TestbedQuestion { Get-VMSnapshot -VM $vm -ErrorAction Stop } | Where-Object { $_.Name -eq $BaseCheckpointName })
    if ($found.Count -ne 1) { throw "'$BuildVmName' has $($found.Count) checkpoint(s) named '$BaseCheckpointName', not one. Testbed/README.md section 1c takes it." }
    return $found[0]
}

# The VM's state once it is at rest. Read afresh each time: a VirtualMachine object keeps the state it was read with,
# so a loop over one object would wait for ever.
function Wait-VmSettled([int] $Seconds) {
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        $state = Get-BuildVmState
        if (@('Running', 'Off', 'Saved', 'Paused') -contains $state) { return $state }
        Start-Sleep -Seconds 2
    }
    return (Get-BuildVmState)
}

# A VM that runs or is paused is saved before the checkpoint is restored. After a restore over a running guest
# PowerShell Direct can stay out of reach for minutes; saved first, the guest answers in seconds.
function Restore-Base {
    $state = Wait-VmSettled 120
    if (@('Running', 'Off', 'Saved', 'Paused') -notcontains $state) { throw "the VM stayed '$state' for two minutes; not restoring a checkpoint over a VM in transition." }
    if ($state -eq 'Running' -or $state -eq 'Paused') {
        Save-VM -VM $vm
        $state = Wait-VmSettled 120
        if ($state -ne 'Saved' -and $state -ne 'Off') { throw "the VM is '$state' after Save-VM; not restoring a checkpoint over it." }
    }
    Restore-VMSnapshot -VMSnapshot $checkpoint -Confirm:$false
    return (Wait-VmSettled 60)
}

# Restores the base checkpoint and leaves the VM saved, which gives this PC its memory back. A base that resumes all
# the same is saved here.
function Restore-BaseAndSave {
    $final = Restore-Base
    if ($final -eq 'Running') {
        Save-VM -VM $vm
        $final = Wait-VmSettled 120
    }
    return $final
}

# =============================================================================================
# The janitor. A run starts it hidden and not as its own child (the help says why). It never touches the VM without
# the lock.
# =============================================================================================
if ($PSCmdlet.ParameterSetName -eq 'Janitor') {
    $janitorLog = Join-Path $lockDir 'janitor.log'
    function Write-JanitorLine([string] $Text) {
        try { Add-Content -LiteralPath $janitorLog -Value ("{0:yyyy-MM-dd HH:mm:ss}  {1}  {2}" -f (Get-Date), $JanitorRunId, $Text) -Encoding UTF8 } catch { }
    }
    if (-not (Test-IsRunId $JanitorRunId)) { exit $ExitCodes['REFUSED'] }
    # Only a member of the pool: the janitor restores checkpoints.
    if (-not (Test-IsBuildVmName $JanitorVmName)) { Write-JanitorLine "refused: '$JanitorVmName' is not a build VM of the pool"; exit $ExitCodes['REFUSED'] }
    Use-PoolVm (@(Get-PoolCandidates -Pinned $JanitorVmName)[0])

    # The run's process, watched through its own handle, so that a process id that is used again is not taken for it.
    $watched = Get-Process -Id $JanitorForPid -ErrorAction SilentlyContinue
    $giveUp = (Get-Date).AddHours(6)
    while ($null -ne $watched) {
        if ((Get-Date) -ge $giveUp) { Write-JanitorLine 'the run is still going after six hours; leaving it'; exit 0 }
        $ended = $true
        try { $ended = $watched.WaitForExit(60000) } catch { }
        if ($ended) { $watched = $null }
    }

    $history = ''
    try { $history = [System.IO.File]::ReadAllText($historyPath) } catch { }
    if (Test-RunEnded -History $history -RunId $JanitorRunId) { exit 0 }

    Write-JanitorLine 'the run ended without finishing - its caller was stopped - so the janitor puts the VM back'
    $janitorLock = Enter-RunnerLock -TimeoutMinutes 10
    if ($null -eq $janitorLock) { Write-JanitorLine 'another run held the VM for ten minutes; it restores the checkpoint itself'; exit 0 }
    try {
        [ordered]@{ runId = "janitor for $JanitorRunId"; pid = $PID; processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds(); ref = '-'; sha = '-'; repo = '-'; startedLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') } |
            ConvertTo-Json | Set-Content -LiteralPath $ownerPath -Encoding UTF8
        $vm = Get-BuildVm
        $checkpoint = Get-BaseCheckpoint
        $state = Wait-VmSettled 120
        if ($state -eq 'Saved' -or $state -eq 'Off') { Write-JanitorLine "the VM is already $state - nothing to put back" }
        else {
            $final = Restore-BaseAndSave
            Write-JanitorLine "restored '$BaseCheckpointName' over the dead run's VM, $BuildVmName ($state); it is now $final"
        }
        $lease = Get-TestbedLease -VMName $BuildVmName
        if ($null -ne $lease -and ([string]$lease.reason) -eq "$LeaseReasonPrefix $JanitorRunId") {
            & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $JanitorRunId" | Out-Null
            Write-JanitorLine 'released the dead run''s lease'
        }
        Write-History "janitor $JanitorRunId  its caller stopped part-way; the janitor put the VM back"
    }
    catch { Write-JanitorLine "FAILED: $($_.Exception.Message)" }
    finally {
        try { Remove-Item -LiteralPath $ownerPath -Force -ErrorAction SilentlyContinue } catch { }
        $janitorLock.Dispose()
    }
    exit 0
}

# =============================================================================================
# A run.
# =============================================================================================
$tStart = Get-Date
$timings = [ordered]@{}
function Measure-Phase([string] $Name, [DateTime] $Since) { $timings[$Name] = [math]::Round(((Get-Date) - $Since).TotalSeconds, 1) }

if ($QueueTimeoutMinutes -lt 1 -or $RunTimeoutMinutes -lt 5) { Stop-Refused '-QueueTimeoutMinutes must be at least 1 and -RunTimeoutMinutes at least 5.' }
if ($SkipSuite -and $SkipSelfTests) { Stop-Refused '-SkipSuite and -SkipSelfTests together leave nothing to run.' }
$candidates = @()
try { $candidates = @(Get-PoolCandidates -Pinned $VMName) } catch { Stop-Refused $_.Exception.Message }

# ---- the repository and the revision ---------------------------------------------------------
if (-not $RepoPath) { $RepoPath = $PSScriptRoot }
$top = (@(Invoke-NativeCommand { & git -C $RepoPath rev-parse --show-toplevel 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0) { Stop-Refused "'$RepoPath' is not inside a git repository: $top" }
$repo = [System.IO.Path]::GetFullPath($top)

$sha = (@(Invoke-NativeCommand { & git -C $repo rev-parse --verify --end-of-options ($Ref + '^{commit}') 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or $sha -notmatch '^[0-9a-f]{40}$') { Stop-Refused "'$Ref' does not name a commit in $repo - $sha" }
$subject = (@(Invoke-NativeCommand { & git -C $repo log -1 --format=%s $sha 2>&1 }) | Out-String).Trim()
$headSha = (@(Invoke-NativeCommand { & git -C $repo rev-parse --verify HEAD 2>&1 }) | Out-String).Trim()
$dirtyCount = 0
if ($headSha -eq $sha) {
    $dirtyCount = @(Invoke-NativeCommand { & git -C $repo status --porcelain 2>&1 } | Where-Object { $_ }).Count
}

if (-not $CredentialRepoRoot) {
    $common = (@(Invoke-NativeCommand { & git -C $repo rev-parse --path-format=absolute --git-common-dir 2>&1 }) | Out-String).Trim()
    if ($LASTEXITCODE -ne 0) { Stop-Refused "git could not name the common directory of $repo - $common" }
    $CredentialRepoRoot = Split-Path -Parent ([System.IO.Path]::GetFullPath($common))
}
$credentialFile = Join-Path $CredentialRepoRoot 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\vm-credentials.json'
if (-not (Test-Path -LiteralPath $credentialFile)) { Stop-Refused "no guest credential at $credentialFile. It lives in the main checkout only (gitignored); pass -CredentialRepoRoot if that is somewhere else." }

# The private list of personal data, for check-personal-data's self-test. Only its path is kept here: the file goes
# from where it lies straight to the VM.
$privateListLookedIn = @((Join-Path $repo $PrivateListRelative), (Join-Path $CredentialRepoRoot $PrivateListRelative)) | Select-Object -Unique
$privateList = $null
if (-not $SkipSelfTests) { $privateList = Find-PrivateList $repo $CredentialRepoRoot }

if (-not $ResultsRoot) { $ResultsRoot = Join-Path $repo '.work\build-vm-runs' }
# The run's own directory, made before anything is named after the run. A run of the same commit that started in the
# same second gets -2, -3 and so on, and the name it gets is the run's from here on.
$made = New-RunDirectory -Parent $ResultsRoot -RunId (New-RunId -When $tStart -Sha $sha)
$runId = $made.RunId
$runDir = $made.Path
# Held open until this process ends, so that no other run takes this one for a run that has ended (RunCopies.ps1).
$runLock = Lock-RunFolder $runDir
$archive = Join-Path $runDir 'Source.zip'

Say "== Invoke-TestsOnBuildVm: run $runId =="
Say "  revision  $($sha.Substring(0, 12)) - $subject"
Say "  from      $Ref in $repo"
if ($dirtyCount -gt 0) { Say "  NOTE      $dirtyCount uncommitted change(s) in $repo are NOT in this run - it tests the commit, as archived. Commit first to test them." }
$requestFilter = $Filter.Trim()
$filterShown = 'Category!=Live'
if ($requestFilter) { $filterShown = "Category!=Live&($requestFilter)" }
if ($SkipSuite) { Say '  suite     skipped (-SkipSuite)' } else { Say "  suite     dotnet test --filter $filterShown" }
if (-not $SkipSuite) { Say "  zone pass the tests that can read the machine's zone, again in $ZonePassTimeZone" }
$SelfTestInclude = @(Split-CommaList $SelfTestInclude)
if ($SkipSelfTests) { Say '  selftests skipped (-SkipSelfTests)' }
elseif (@($SelfTestInclude).Count -gt 0) { Say "  selftests only $(@($SelfTestInclude) -join ', ')" }
else { Say '  selftests every script under Testbed\ and Tools\ that has -SelfTest' }
if (-not $SkipSelfTests) {
    if ($privateList) { Say "  personal  the private list is staged for check-personal-data's self-test (from $(Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $privateList))))" }
    else { Say "  personal  NO private list at $($privateListLookedIn -join ' or ') - the known identifiers will NOT be checked" }
}
Say "  results   $runDir"

# The copies earlier runs left, in every checkout of the repository, before this one makes its own.
$earlierCopies = Clear-EarlierRunCopies -Repo $repo -RunsRoot (Get-RunRoots $repo $ResultsRoot) -Except $runDir
if ($earlierCopies.Runs.Count -gt 0) { Say "disk: $(Format-DiskSize $earlierCopies.Bytes) of copies freed from $($earlierCopies.Runs.Count) earlier run(s), of any checkout of the repository" }

$t0 = Get-Date
Invoke-NativeCommand { & git -C $repo archive --format=zip -o $archive $sha 2>&1 } | Out-Null
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $archive)) { Stop-Refused "git archive of $sha failed (exit $LASTEXITCODE)." }
Measure-Phase 'archive' $t0

$request = [ordered]@{
    filter          = $requestFilter
    configuration   = 'Release'
    skipSuite       = [bool]$SkipSuite
    skipSelfTests   = [bool]$SkipSelfTests
    selfTestInclude = @($SelfTestInclude)
    zonePassTimeZone = $ZonePassTimeZone
    revision        = [ordered]@{ ref = $Ref; sha = $sha; subject = $subject; repo = $repo; uncommittedLeftOut = $dirtyCount; runId = $runId }
}
$requestPath = Join-Path $runDir 'request.json'
($request | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $requestPath -Encoding UTF8

# ---- the packages, before a VM is taken, so that none is held while they are staged (PackageFeedStore.ps1) ----
# That they cannot be had here is no reason to stop: the VM's own feed may hold them all, and when it does not, the
# run stages them again once the VM has said so.
$packageStore = Join-Path $CredentialRepoRoot $PackageFeedFolder
$feedDir = Join-Path $runDir 'feed'
$packageFeed = $null
$packagesStaged = $false
if (-not $SkipSuite) {
    $t0 = Get-Date
    try {
        $packageFeed = Get-PackageFeed -RepoRoot $repo -Sha $sha -StoreRoot $packageStore -OutDir $feedDir -MadeBy $runId -BeforeStaging {
            $gate = Wait-TestbedGate -Run $runId -What "Invoke-TestsOnBuildVm run $runId, before it stages its packages" -TimeoutMinutes $QueueTimeoutMinutes -Say { param($line) Say $line }
            if (-not $gate.Go) { throw "the gate did not open in $QueueTimeoutMinutes minute(s) - $($gate.Why)" }
        }
    }
    catch { Say "packages: not ready before the VM is taken: $($_.Exception.Message)" }
    Measure-Phase 'packages' $t0
}

# ---- a build VM of the pool: the gate, its lock, then its lease (Enter-PoolVm) -----------------
$t0 = Get-Date
$leaseTaken = $false
$lock = $null
$script:gateLook = $null
$script:gateStart = $null
$script:gateSeconds = 0.0
$script:gateNoted = $false
try { $lock = Enter-PoolVm -Candidates $candidates -TimeoutMinutes $QueueTimeoutMinutes }
catch {
    # It can throw with a VM's lease taken, and nothing else would let that go before it runs out.
    $stopped = "no VM was started and no test ran: $($_.Exception.Message)"
    if ($leaseTaken) {
        try { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $runId" | Out-Null; $stopped += " The lease on $BuildVmName was taken already and is released." }
        catch { $stopped += " The lease on $BuildVmName was taken already and could not be released: $($_.Exception.Message)" }
    }
    Say (Write-StoppedBeforeVm -RunDir $runDir -RunId $runId -Why $stopped)
    exit $ExitCodes['INFRA']
}
Measure-Phase 'queue' $t0
# The gate's seconds - its first look, and every turn it held the run back - apart from the queue's.
$timings['gate'] = [math]::Round($script:gateSeconds, 1)
$timings['queue'] = [math]::Round([Math]::Max(0.0, $timings['queue'] - $script:gateSeconds), 1)
if ($null -eq $lock) {
    Say (Write-StoppedBeforeVm -RunDir $runDir -RunId $runId -Why (Format-TestbedGaveUp $QueueTimeoutMinutes $script:queueWhy))
    exit $ExitCodes['INFRA']
}
Set-TestbedRunnerPriority $true
# The owner file an earlier run left when its process ended without removing it: runs.log says so once. Then this
# run's own, over it.
$previousOwner = Read-LockOwner $ownerPath
if ($null -ne $previousOwner) {
    $history = ''
    try { $history = [System.IO.File]::ReadAllText($historyPath) } catch { }
    $goneLine = Get-GoneRunLine -Owner $previousOwner -Alive (Test-TestbedTicketAlive $previousOwner) -History $history -RunId $runId -VmName $BuildVmName
    if ($goneLine) { Write-History $goneLine }
}
[ordered]@{ runId = $runId; pid = $PID; processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds(); ref = $Ref; sha = $sha; repo = $repo; vm = $BuildVmName; startedLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') } |
    ConvertTo-Json | Set-Content -LiteralPath $ownerPath -Encoding UTF8
$gateText = Format-TestbedGateOpen -Look $script:gateLook
if ($null -ne $script:gateStart) { $gateText = Format-TestbedGateOpen -Look $script:gateLook -PendingPercent $script:gateStart.PendingPercent -PendingCount $script:gateStart.PendingCount }
if ($timings['gate'] -ge $TestbedLoadWindowSeconds + 5) { $gateText += " - after $(Format-Seconds $timings['gate']) at the gate" }
Say "gate: $gateText"
$queueText = ''
if ($timings['queue'] -ge 5) { $queueText = " after $(Format-Seconds $timings['queue']) in the queue" }
Say "VM: $BuildVmName is ours$queueText"
Write-History "start  $runId  $Ref  $repo  $BuildVmName"

# The janitor, for when this process is stopped. Started through WMI, so that it is no child of this process and
# outlives it. A run that cannot start one still runs, and says so.
if (-not $KeepVmRunning) {
    try {
        $shellExe = (Get-Process -Id $PID).Path
        $janitorCommand = '"{0}" -NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File "{1}" -JanitorForPid {2} -JanitorRunId {3} -JanitorVmName {4}' -f $shellExe, $PSCommandPath, $PID, $runId, $BuildVmName
        $created = Start-DetachedProcess $janitorCommand
        if ($created.ReturnValue -ne 0) { Say "janitor: Win32_Process.Create returned $($created.ReturnValue) - this run has none, and if it is stopped part-way the VM stays running until the next run" }
        else { Write-Verbose "janitor pid $($created.ProcessId)" }
    }
    catch { Say "janitor: not started ($($_.Exception.Message)) - if this run is stopped part-way the VM stays running until the next run" }
}

# ---- everything that touches the VM, with the lock held --------------------------------------
$infraError = ''
$guestVerdict = ''
$session = $null
$script:guestPid = $null
$script:guestTimedOut = $false
$guestStdout = Join-Path $GuestRunRoot 'guest.out.txt'
$guestStderr = Join-Path $GuestRunRoot 'guest.err.txt'

# The run's one PowerShell Direct session, and a new one once it broke. Open-TestbedSession (TestbedPool.ps1) opens it:
# with one try for the polls, which ask twelve times themselves, and for as long as -Minutes says where nobody asks
# again.
function Get-VmSession([double] $Minutes = 0) {
    if ($null -ne $script:session -and [string]$script:session.State -eq 'Opened') { return $script:session }
    if ($null -ne $script:session) { try { Remove-PSSession -Session $script:session -ErrorAction SilentlyContinue } catch { } }
    $credential = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $CredentialRepoRoot -VMName $BuildVmName
    $script:session = Open-TestbedSession -VMName $BuildVmName -Credential $credential -Minutes $Minutes -Say { param($line) Say $line }
    return $script:session
}
function Invoke-InGuest([scriptblock] $Block, [object[]] $ArgumentList = @(), [double] $Minutes = 0) {
    Invoke-Command -Session (Get-VmSession $Minutes) -ScriptBlock $Block -ArgumentList $ArgumentList -ErrorAction Stop
}

# Brings the VM's feed up to a revision's packages, for this run only: what it lacks of them, in one archive.
function Add-GuestPackages([object] $Feed) {
    $there = @(Invoke-InGuest -Minutes $TestbedConnectMinutes -ArgumentList @($GuestFeedRoot) -Block $FeedNamesBlock)
    $lacking = @(Get-ArchiveFileNames $Feed.Archive | Where-Object { $there -notcontains $_ })
    if ($lacking.Count -eq 0) { Say "packages: the VM's feed holds all $($Feed.Packages)"; return }
    $part = Join-Path $feedDir 'added.zip'
    [void](New-ArchiveOfFiles -From $Feed.Archive -Names $lacking -To $part)
    Copy-Item -LiteralPath $part -Destination (Join-Path $GuestRunRoot 'packages.zip') -ToSession (Get-VmSession)
    $added = [int](Invoke-InGuest -ArgumentList @((Join-Path $GuestRunRoot 'packages.zip'), $GuestFeedRoot) -Block $AddPackagesBlock)
    if ($added -ne $lacking.Count) { throw "the VM's feed lacked $($lacking.Count) package(s) and $added were added" }
    $script:packagesStaged = $true
    Say "packages: $added package(s) added to the VM's feed for this run only - the base checkpoint keeps its own feed"
}

# Starts the guest script detached and follows its log until done.txt appears, the process ends,
# or the time limit passes. Returns the guest's exit code as written in done.txt, or $null.
function Invoke-GuestRun([int] $Attempt) {
    Say "guest: starting $GuestScriptName (attempt $Attempt)"
    $guestPid = Invoke-InGuest -ArgumentList @((Join-Path $GuestRunRoot $GuestScriptName), (Join-Path $GuestRunRoot 'request.json'), $guestStdout, $guestStderr, $GuestRunRoot) -Block {
        param($scriptPath, $requestPath, $outPath, $errPath, $root)
        # Everything an earlier attempt left goes before the new one starts: the log is read from its first byte, and
        # the host would otherwise read the old attempt's.
        foreach ($f in @($outPath, $errPath, (Join-Path $root 'done.txt'), (Join-Path $root 'results.zip'), (Join-Path $root 'results'))) {
            if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Recurse -Force }
        }
        $p = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $scriptPath, '-RequestPath', $requestPath) -RedirectStandardOutput $outPath -RedirectStandardError $errPath -NoNewWindow -PassThru
        $p.Id
    }
    $script:guestPid = $guestPid
    $logPath = Join-Path $GuestRunRoot 'results\run.log'
    $donePath = Join-Path $GuestRunRoot 'done.txt'
    $offset = 0
    $deadline = (Get-Date).AddMinutes($RunTimeoutMinutes)
    # A poll that fails, because PowerShell Direct answers late or the guest is out of reach for a moment, is tried
    # again with a growing pause; twelve in a row, about three minutes, end the run. A busy log is no failure: the next
    # poll reads on, and the log says once when it starts and once when it ends. Only for a script that has died does a
    # busy log stop counting, after about half a minute: there is nothing more to wait for, and the results are fetched
    # as they are.
    $failedPolls = 0
    $busyPolls = 0
    $busyLimit = [Math]::Max(2, [int][Math]::Ceiling(30 / $TestbedGuestPollSeconds))
    while ($true) {
        if ((Get-Date) -ge $deadline) { $script:guestTimedOut = $true; throw "the guest run did not finish within $RunTimeoutMinutes minute(s)" }
        $poll = $null
        try { $poll = Invoke-InGuest -ArgumentList @($logPath, $offset, $guestPid, $donePath, $TestbedGuestPollSeconds) -Block $PollGuestBlock }
        catch {
            $failedPolls++
            if ($failedPolls -ge 12) { throw "the guest did not answer $failedPolls polls in a row: $($_.Exception.Message)" }
            Start-Sleep -Seconds ([Math]::Min(20, 2 * $failedPolls))
            continue
        }
        $failedPolls = 0
        foreach ($line in ($poll.Text -split "`r?`n")) { if ($line.Trim()) { Write-Host "  vm| $line" } }
        $offset = $poll.Next
        if ($poll.Busy) {
            if ($busyPolls -eq 0) { Say 'guest: its log is held by another process just now - not an error; the next poll reads on' }
            $busyPolls++
        }
        elseif ($busyPolls -gt 0) {
            Say "guest: its log reads again, after $busyPolls busy poll(s)"
            $busyPolls = 0
        }
        if ($poll.Done) { return $poll.Code }
        if (-not $poll.Alive -and (-not $poll.Busy -or $busyPolls -ge $busyLimit)) {
            # Ended without done.txt - or wrote it a moment ago: one more look, then $null.
            Start-Sleep -Seconds 2
            $late = $null
            try { $late = Invoke-InGuest -ArgumentList @($logPath, $offset, $guestPid, $donePath) -Block $PollGuestBlock } catch { }
            if ($null -ne $late) {
                foreach ($line in ($late.Text -split "`r?`n")) { if ($line.Trim()) { Write-Host "  vm| $line" } }
                if ($late.Done) { return $late.Code }
            }
            return $null
        }
        # The wait is in the call itself; only a log that is held, which the call does not wait for, needs one here.
        if ($poll.Busy) { Start-Sleep -Seconds $TestbedGuestPollSeconds }
    }
}

# After a failure on this side the guest script may still be going: waits for its done.txt while its process lives, so
# that its results can decide the verdict (Get-HostVerdict). Not after the run's own time limit, and not once a new
# PowerShell Direct session does not open either, tried for three minutes.
function Wait-GuestDone([int] $Minutes) {
    if ($null -eq $session -or $null -eq $script:guestPid -or $script:guestTimedOut) { return }
    $donePath = Join-Path $GuestRunRoot 'done.txt'
    $until = (Get-Date).AddMinutes($Minutes)
    $said = $false
    while ((Get-Date) -lt $until) {
        $state = $null
        try { $state = Invoke-InGuest -Minutes $TestbedConnectMinutes -ArgumentList @($script:guestPid, $donePath) -Block $GuestStateBlock }
        catch { if ([string]$session.State -ne 'Opened') { return } }
        if ($null -ne $state) {
            if ($state.Done -or -not $state.Alive) { return }
            if (-not $said) { Say "guest: still running - waiting up to $Minutes minute(s) for it to finish, so its results can decide"; $said = $true }
        }
        Start-Sleep -Seconds $TestbedGuestPollSeconds
    }
}

try {
    # The lease is ours already (Enter-PoolVm). The VM, from its base checkpoint.
    $t0 = Get-Date
    $vm = Get-BuildVm
    $checkpoint = Get-BaseCheckpoint
    $stateBefore = [string]$vm.State
    $stateAfter = Restore-Base
    Say "VM: restored '$BaseCheckpointName' ($stateBefore -> $stateAfter)"
    # A checkpoint restored over a saved or stopped VM leaves it saved; over a running one it resumes at once.
    if ($stateAfter -ne 'Running') { Start-VM -VM $vm }
    # One query on the VM's id for each look: Get-VMIntegrationService costs 23 WMI operations.
    Wait-TestbedHeartbeat -Id (Get-BuildVmId) -Minutes 3 -What 'the VM'
    Measure-Phase 'resume' $t0

    $t0 = Get-Date
    [void](Get-VmSession $TestbedConnectMinutes)
    $who = Invoke-InGuest -Block { [pscustomobject]@{ Computer = $env:COMPUTERNAME; User = $env:USERNAME; TimeZone = (Get-TimeZone).Id } }
    $refusal = Get-GuestRefusal -Computer ([string]$who.Computer) -User ([string]$who.User) -TimeZone ([string]$who.TimeZone)
    if ($refusal) { throw $refusal }
    # A resumed guest starts at its checkpoint's time, and Hyper-V's time sync moves it to now within seconds. A build or
    # a test that started before that would see the clock jump.
    $skew = $null
    $clockDeadline = (Get-Date).AddMinutes(2)
    while ($true) {
        $before = [DateTime]::UtcNow
        $guestNow = Invoke-InGuest -Block { [DateTime]::UtcNow }
        $after = [DateTime]::UtcNow
        $hostMid = $before.AddTicks([long](($after - $before).Ticks / 2))
        $skew = [math]::Round(([DateTime]$guestNow - $hostMid).TotalSeconds, 1)
        if ([math]::Abs($skew) -le $MaxClockSkewSeconds) { break }
        if ((Get-Date) -ge $clockDeadline) { throw "the VM's clock is still $skew s from this host's two minutes after it resumed - Hyper-V time sync did not catch it up" }
        Start-Sleep -Seconds 2
    }
    Measure-Phase 'connect' $t0
    Say "VM: $($who.Computer) as $($who.User), time zone $($who.TimeZone), clock within $skew s of this host, $(Format-Seconds ($timings['resume'] + $timings['connect'])) after the restore"

    # Stage the run.
    $t0 = Get-Date
    Invoke-InGuest -ArgumentList @($GuestRunRoot) -Block {
        param($root)
        if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
        New-Item -ItemType Directory -Force -Path $root | Out-Null
        New-Item -ItemType Directory -Force -Path (Join-Path $root 'personal-data') | Out-Null
    }
    Copy-Item -LiteralPath $archive -Destination (Join-Path $GuestRunRoot 'Source.zip') -ToSession (Get-VmSession)
    Copy-Item -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) (Join-Path 'guest' $GuestScriptName)) -Destination (Join-Path $GuestRunRoot $GuestScriptName) -ToSession (Get-VmSession)
    Copy-Item -LiteralPath $requestPath -Destination (Join-Path $GuestRunRoot 'request.json') -ToSession (Get-VmSession)
    if ($privateList) { Copy-Item -LiteralPath $privateList -Destination (Join-Path $GuestRunRoot $GuestPrivateListRelative) -ToSession (Get-VmSession) }
    if ($null -ne $packageFeed) { Add-GuestPackages $packageFeed }
    Measure-Phase 'stage' $t0

    # Run, and once more when the feed lacks a package this revision needs.
    $t0 = Get-Date
    $code = Invoke-GuestRun -Attempt 1
    if ($code -eq '20') {
        Measure-Phase 'guest-attempt-1' $t0
        $tp = Get-Date
        Say "packages: the VM's offline feed lacks package(s) this revision needs - staging them on this host"
        # What the store holds for this revision did not do, so this run stages its own, which takes its place.
        Set-TestbedRunnerPriority $false
        try { $packageFeed = Get-PackageFeed -RepoRoot $repo -Sha $sha -StoreRoot $packageStore -OutDir $feedDir -MadeBy $runId -LockMinutes 1 -Fresh }
        finally { Set-TestbedRunnerPriority $true }
        Add-GuestPackages $packageFeed
        # These come from this PC's own restore of the revision: a version that is still replaced by another one is not at
        # nuget.org either.
        $request['packagesFresh'] = $true
        ($request | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $requestPath -Encoding UTF8
        Copy-Item -LiteralPath $requestPath -Destination (Join-Path $GuestRunRoot 'request.json') -ToSession (Get-VmSession)
        Measure-Phase 'packages-again' $tp
        # The private list again: the first attempt moved it into the source tree, and the second expands that tree
        # afresh. Without this the known identifiers would not be checked.
        if ($privateList) { Copy-Item -LiteralPath $privateList -Destination (Join-Path $GuestRunRoot $GuestPrivateListRelative) -ToSession (Get-VmSession) }
        $t0 = Get-Date
        $code = Invoke-GuestRun -Attempt 2
    }
    Measure-Phase 'guest' $t0
    if ($null -eq $code) { Say 'guest: the script ended without writing done.txt' }
}
catch {
    $infraError = $_.Exception.Message
    Say "INFRA: $infraError"
}
finally {
    # Fetch whatever the guest left, also after a failure: a log that stops halfway shows what went wrong. When the
    # failure was on this side the guest may still finish, so it gets a few minutes for that.
    $t0 = Get-Date
    $vmDir = Join-Path $runDir 'vm'
    if ($null -ne $session) {
        if ($infraError) { Wait-GuestDone -Minutes 5 }
        try {
            New-Item -ItemType Directory -Force -Path $vmDir | Out-Null
            # Tried again, over a new session when the one there was has broken: a connection that fails once, or a file the
            # guest still holds for a moment, is no missing result.
            [void](Get-VmSession $TestbedConnectMinutes)
            for ($attempt = 1; $true; $attempt++) {
                try {
                    $present = Invoke-InGuest -ArgumentList @($GuestRunRoot) -Block {
                        param($root)
                        @('results.zip', 'guest.out.txt', 'guest.err.txt', 'done.txt') | Where-Object { Test-Path -LiteralPath (Join-Path $root $_) }
                    }
                    foreach ($name in @($present)) { Copy-Item -FromSession (Get-VmSession) -LiteralPath (Join-Path $GuestRunRoot $name) -Destination (Join-Path $vmDir $name) }
                    break
                }
                catch {
                    if ($attempt -ge 5) { throw }
                    Say "fetch: try $attempt failed: $($_.Exception.Message) - again in $(2 * $attempt) s"
                    Start-Sleep -Seconds (2 * $attempt)
                }
            }
            $zip = Join-Path $vmDir 'results.zip'
            if (Test-Path -LiteralPath $zip) {
                Add-Type -AssemblyName System.IO.Compression.FileSystem
                [System.IO.Compression.ZipFile]::ExtractToDirectory($zip, $vmDir)
                Remove-Item -LiteralPath $zip -Force
            }
            else {
                # No zip: the guest did not reach its end, or could not zip what it had. What it left is read one file at a
                # time and with sharing, because the guest may still be writing, so that a run.json and a TRX file that
                # exist still decide the verdict.
                $fetched = @()
                foreach ($rel in @('run.log', 'run.json') + @(Get-SuiteTrxFiles $requestFilter | ForEach-Object { "trx\$_" }) + @('trx\zone.trx', 'restore.out.txt', 'build.out.txt')) {
                    $text = Invoke-InGuest -ArgumentList @((Join-Path $GuestRunRoot (Join-Path 'results' $rel))) -Block $ReadGuestLogBlock
                    if ($null -eq $text) { continue }
                    $target = Join-Path $vmDir $rel
                    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $target) | Out-Null
                    [System.IO.File]::WriteAllText($target, [string]$text, (New-Object System.Text.UTF8Encoding($false)))
                    $fetched += $rel
                }
                $fetchedText = 'nothing was there'
                if ($fetched.Count -gt 0) { $fetchedText = $fetched -join ', ' }
                Say "fetch: no results.zip came back - read one by one instead: $fetchedText"
            }
        }
        catch { Say "fetch: $($_.Exception.Message)"; if (-not $infraError) { $infraError = "fetching the results failed: $($_.Exception.Message)" } }
        try { Remove-PSSession -Session $session } catch { }
    }
    Measure-Phase 'fetch' $t0

    # Back to the base checkpoint, which leaves the VM saved and holding no memory.
    $t0 = Get-Date
    if ($null -ne $vm -and $null -ne $checkpoint) {
        if ($KeepVmRunning) { Say "VM: left running as the run left it (-KeepVmRunning). The next run restores '$BaseCheckpointName' anyway." }
        else {
            try {
                $final = Restore-BaseAndSave
                if ($final -eq 'Saved' -or $final -eq 'Off') { Say "VM: restored '$BaseCheckpointName' again and $($final.ToLowerInvariant()) - no RAM held until the next run" }
                else { Say "VM: restored '$BaseCheckpointName' again, but it is $final rather than saved" }
            }
            catch { Say "VM: could not restore '$BaseCheckpointName' after the run: $($_.Exception.Message). The next run restores it before it starts." }
        }
    }
    Measure-Phase 'revert' $t0

    if ($leaseTaken) {
        try {
            $current = Get-TestbedLease -VMName $BuildVmName
            if ($null -ne $current -and ([string]$current.reason) -eq "$LeaseReasonPrefix $runId") { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $runId" | Out-Null }
        }
        catch { Say "lease: could not release it ($($_.Exception.Message)); it expires by itself" }
    }
    try { Remove-Item -LiteralPath $ownerPath -Force -ErrorAction SilentlyContinue } catch { }
    $lock.Dispose()
    Set-TestbedRunnerPriority $false
}

# ---- the verdict, from what came back ----------------------------------------------------------
$vmDir = Join-Path $runDir 'vm'
$runJsonPath = Join-Path $vmDir 'run.json'
$guestRecord = $null
if (Test-Path -LiteralPath $runJsonPath) {
    try { $guestRecord = [System.IO.File]::ReadAllText($runJsonPath) | ConvertFrom-Json; $guestVerdict = [string]$guestRecord.verdict }
    catch { if (-not $infraError) { $infraError = "run.json came back unreadable: $($_.Exception.Message)" } }
}
function Read-TrxFile([string] $Path, [string] $What) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try { return (ConvertFrom-TrxText ([System.IO.File]::ReadAllText($Path))) }
    catch {
        if (-not $script:infraError) { $script:infraError = "$What came back unreadable: $($_.Exception.Message)" }
        return $null
    }
}
# The suite's TRX file, or its two halves' as one result, with what is amiss with either.
$trxRead = @()
$trxFaults = @()
if (-not $SkipSuite) {
    $trxNames = @(Get-SuiteTrxFiles $requestFilter)
    foreach ($name in $trxNames) {
        $one = Read-TrxFile (Join-Path $vmDir "trx\$name") "the TRX file $name"
        $fault = Get-SuiteTrxFault $name $one $trxNames.Count
        if ($fault) { $trxFaults += $fault }
        if ($null -ne $one) { $trxRead += [pscustomobject]@{ Label = ''; Result = $one } }
    }
}
$trx = $null
if ($trxRead.Count -gt 0) { $trx = Merge-TrxResults $trxRead }
# The zone pass: its TRX file and its record in run.json.
$zoneTrx = Read-TrxFile (Join-Path $vmDir 'trx\zone.trx') "the zone pass's TRX file"
$zonePassRequested = -not $SkipSuite
$zonePass = $null
$selfTests = @()
$selfTestSkips = @()
if ($null -ne $guestRecord) { $selfTests = @($guestRecord.selfTests); $selfTestSkips = @($guestRecord.selfTestSkips); $zonePass = $guestRecord.zonePass }
$selfTestsFailed = @($selfTests | Where-Object { -not $_.passed }).Count
$hostVerdict = Get-HostVerdict -GuestVerdict $guestVerdict -InfraError $infraError -Trx $trx -SuiteRequested (-not $SkipSuite) -SelfTestsRun $selfTests.Count -SelfTestsFailed $selfTestsFailed -ZonePassRequested $zonePassRequested -ZonePass $zonePass -ZoneTrx $zoneTrx -TrxFaults $trxFaults
# The verdict stands, and nothing below changes it. A run that passed drops its copies of what the commit can make
# again; one that did not keeps them for whoever looks at it.
$ownCopies = $null
$passed = ($hostVerdict.Verdict -eq 'PASS')
if ($passed) { $ownCopies = Remove-RunCopies -RunDir $runDir -Repo $repo }
$timings['total'] = [math]::Round(((Get-Date) - $tStart).TotalSeconds, 1)
$exitCode = $ExitCodes[$hostVerdict.Verdict]

# The guest's own phase timings, beside the host's.
$guestPhases = [ordered]@{}
if ($null -ne $guestRecord -and $null -ne $guestRecord.phases) {
    foreach ($p in $guestRecord.phases.PSObject.Properties) { $guestPhases[$p.Name] = $p.Value.seconds }
}

$lines = New-Object System.Collections.Generic.List[string]
$guestPlaced = $null
if ($null -ne $guestRecord) { $guestPlaced = $guestRecord.privateList }
$personalData = Get-PersonalDataState ([bool]$SkipSelfTests) ([string]$privateList) $guestPlaced @($privateListLookedIn)
$headline = "== $runId - $($hostVerdict.Verdict) (exit $exitCode)"
if ($hostVerdict.Why) { $headline += " - $($hostVerdict.Why)" }
if ($personalData.Headline) { $headline += " - $($personalData.Headline)" }
$lines.Add($headline + ' ==')
$lines.Add("revision   $($sha.Substring(0, 12)) - $subject")
$lines.Add("           $Ref in $repo$(if ($dirtyCount -gt 0) { " ($dirtyCount uncommitted change(s) NOT included)" })")
$lines.Add("vm         $BuildVmName, of the build pool's $(@($BuildVmPool).Count): $($BuildVmPool -join ', ')")
if ($infraError -and $guestVerdict -and $hostVerdict.Verdict -ne 'INFRA') {
    $lines.Add("host note  something failed on this side - $infraError - and the guest's results came back anyway; they decided the verdict")
}
if ($SkipSuite) { $lines.Add('suite      skipped') }
elseif ($null -ne $trx) {
    $c = $trx.Counts
    $lines.Add(("suite      {0} total: {1} passed, {2} failed, {3} skipped{4} - filter {5}" -f $c['total'], $c['passed'], $c['failed'], $c['skipped'], $(if ($c['other'] -gt 0) { ", $($c['other']) other" } else { '' }), $filterShown))
    if ($trxFaults.Count -gt 0) { $lines.Add("           NOT ALL OF IT: $($trxFaults -join ' and ')") }
}
else { $lines.Add("suite      no TRX file - guest verdict '$guestVerdict'") }
foreach ($l in @(Format-ZonePassLines -Requested $zonePassRequested -ZonePass $zonePass -ZoneTrx $zoneTrx)) { $lines.Add($l) }
if ($SkipSelfTests) { $lines.Add('self-tests skipped') }
elseif ($null -eq $guestRecord) { $lines.Add('self-tests not known - no run.json came back') }
else { $lines.Add(("self-tests {0} run: {1} passed, {2} failed; {3} skipped by reason" -f $selfTests.Count, ($selfTests.Count - $selfTestsFailed), $selfTestsFailed, $selfTestSkips.Count)) }
if ($personalData.Line) { $lines.Add($personalData.Line) }
if ($null -ne $guestRecord -and $null -ne $guestRecord.machine) {
    $m = $guestRecord.machine
    $lines.Add(("machine    {0} ({1}), {2} / {3}, {4}, {5} CPU, {6} GB, session {7}, Outlook.Application registered: {8}" -f $m.computerName, $m.os, $m.culture, $m.uiCulture, $m.timeZone, $m.logicalProcessors, $m.memoryGB, $m.sessionId, $m.outlookInstalled))
}
$timeParts = @()
foreach ($k in @('gate', 'queue', 'archive', 'packages', 'resume', 'connect', 'stage', 'packages-again', 'guest', 'fetch', 'revert')) {
    if ($timings.Contains($k)) { $timeParts += "$k $(Format-Seconds $timings[$k])" }
}
$lines.Add("time       $(Format-Seconds $timings['total']) in all: $($timeParts -join ', ')")
if ($guestPhases.Count -gt 0) {
    $lines.Add("           in the VM: $((@($guestPhases.Keys | ForEach-Object { "$_ $(Format-Seconds $guestPhases[$_])" })) -join ', ')")
}
foreach ($l in @(Format-RunCopyLines $ownCopies $earlierCopies)) { $lines.Add($l) }
if ($packagesStaged) { $lines.Add('packages   those the VM''s feed lacked were added to it for this run (the base checkpoint''s feed predates them)') }
# A revision that does not build: its compiler or NuGet errors, once each, so the summary alone says why.
$buildErrors = @()
if ($guestVerdict -eq 'BUILD-FAILED' -or $guestVerdict -eq 'RESTORE-FAILED') {
    $phaseLog = Join-Path $vmDir 'build.out.txt'
    if ($guestVerdict -eq 'RESTORE-FAILED') { $phaseLog = Join-Path $vmDir 'restore.out.txt' }
    if (Test-Path -LiteralPath $phaseLog) {
        $buildErrors = @(Get-Content -LiteralPath $phaseLog | Where-Object { $_ -match ':\s+error\s+[A-Z]+\d+' } | ForEach-Object { $_.Trim() } | Select-Object -Unique)
    }
    if ($buildErrors.Count -gt 0) {
        $lines.Add('')
        $lines.Add($(if ($guestVerdict -eq 'RESTORE-FAILED') { 'RESTORE ERRORS' } else { 'BUILD ERRORS' }))
        foreach ($e in @($buildErrors | Select-Object -First 30)) { $lines.Add("  $e") }
        if ($buildErrors.Count -gt 30) { $lines.Add("  ... and $($buildErrors.Count - 30) more - see $phaseLog") }
    }
}
if ($null -ne $trx) { Add-FailedTests -Lines $lines -Title 'FAILED TESTS' -Failed @($trx.Failed) -TrxFile (@(Get-SuiteTrxFiles $requestFilter | ForEach-Object { "vm\trx\$_" }) -join ' and ') }
if ($null -ne $zoneTrx) { Add-FailedTests -Lines $lines -Title "FAILED IN THE ZONE PASS, IN $($ZonePassTimeZone.ToUpperInvariant())" -Failed @($zoneTrx.Failed) -TrxFile 'vm\trx\zone.trx' }
if ($null -ne $trx -and @($trx.Skipped).Count -gt 0) {
    $lines.Add('')
    $lines.Add('SKIPPED TESTS')
    foreach ($s in @($trx.Skipped | Select-Object -First 20)) { $lines.Add("  $s") }
    if (@($trx.Skipped).Count -gt 20) { $lines.Add("  ... and $(@($trx.Skipped).Count - 20) more") }
}
if ($selfTestsFailed -gt 0) {
    $lines.Add('')
    $lines.Add('FAILED SELF-TESTS')
    foreach ($s in @($selfTests | Where-Object { -not $_.passed })) { $lines.Add("  $($s.path) - exit $($s.exitCode)$(if ($s.timedOut) { ', timed out' }) - $($s.lastLine)"); $lines.Add("      log: vm\$($s.log.Replace('/', '\'))") }
}
if ($selfTestSkips.Count -gt 0) {
    $lines.Add('')
    $lines.Add('SELF-TESTS NOT RUN HERE, BY REASON')
    foreach ($s in $selfTestSkips) { $lines.Add("  $($s.path) - $($s.reason)") }
}
if ($null -ne $guestRecord -and @($guestRecord.notes).Count -gt 0) {
    $lines.Add('')
    $lines.Add('NOTES FROM THE VM')
    foreach ($n in @($guestRecord.notes)) { $lines.Add("  $n") }
}
$lines.Add('')
$lines.Add("results    $runDir")
$lines.Add('           summary.txt and summary.json here; vm\run.log, the TRX files under vm\trx\ and every build, test and self-test log under vm\')

Set-Content -LiteralPath (Join-Path $runDir 'summary.txt') -Value $lines -Encoding UTF8
$summaryFilter = $filterShown
if ($SkipSuite) { $summaryFilter = '' }
$summary = New-RunSummary -RunId $runId -Verdict $hostVerdict -Revision ([ordered]@{ ref = $Ref; sha = $sha; subject = $subject; repo = $repo; uncommittedLeftOut = $dirtyCount }) -Filter $summaryFilter -Trx $trx -SelfTests $selfTests -SelfTestSkips $selfTestSkips -GuestVerdict $guestVerdict -HostError $infraError -BuildErrors $buildErrors -PackagesStaged $packagesStaged -Timings $timings -GuestPhases $guestPhases -Results $runDir -Vm $BuildVmName -ZonePassRequested $zonePassRequested -ZonePass $zonePass -ZoneTrx $zoneTrx -PersonalData $personalData.State
$summary['disk'] = New-RunCopyRecord $ownCopies $earlierCopies
($summary | ConvertTo-Json -Depth 6) | Set-Content -LiteralPath (Join-Path $runDir 'summary.json') -Encoding UTF8
Write-History ("end    $runId  $($hostVerdict.Verdict)  $(Format-Seconds $timings['total'])  $BuildVmName")

Write-Host ''
foreach ($l in $lines) { Write-Host $l }
$runLock.Dispose()
exit $exitCode
