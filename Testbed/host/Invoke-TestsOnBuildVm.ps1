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
        0  PASS      the revision built, and every selected test and every self-test ran and passed
        1  FAIL      a test failed or was skipped, in the suite or in the zone pass, or a self-test failed;
                     one of the two passes hung or crashed; the VM's zone could not be set or put back; or the
                     filter selected no test at all, or a pattern of -SelfTestInclude no self-test. A zone pass
                     that selects no test is no failure: a narrow -Filter may leave out every marked test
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
    them, because `pwsh -File` hands a list over as one string. One that matches no self-test fails the run.

.PARAMETER ResultsRoot
    Where run directories go. Default <RepoPath>\.work\build-vm-runs, gitignored. Later runs clear the copies of
    earlier ones in the default folders only; in another one, Clear-RunCopies.ps1 -RunsRoot does.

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
# The gate: the pause switch and the load limit, looked at before any member is touched. It brings the
# pools, the leases and ScriptHelpers.ps1 with it.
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

# Every program call goes through ScriptHelpers.ps1's Invoke-NativeCommand, because Windows PowerShell 5.1
# would otherwise end the script on a program's first line on stderr.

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
        [string[]] $TrxFaults = @(),            # what is amiss with the suite's TRX files (Get-SuiteTrxFault)
        [string[]] $NoSelfTestFor = @()         # the patterns of -SelfTestInclude that no self-test answered to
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
        $why = @(Get-NotPassedWords $Trx.Counts)
        if ($ZonePassRequested) { $why += Get-ZonePassFailure -ZonePass $ZonePass -ZoneTrx $ZoneTrx }
        $why = @($why | Where-Object { $_ })
        if ($why.Count -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = ($why -join '; ') } }
    }
    if ($SelfTestsFailed -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = "$SelfTestsFailed self-test(s) failed" } }
    if ($GuestVerdict -eq 'FAIL') { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the guest script reported a failure' } }
    if (@($NoSelfTestFor).Count -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = "no self-test matches $(@($NoSelfTestFor | ForEach-Object { "'$_'" }) -join ' or '), which -SelfTestInclude named" } }
    if (-not $SuiteRequested -and $SelfTestsRun -eq 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'no self-test was selected - nothing was tested' } }
    return [pscustomobject]@{ Verdict = 'PASS'; Why = '' }
}

# The patterns of -SelfTestInclude that none of the self-tests that ran answers to: each is a name nobody meant.
function Get-UnmatchedPatterns {
    param([string[]] $Patterns, [string[]] $Ran)
    return @($Patterns | Where-Object { $pattern = $_; $pattern -and @($Ran | Where-Object { $_ -like $pattern }).Count -eq 0 })
}

# What in the counts of a TRX file fails the run, or ''. A skipped test does too: it proves nothing, and in a run that
# passed nobody would see it.
function Get-NotPassedWords([System.Collections.IDictionary] $Counts) {
    $words = @()
    $bad = $Counts['failed'] + $Counts['other']
    if ($bad -gt 0) { $words += "$bad test(s) did not pass" }
    if ($Counts['skipped'] -gt 0) { $words += "$($Counts['skipped']) test(s) were skipped" }
    return $words -join ' and '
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
    $bad = Get-NotPassedWords $ZoneTrx.Counts
    if ($bad) { return "$bad in $zone" }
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
        [bool]     $SelfTestsNarrowed = $false,   # only some of them were asked for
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
        selfTests      = [ordered]@{ run = $ran.Count; narrowed = $SelfTestsNarrowed; failed = $failures.Count; failures = $failures }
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

# A list of tests for summary.txt, at most 50 of them: a failed one is its name and message, a skipped one its name.
function Add-TestList {
    param([System.Collections.Generic.List[string]] $Lines, [string] $Title, [object[]] $Tests, [string] $TrxFile)
    $all = @($Tests | Where-Object { $null -ne $_ })
    if ($all.Count -eq 0) { return }
    $Lines.Add('')
    $Lines.Add($Title)
    foreach ($t in @($all | Select-Object -First 50)) {
        if ($t -is [string]) { $Lines.Add("  $t"); continue }
        $Lines.Add("  $($t.name)")
        if ($t.message) { $Lines.Add("      $($t.message)") }
    }
    if ($all.Count -gt 50) { $Lines.Add("  ... and $($all.Count - 50) more - see $TrxFile") }
}

# Starts a program through WMI's Win32_Process.Create, so that it is no child of this process and outlives it:
# hidden, and below normal priority, because WMI would start it at normal priority whatever this process runs at.
# Returns what Create answers: ReturnValue, 0 when it started, and ProcessId.
function Start-DetachedProcess([string] $CommandLine) {
    $startup = New-CimInstance -CimClass (Get-CimClass -ClassName Win32_ProcessStartup) -Property @{ ShowWindow = [uint16]0; PriorityClass = [uint32]16384 } -ClientOnly
    return (Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $CommandLine; ProcessStartupInformation = $startup })
}

if ($SelfTest) { . (Join-Path $PSScriptRoot 'Invoke-TestsOnBuildVm.SelfTest.ps1'); exit (Invoke-SelfTest $PSCommandPath) }

# =============================================================================================
# Shared by a run and its janitor: the lock, the history and the VM.
# =============================================================================================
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
#   4. takes the lease. Set-TestbedLease.ps1 reads it again and writes it in one step, so that a lease somebody
#      took by hand in between still holds. A run that cannot have it now lets the lock go too, and waits on.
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
                    $refused = ''
                    try {
                        try {
                            Write-Verbose ([string](& (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $name -Minutes ([Math]::Min(480, $RunTimeoutMinutes + 20)) -Reason "$LeaseReasonPrefix $runId"))
                            $script:leaseTaken = $true
                        }
                        catch { $refused = $_.Exception.Message }
                        if (-not $refused) {
                            Register-TestbedStart -Start $start -Run $runId -VmName $name -VmProcessors ([int]$processors[$name])
                            $script:gateStart = $start
                        }
                    }
                    finally { Exit-TestbedStart $start }
                    if ($refused) { $held.Dispose(); $why.Add($refused); continue }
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
# the lock and the lease: the dead run's, which it takes over. A VM that somebody has leased since stays as it is.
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
    $janitorLeased = $false
    try {
        [ordered]@{ runId = "janitor for $JanitorRunId"; pid = $PID; processStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds(); ref = '-'; sha = '-'; repo = '-'; startedLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') } |
            ConvertTo-Json | Set-Content -LiteralPath $ownerPath -Encoding UTF8
        & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $BuildVmName -Minutes 30 -Reason "$LeaseReasonPrefix $JanitorRunId" | Out-Null
        $janitorLeased = $true
        $vm = Get-BuildVm
        $checkpoint = Get-BaseCheckpoint
        $state = Wait-VmSettled 120
        if ($state -eq 'Saved' -or $state -eq 'Off') { Write-JanitorLine "the VM is already $state - nothing to put back" }
        else {
            $final = Restore-BaseAndSave
            Write-JanitorLine "restored '$BaseCheckpointName' over the dead run's VM, $BuildVmName ($state); it is now $final"
        }
        Write-History "janitor $JanitorRunId  its caller stopped part-way; the janitor put the VM back"
    }
    catch { Write-JanitorLine "FAILED: $($_.Exception.Message)" }
    finally {
        if ($janitorLeased) {
            try { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $JanitorRunId" | Out-Null; Write-JanitorLine 'released the lease' }
            catch { Write-JanitorLine "could not release the lease: $($_.Exception.Message)" }
        }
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
$earlierCopies = Clear-EarlierRunCopies -Repo $repo -RunsRoot (Get-RunRoots $repo) -Except $runDir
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
# What is amiss with the VM once the run is over, for the summary's first line.
$notAtRest = ''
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
                else { $notAtRest = "$BuildVmName is $final and not saved"; Say "VM: restored '$BaseCheckpointName' again, but it is $final and not saved" }
            }
            catch { $notAtRest = "$BuildVmName was not put back on '$BaseCheckpointName'"; Say "VM: could not restore '$BaseCheckpointName' after the run: $($_.Exception.Message). The next run restores it before it starts." }
        }
    }
    Measure-Phase 'revert' $t0

    if ($leaseTaken) {
        try { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $runId" | Out-Null }
        catch { Say "lease: could not release it ($($_.Exception.Message))" }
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
if ($null -ne $guestRecord) { $selfTests = @($guestRecord.selfTests); $zonePass = $guestRecord.zonePass }
$selfTestsFailed = @($selfTests | Where-Object { -not $_.passed }).Count
$noSelfTestFor = @()
if (-not $SkipSelfTests) { $noSelfTestFor = @(Get-UnmatchedPatterns $SelfTestInclude @($selfTests | ForEach-Object { [string]$_.path })) }
$hostVerdict = Get-HostVerdict -GuestVerdict $guestVerdict -InfraError $infraError -Trx $trx -SuiteRequested (-not $SkipSuite) -SelfTestsRun $selfTests.Count -SelfTestsFailed $selfTestsFailed -ZonePassRequested $zonePassRequested -ZonePass $zonePass -ZoneTrx $zoneTrx -TrxFaults $trxFaults -NoSelfTestFor $noSelfTestFor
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
# The commit was tested all the same, and the next run restores the checkpoint before it starts: no part of the verdict.
if ($notAtRest) { $headline += " - BUT $($notAtRest): save it by hand" }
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
else { $lines.Add(("self-tests {0} run: {1} passed, {2} failed" -f $selfTests.Count, ($selfTests.Count - $selfTestsFailed), $selfTestsFailed)) }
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
$trxShown = @(Get-SuiteTrxFiles $requestFilter | ForEach-Object { "vm\trx\$_" }) -join ' and '
if ($null -ne $trx) {
    Add-TestList -Lines $lines -Title 'FAILED TESTS' -Tests @($trx.Failed) -TrxFile $trxShown
    Add-TestList -Lines $lines -Title 'SKIPPED TESTS' -Tests @($trx.Skipped) -TrxFile $trxShown
}
if ($null -ne $zoneTrx) {
    $inZone = "IN THE ZONE PASS, IN $($ZonePassTimeZone.ToUpperInvariant())"
    Add-TestList -Lines $lines -Title "FAILED $inZone" -Tests @($zoneTrx.Failed) -TrxFile 'vm\trx\zone.trx'
    Add-TestList -Lines $lines -Title "SKIPPED $inZone" -Tests @($zoneTrx.Skipped) -TrxFile 'vm\trx\zone.trx'
}
if ($selfTestsFailed -gt 0) {
    $lines.Add('')
    $lines.Add('FAILED SELF-TESTS')
    foreach ($s in @($selfTests | Where-Object { -not $_.passed })) { $lines.Add("  $($s.path) - exit $($s.exitCode)$(if ($s.timedOut) { ', timed out' }) - $($s.lastLine)"); $lines.Add("      log: vm\$($s.log.Replace('/', '\'))") }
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
$summary = New-RunSummary -RunId $runId -Verdict $hostVerdict -Revision ([ordered]@{ ref = $Ref; sha = $sha; subject = $subject; repo = $repo; uncommittedLeftOut = $dirtyCount }) -Filter $summaryFilter -Trx $trx -SelfTests $selfTests -SelfTestsNarrowed ($SelfTestInclude.Count -gt 0) -GuestVerdict $guestVerdict -HostError $infraError -BuildErrors $buildErrors -PackagesStaged $packagesStaged -Timings $timings -GuestPhases $guestPhases -Results $runDir -Vm $BuildVmName -ZonePassRequested $zonePassRequested -ZonePass $zonePass -ZoneTrx $zoneTrx -PersonalData $personalData.State
$summary['disk'] = New-RunCopyRecord $ownCopies $earlierCopies
($summary | ConvertTo-Json -Depth 6) | Set-Content -LiteralPath (Join-Path $runDir 'summary.json') -Encoding UTF8
Write-History ("end    $runId  $($hostVerdict.Verdict)  $(Format-Seconds $timings['total'])  $BuildVmName")

Write-Host ''
foreach ($l in $lines) { Write-Host $l }
$runLock.Dispose()
exit $exitCode
