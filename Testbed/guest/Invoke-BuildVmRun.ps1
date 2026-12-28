#Requires -Version 5.1
<#
.SYNOPSIS
    ONE RUN ON THE BUILD VM: expands a staged revision, restores it from the offline feed, builds
    it, runs the non-live suite into a TRX file, runs its zone-sensitive tests again in a second
    time zone, runs every script self-test, and leaves all of it in one results directory for the
    host to fetch. Runs on OAI-BUILD and nowhere else.

.DESCRIPTION
    RUN ON OAI-BUILD ONLY, and normally only by Testbed/host/Invoke-TestsOnBuildVm.ps1, which copies
    this file in for every run together with a request file, starts it, follows its log and fetches
    what it leaves. Windows PowerShell 5.1: no ternary, no ??, ASCII only.

    WHY THIS EXISTS (Q94, Q102, 2026-10-03). The maintainer's workstation runs no test any more
    except the Exchange-only read-only live tests. The non-live suite and the script self-tests run
    here instead: on a VM with no Office, no mailbox, no network and no state carried from one run
    to the next, because the host restores the same checkpoint before every run and again after it.
    Everything this script writes therefore disappears with the run, and it has no -Execute: a run
    IS the action, on a machine that exists for nothing else.

    WHAT ONE RUN DOES, in order. Every program it starts writes to a file, never to a pipe, and has
    a time limit; a program that outlives its limit is stopped with its whole process tree, so the
    run always ends and always leaves a run.json saying how far it got.

      1. EXPAND <RunRoot>\Source.zip - a `git archive` of one commit, made on the host - into
         <RunRoot>\src. Never the working tree of anything: the host refuses to test what is not a
         commit, so a result always names a revision somebody can check out.
      2. RESTORE it from the offline folder feed only, through a NuGet configuration that clears
         every other source and fallback folder. The VM has no network, and a restore that tried
         nuget.org would fail as a timeout naming the network rather than the package. A package
         the feed lacks, or holds only in another version than the revision asks for, is reported by
         id as PACKAGES-MISSING (exit 20): the host then stages that revision's packages from its own
         restore and runs this again. Since 2026-12-28 the host brings the feed up to the revision's
         packages before this starts, so that is the exception.
      3. BUILD the test project and everything it references, Release, no restore, no MSBuild node
         reuse - a VM that is about to be reverted gains nothing from idle workers.
      4. TEST: `dotnet test --no-build` with the filter `Category!=Live`, ANDed in CODE with whatever
         narrower filter the request carries - a request cannot remove it - into results\trx\suite.trx,
         with a hang timeout so one wedged test ends the run with its name instead of a silence. With no
         filter in the request it is two such runs side by side (2026-12-28): the tests of the namespace
         T3, into results\trx\t3\suite-t3.trx, and all others (Get-SuiteHalves).
      4b. THE ZONE PASS (Q144), when the request names a zone and the suite ran to its end: the VM is
         switched to that zone, a new process is asked which zone it sees, the tests marked
         `TimeZone=Machine` run again the same way into results\trx\zone.trx, and the VM is put back
         in the zone it started in - in a finally, checked the same way. Last of all, with nothing beside
         it: the zone is the machine's.
         The suite runs in UTC (Q126 (a)), where the machine's zone and UTC are one zone; the marked
         tests are the ones that can read the machine's zone, and T1/TimeZoneMarkerTests fails one
         that is not marked.
      4a. THE PRIVATE LIST OF PERSONAL DATA (Q196 (c)): when the host staged one beside the run, it is
         moved into the gitignored .work\personal-data\ of the self-tests' tree, where
         Tools/Checks/check-personal-data.ps1 reads it, and removed again after the self-tests. It is
         never in the results directory, so never zipped or fetched, and the host reverts the VM. run.json
         says whether it was placed; nothing prints its contents.
      5. SELF-TESTS: every script under Testbed\ and Tools\ that declares a [switch] $SelfTest is run
         with -SelfTest alone, in Windows PowerShell 5.1, one process each, output to a file, time
         limited. Found by the syntax tree, not by a list, so a new self-test is run the day it lands;
         the only ones skipped are named in $SelfTestExclusions below, each with its reason. They run
         beside the suite (2026-12-28), one after another, below normal priority and in <RunRoot>\src-selftests,
         a second copy of the same archive, so that neither sees a file the other made. Those that need the
         machine to themselves ($SelfTestsAlone) wait until the suite has ended.
      6. RECORD run.json - the verdict, every phase's exit code and duration, the machine's facts -
         and zip the results directory. done.txt, written last, is the completion signal.

    THE VERDICTS, and the exit code each carries:
        PASS              0   built, every selected test passed, every self-test passed
        FAIL              1   built, and a test or a self-test failed
        PACKAGES-MISSING 20   the offline feed lacks a package this revision needs (listed in run.json)
        RESTORE-FAILED   21   the restore failed for any other reason
        BUILD-FAILED     30   the revision does not build
        SUITE-BROKEN     40   dotnet test timed out, crashed, or left no TRX file - in the suite or the
                              zone pass - or the zone pass could not switch the VM's zone or put it back
        REFUSED           2   the guard, or a request this script will not run
    The HOST decides the final verdict from the TRX file, not from these exit codes alone: a run
    whose filter selected nothing passes here and fails there.

    THE GUARD, AND WHY IT IS STRICTER THAN THE OTHER GUEST SCRIPTS'. Assert-TestbedGuestLocal below
    requires the autologon account AND the computer name OAI-BUILD exactly - not merely an OAI-
    prefix. This builds and executes test code; on the maintainer's workstation that is precisely
    what Q94 moved off it, and on the two Outlook guests it is not what they are for. Both axes
    must hold, and the only way past either is to name the value you mean.

    WHAT IT DOES NOT DO. It never starts Outlook, creates a COM object, touches a profile, a store
    or a mail item, or sets the live tier's opt-in; the VM has no Office for any of that to reach,
    and Category!=Live is not removable. It never writes outside <RunRoot> and the offline feed,
    and changes no setting of the machine but its time zone, for the zone pass, which it sets back;
    the host reverts the VM afterwards either way.

.PARAMETER RequestPath
    The request the host wrote: a JSON object with any of filter, configuration, skipSuite,
    skipSelfTests, selfTestInclude (wildcards on repository-relative paths such as
    'Testbed/host/*'), restoreTimeoutMinutes, buildTimeoutMinutes, testTimeoutMinutes,
    hangTimeoutMinutes, selfTestTimeoutSeconds, zonePassTimeZone (a Windows time-zone id; ''
    or absent for no zone pass) and packagesFresh (the feed holds packages staged for this very
    revision), plus a revision object recorded as given.
    A file rather than parameters because a test filter is made of &, |, ( and ", and a file is
    the one route that carries it unchanged. Defaults to <RunRoot>\request.json.

.PARAMETER RunRoot
    The run's directory on the VM. Everything this script writes is under it, except the
    packages a restore extracts into the user's NuGet folder.

.PARAMETER OfflineFeed
    The folder feed staged on the VM by Testbed/host/Publish-LiveTierPayload.ps1.

.PARAMETER ExpectedUser
    Accounts this script may run as. The default is the guard; do not widen it.

.PARAMETER ExpectedComputerName
    The one computer this script may run on. The default is the guard; do not widen it.

.PARAMETER SelfTest
    Pure. Checks the filter composition, the request reader, the missing-package parser, the
    self-test discovery, the zone pass's decisions and the verdict table against synthetic inputs,
    and that the zone pass sets the zone back in a finally. Runs anywhere - it is ahead of the
    guard - and reads nothing but this file.

.EXAMPLE
    # On OAI-BUILD, as the host runner does it:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\OutlookAI-Q5\run\Invoke-BuildVmRun.ps1 -RequestPath C:\OutlookAI-Q5\run\request.json

.EXAMPLE
    powershell.exe -NoProfile -File Testbed\guest\Invoke-BuildVmRun.ps1 -SelfTest
#>
[CmdletBinding()]
param(
    [string]   $RequestPath,
    [string]   $RunRoot = 'C:\OutlookAI-Q5\run',
    [string]   $OfflineFeed = 'C:\OutlookAI-Q5\nuget-offline',
    [string]   $TestProject = 'McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj',
    [string]   $DotnetRoot = 'C:\Program Files\dotnet',
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerName = 'OAI-BUILD',
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------------------------
# The fixed parts of a run, in one place.
# ---------------------------------------------------------------------------------------------

# The filter half no request can remove. A live test needs a mailbox; this VM has none, and the
# live tier's own opt-in is never set here either - three locks, of which this is the first.
$LiveExclusion = 'Category!=Live'

# The zone pass's marker (Q144, decided by the maintainer 2026-10-11): the tests that can read the
# machine's time zone, which run a second time with the VM in the zone the request names.
# McpServer/OutlookAI.McpServer.Tests/T1/MachineZoneReads.cs defines it, and T1/TimeZoneMarkerTests
# reads this line to hold the two equal.
$ZonePassMarker = 'TimeZone=Machine'

# Self-tests that cannot run on this VM, by repository-relative path, each with its reason. Every
# other script that declares -SelfTest is run. An entry whose script no longer declares -SelfTest,
# or no longer exists, is reported, so the list cannot outlive its reasons silently.
$SelfTestExclusions = @(
)

# Self-tests that need the machine to themselves, by repository-relative path, each with its reason: they run once
# the suite has ended. The others run beside it.
$SelfTestsAlone = @(
    [pscustomobject]@{ Path = 'Testbed/host/Set-TestbedPause.ps1'; Why = 'it measures how busy this machine is, and fills every processor to do so' }
)

# The verdicts and their exit codes - see the banner.
$Verdicts = [ordered]@{
    'PASS'             = 0
    'FAIL'             = 1
    'REFUSED'          = 2
    'PACKAGES-MISSING' = 20
    'RESTORE-FAILED'   = 21
    'BUILD-FAILED'     = 30
    'SUITE-BROKEN'     = 40
}

# ---------------------------------------------------------------------------------------------
# PURE DECISIONS. No file, no process, no machine state - so -SelfTest can pin every one of them.
# ---------------------------------------------------------------------------------------------

# The filter dotnet test is given: Category!=Live, and the request's own filter in parentheses so
# its | cannot escape the AND. An empty request filter is the whole non-live suite.
function Get-SuiteFilter {
    param([string] $RequestFilter)
    if ([string]::IsNullOrWhiteSpace($RequestFilter)) { return $LiveExclusion }
    return ($LiveExclusion + '&(' + $RequestFilter.Trim() + ')')
}

# THE SUITE'S TWO HALVES (2026-12-28), run side by side: the tests of one namespace, which drive a server of
# their own and wait on it for most of their time, and all the others. They used one of this VM's four
# processors between them while they ran one after another. The two filters are one condition and its opposite, so
# every test of the suite is in exactly one half, one added tomorrow or in no namespace at all included. Each half
# is a test run of its own, in its own process, with its own TRX file, and a half without one breaks the run. A
# request's filter keeps the suite in one piece: its tests are few, and may lie in one half.
$SuiteHalfCondition = 'FullyQualifiedName{0}~OutlookAI.McpServer.Tests.T3.'
function Get-SuiteHalves {
    param([string] $RequestFilter)
    $filter = Get-SuiteFilter $RequestFilter
    if (-not [string]::IsNullOrWhiteSpace($RequestFilter)) { return @([pscustomobject]@{ Name = 'test'; Filter = $filter; Trx = 'suite.trx' }) }
    return @(
        [pscustomobject]@{ Name = 'test'; Filter = ($filter + '&' + ($SuiteHalfCondition -f '!')); Trx = 'suite.trx' }
        [pscustomobject]@{ Name = 'test-t3'; Filter = ($filter + '&' + ($SuiteHalfCondition -f '')); Trx = 't3\suite-t3.trx' }
    )
}

# What one half came to. A half that ended without a TRX file is broken whatever its exit code says: dotnet test
# exits 0 when no test matched, and neither half of the suite is ever empty.
function Get-SuiteHalfState {
    param([bool] $TimedOut, [bool] $TrxPresent, [object] $ExitCode)
    if ($TimedOut -or -not $TrxPresent) { return 'broken' }
    if ($ExitCode -eq 0) { return 'passed' }
    return 'failed'
}

# What the suite came to: the worst of its halves. No half at all is no suite that passed.
function Get-SuiteState {
    param([string[]] $States)
    $all = @($States | Where-Object { $_ })
    if ($all.Count -eq 0 -or $all -contains 'broken') { return 'broken' }
    foreach ($s in $all) { if ($s -ne 'passed') { return 'failed' } }
    return 'passed'
}

# Why a script's self-test needs the machine to itself, or ''.
function Get-AloneReason {
    param([string] $RelativePath)
    foreach ($e in $SelfTestsAlone) { if ($e.Path -eq $RelativePath) { return $e.Why } }
    return ''
}

# The arguments of one dotnet test run over the built revision - the suite's, and the zone pass's.
function Get-TestArguments {
    param([string] $Project, [string] $Configuration, [string] $Filter, [string] $TrxName, [string] $TrxDir, [int] $HangTimeoutMinutes)
    return @('test', $Project, '-c', $Configuration, '--no-build', '--no-restore',
        '--filter', $Filter,
        '--logger', "trx;LogFileName=$TrxName",
        '--results-directory', $TrxDir,
        '--blame-hang-timeout', ("{0}m" -f $HangTimeoutMinutes),
        '--blame-hang-dump-type', 'none')
}

# The line dotnet test ends a run with - "Passed!  - Failed: 0, Passed: 3346, ..." - or ''.
function Get-TestSummaryLine {
    param([string] $Text)
    $summaryLine = ''
    foreach ($line in ($Text -split "`r?`n")) { if ($line -match '(Passed|Failed)!\s+-\s+Failed:') { $summaryLine = $line.Trim() } }
    return $summaryLine
}

# The zone pass's filter: the suite's own, narrowed to the marked tests. A request filter narrows it
# as it narrows the suite, so a run of one class runs that class's marked tests again, or none.
function Get-ZonePassFilter {
    param([string] $RequestFilter)
    return ((Get-SuiteFilter $RequestFilter) + '&' + $ZonePassMarker)
}

# What the zone pass came to, from what each of its steps reported. Pure. 'broken' when the VM did not
# reach the zone or could not be put back - whatever the tests did, the rest of the run would not be
# in the zone it claims - or when the test run timed out or left no TRX file. A clean exit that left
# no TRX file because no test matched is 'none-selected', not broken: a revision from before Q144
# marks no test, and a narrow request filter may select none of the marked ones.
function Get-ZonePassState {
    param(
        [string] $SwitchError,      # '' or why the VM did not reach the zone
        [string] $RestoreError,     # '' or why the VM could not be put back in its own zone
        [object] $ExitCode,         # dotnet test's exit code, or $null when it did not run or was stopped
        [bool]   $TimedOut,
        [bool]   $TrxPresent,
        [bool]   $NoTestMatched     # its log says no test matched the filter
    )
    if ($SwitchError) { return [pscustomobject]@{ State = 'broken'; Why = "the VM did not reach the zone: $SwitchError" } }
    if ($RestoreError) { return [pscustomobject]@{ State = 'broken'; Why = "the VM could not be put back in its own zone, so what ran after it did not run there: $RestoreError" } }
    if ($TimedOut) { return [pscustomobject]@{ State = 'broken'; Why = 'dotnet test did not finish within the time limit' } }
    if (-not $TrxPresent) {
        if ($ExitCode -eq 0 -and $NoTestMatched) { return [pscustomobject]@{ State = 'none-selected'; Why = "no test this run selects is marked $ZonePassMarker" } }
        return [pscustomobject]@{ State = 'broken'; Why = "dotnet test left no TRX file (exit $ExitCode)" }
    }
    if ($ExitCode -eq 0) { return [pscustomobject]@{ State = 'passed'; Why = '' } }
    return [pscustomobject]@{ State = 'failed'; Why = "dotnet test exited $ExitCode" }
}

# A filter this script will not hand to dotnet test, or $null. Not a safety guard - the AND above is
# that - but a filter that cannot be passed through intact would test something nobody asked for.
function Get-FilterRefusal {
    param([string] $RequestFilter)
    if ([string]::IsNullOrWhiteSpace($RequestFilter)) { return $null }
    if ($RequestFilter.Contains('"')) { return 'the filter contains a double quote, which cannot reach dotnet test intact through a command line' }
    $depth = 0
    foreach ($ch in $RequestFilter.ToCharArray()) {
        if ($ch -eq '(') { $depth++ }
        elseif ($ch -eq ')') { $depth--; if ($depth -lt 0) { return 'the filter closes a parenthesis it never opened, which would let part of it escape the Category!=Live AND' } }
    }
    if ($depth -ne 0) { return 'the filter leaves a parenthesis open' }
    return $null
}

# The request, with every value it may carry and its default. Unknown keys are reported, not
# ignored silently: a misspelt key would otherwise run the whole suite while the caller believes
# it asked for less.
function Read-RunRequest {
    param([string] $Json)
    $defaults = [ordered]@{
        filter                 = ''
        configuration          = 'Release'
        skipSuite              = $false
        skipSelfTests          = $false
        selfTestInclude        = @()
        restoreTimeoutMinutes  = 10
        buildTimeoutMinutes    = 20
        testTimeoutMinutes     = 40
        hangTimeoutMinutes     = 15
        selfTestTimeoutSeconds = 300
        zonePassTimeZone       = ''
        packagesFresh          = $false
        revision               = $null
    }
    $request = [ordered]@{}
    foreach ($k in $defaults.Keys) { $request[$k] = $defaults[$k] }
    $unknown = @()
    if (-not [string]::IsNullOrWhiteSpace($Json)) {
        $parsed = $Json | ConvertFrom-Json
        foreach ($p in $parsed.PSObject.Properties) {
            if ($request.Contains($p.Name)) { $request[$p.Name] = $p.Value }
            else { $unknown += $p.Name }
        }
    }
    if (@('Release', 'Debug') -cnotcontains [string]$request['configuration']) { throw "configuration '$($request['configuration'])' is not Release or Debug." }
    foreach ($k in @('restoreTimeoutMinutes', 'buildTimeoutMinutes', 'testTimeoutMinutes', 'hangTimeoutMinutes', 'selfTestTimeoutSeconds')) {
        $v = 0
        if (-not [int]::TryParse([string]$request[$k], [ref] $v) -or $v -lt 1) { throw "$k must be a positive whole number; got '$($request[$k])'." }
        $request[$k] = $v
    }
    $request['skipSuite'] = [bool]$request['skipSuite']
    $request['skipSelfTests'] = [bool]$request['skipSelfTests']
    $request['packagesFresh'] = [bool]$request['packagesFresh']
    $request['selfTestInclude'] = @($request['selfTestInclude'] | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Replace('\', '/') })
    $request['filter'] = [string]$request['filter']
    # A Windows time-zone id - 'W. Europe Standard Time', 'UTC', 'Pacific Standard Time (Mexico)' -
    # or '' for no zone pass. Anything else is refused rather than handed to Set-TimeZone.
    $request['zonePassTimeZone'] = ([string]$request['zonePassTimeZone']).Trim()
    if ($request['zonePassTimeZone'] -and $request['zonePassTimeZone'] -notmatch '^[A-Za-z0-9 .()+-]{1,64}$') { throw "zonePassTimeZone '$($request['zonePassTimeZone'])' is not a Windows time-zone id." }
    return [pscustomobject]@{ Request = $request; Unknown = $unknown }
}

# Package ids a restore log says the feed lacks: NU1101 (no such id), NU1102 (no such version),
# NU1103 (only a prerelease). Each names the package the same way.
function Get-MissingPackages {
    param([string] $RestoreLog)
    $ids = @()
    foreach ($m in [regex]::Matches([string]$RestoreLog, 'NU110[123]:\s+Unable to find package\s+([A-Za-z0-9_.\-]+?)(?:\.\s|\s+with version|\s*$)')) {
        $ids += $m.Groups[1].Value
    }
    return @($ids | Sort-Object -Unique)
}

# Packages a restore took in another version than a project asks for, because the feed has only that: NU1603,
# which is a warning, so the restore succeeds and the suite would run on something the revision does not name.
# "NU1603: A depends on B (>= 1.2.0) but B 1.2.0 was not found. An approximate best match of B 1.3.0 was resolved."
# (Newer SDKs end it "B 1.3.0 was resolved instead.") The ids, so the host can stage the revision's own.
function Get-ApproximatedPackages {
    param([string] $RestoreLog)
    $ids = @()
    foreach ($m in [regex]::Matches([string]$RestoreLog, 'NU1603:[^\r\n]*?\bbut\s+''?([A-Za-z0-9_.\-]+?)''?\s+\S+\s+was not found')) { $ids += $m.Groups[1].Value }
    return @($ids | Sort-Object -Unique)
}

# Whether a script's own param() block declares a [switch] $SelfTest. Read from the syntax tree, so
# a comment or a string mentioning -SelfTest does not count, and a script that does not parse is
# reported rather than run.
function Test-DeclaresSelfTest {
    param([string] $ScriptText)
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput($ScriptText, [ref] $null, [ref] $errors)
    if (@($errors).Count -gt 0) { return 'unparseable' }
    if ($null -eq $ast.ParamBlock) { return 'no' }
    foreach ($p in $ast.ParamBlock.Parameters) {
        if ($p.Name.VariablePath.UserPath -ne 'SelfTest') { continue }
        foreach ($a in $p.Attributes) {
            if ($a -is [System.Management.Automation.Language.TypeConstraintAst] -and $a.TypeName.Name -match '^(?:System\.Management\.Automation\.)?SwitchParameter$|^switch$') { return 'yes' }
        }
    }
    return 'no'
}

# Whether a repository-relative path is selected by the request's include list. Wildcards compare
# ordinally on forward-slash paths; an empty list selects everything. -like is right HERE because
# these are path patterns the caller typed as patterns - none of them holds a bracket - and the
# README's warning about -like is about literal bracketed text.
function Test-SelfTestSelected {
    param([string] $RelativePath, [string[]] $Include)
    $includeList = @($Include | Where-Object { $_ })
    if ($includeList.Count -eq 0) { return $true }
    foreach ($pattern in $includeList) {
        if ($RelativePath -like $pattern) { return $true }
    }
    return $false
}

# The run's verdict from what each phase reported. Pure: the phases decide, in the order they ran.
# The zone pass counts as the suite does: broken is SUITE-BROKEN, a failing test is FAIL.
function Get-RunVerdict {
    param(
        [string] $Restore,      # 'ok' | 'missing' | 'failed' | 'skipped'
        [string] $Build,        # 'ok' | 'failed' | 'skipped'
        [string] $Suite,        # 'passed' | 'failed' | 'broken' | 'skipped'
        [int]    $SelfTestsFailed,
        [string] $ZonePass = 'skipped'   # Get-ZonePassState's State, or 'skipped'
    )
    if ($Restore -eq 'missing') { return 'PACKAGES-MISSING' }
    if ($Restore -eq 'failed') { return 'RESTORE-FAILED' }
    if ($Build -eq 'failed') { return 'BUILD-FAILED' }
    if ($Suite -eq 'broken' -or $ZonePass -eq 'broken') { return 'SUITE-BROKEN' }
    if ($Suite -eq 'failed' -or $ZonePass -eq 'failed' -or $SelfTestsFailed -gt 0) { return 'FAIL' }
    return 'PASS'
}

# travels-alone: Testbed/host/Invoke-TestsOnBuildVm.ps1 copies this one script into the build VM, beside the run's request.
# The shared assertions (Q232 (1)) below are copies of ScriptHelpers.ps1's that Tools/Checks/check-powershell-51.ps1
# check 4 holds identical, so that the self-test reads nothing but this file. Change ScriptHelpers.ps1 first, then
# copy the change here.
function ConvertTo-SelfTestText {
    param($Value)

    if ($null -eq $Value) { return '<null>' }
    if ($Value -is [System.Array]) {
        $parts = @()
        foreach ($item in $Value) { $parts += (ConvertTo-SelfTestText $item) }
        return '[' + ($parts -join ', ') + ']'
    }
    return [string] $Value
}

function Get-SelfTestUnreadableType {
    param($Value)

    if ($null -eq $Value -or $Value -is [string]) { return $null }
    if ($Value -is [System.Array]) {
        foreach ($item in $Value) {
            $type = Get-SelfTestUnreadableType $item
            if ($null -ne $type) { return $type }
        }
        return $null
    }
    if ($Value -is [System.Collections.IEnumerable]) { return $Value.GetType().ToString() }
    return $null
}

function Test-SelfTestSame {
    param($Expected, $Actual)

    if ($null -eq $Expected -or $null -eq $Actual) { return ($null -eq $Expected -and $null -eq $Actual) }
    $expectedIsArray = $Expected -is [System.Array]
    $actualIsArray = $Actual -is [System.Array]
    if ($expectedIsArray -or $actualIsArray) {
        if (-not ($expectedIsArray -and $actualIsArray) -or $Expected.Length -ne $Actual.Length) { return $false }
        for ($i = 0; $i -lt $Expected.Length; $i++) {
            if (-not (Test-SelfTestSame $Expected[$i] $Actual[$i])) { return $false }
        }
        return $true
    }
    return [string]::Equals([string] $Expected, [string] $Actual, [System.StringComparison]::Ordinal)
}

function Get-SelfTestMismatch {
    param($Expected, $Actual)

    $type = Get-SelfTestUnreadableType $Expected
    if ($null -ne $type) { return "the expected value holds a $type, whose text does not show what it holds: compare its items, or its count" }
    $type = Get-SelfTestUnreadableType $Actual
    if ($null -ne $type) { return "the actual value holds a $type, whose text does not show what it holds: compare its items, or its count" }
    if (Test-SelfTestSame $Expected $Actual) { return $null }

    $expectedText = ConvertTo-SelfTestText $Expected
    $actualText = ConvertTo-SelfTestText $Actual
    if ($expectedText -eq '') { $expectedText = "''" }
    if ($actualText -eq '') { $actualText = "''" }
    $mismatch = "expected $expectedText, got $actualText"
    if ([string]::Equals($expectedText, $actualText, [System.StringComparison]::Ordinal)) {
        $mismatch += ' - written alike, but not the same value: $null, a string and an array never are, and an array is compared item by item'
    }
    return $mismatch
}

function Start-SelfTest {
    $script:SelfTestChecks = 0
    $script:SelfTestFailures = @()
}

function Write-SelfTestResult {
    param([string] $What, $Mismatch)

    $script:SelfTestChecks++
    if ($null -eq $Mismatch) {
        Write-Host ('  OK   {0}' -f $What)
        return
    }
    $script:SelfTestFailures += "$What : $Mismatch"
    Write-Host ('  FAIL {0} - {1}' -f $What, $Mismatch)
}

function Assert-SelfTestEqual {
    param([string] $What, $Expected, $Actual)
    Write-SelfTestResult $What (Get-SelfTestMismatch $Expected $Actual)
}

function Complete-SelfTest {
    param([string] $Note)

    $failures = @()
    if ($null -ne $script:SelfTestFailures) { $failures = @($script:SelfTestFailures) }
    $checks = 0
    if ($null -ne $script:SelfTestChecks) { $checks = [int] $script:SelfTestChecks }
    if ($null -eq $script:SelfTestChecks) { $failures += 'the self-test never started its tally (Start-SelfTest)' }
    elseif ($checks -eq 0) { $failures += 'no assertion ran' }

    $line = '{0} assertion(s), {1} failure(s)' -f $checks, $failures.Count
    if ($Note) { $line += '; ' + $Note }
    Write-Host ''
    Write-Host ($line + '.')
    foreach ($failure in $failures) { Write-Host ('  FAILED: {0}' -f $failure) }
    if ($failures.Count -gt 0) { return 1 }
    return 0
}

function Invoke-SelfTest {
    Start-SelfTest

    Write-Host "Invoke-BuildVmRun.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Pure: no file, no process, no machine state."
    Write-Host ''
    Write-Host '== the filter =='
    Assert-SelfTestEqual 'no request filter is the whole non-live suite' 'Category!=Live' (Get-SuiteFilter '')
    Assert-SelfTestEqual 'whitespace is no filter' 'Category!=Live' (Get-SuiteFilter '   ')
    Assert-SelfTestEqual 'a request filter is ANDed in parentheses' 'Category!=Live&(FullyQualifiedName~T1.Foo)' (Get-SuiteFilter 'FullyQualifiedName~T1.Foo')
    Assert-SelfTestEqual 'an OR in the request stays inside the parentheses' 'Category!=Live&(FullyQualifiedName~A|FullyQualifiedName~B)' (Get-SuiteFilter 'FullyQualifiedName~A|FullyQualifiedName~B')
    Assert-SelfTestEqual 'asking for the live tier still carries the exclusion, so it selects nothing' 'Category!=Live&(Category=Live)' (Get-SuiteFilter 'Category=Live')
    Assert-SelfTestEqual 'a balanced filter is accepted' '' ([string](Get-FilterRefusal '(A|B)&C'))
    Assert-SelfTestEqual 'a stray closing parenthesis is refused - it would let the rest escape the AND' $true ([bool](Get-FilterRefusal 'A)|(Category=Live'))
    Assert-SelfTestEqual 'an unclosed parenthesis is refused' $true ([bool](Get-FilterRefusal '(A|B'))
    Assert-SelfTestEqual 'a double quote is refused' $true ([bool](Get-FilterRefusal 'Name="x"'))
    Assert-SelfTestEqual 'no filter is not refused' '' ([string](Get-FilterRefusal ''))

    Write-Host ''
    Write-Host '== the suite in two halves, side by side (2026-12-28) =='
    $halves = @(Get-SuiteHalves '')
    Assert-SelfTestEqual 'the whole suite is two halves' 2 $halves.Count
    Assert-SelfTestEqual 'their filters are one condition and its opposite, so each test is in exactly one' @('Category!=Live&FullyQualifiedName!~OutlookAI.McpServer.Tests.T3.', 'Category!=Live&FullyQualifiedName~OutlookAI.McpServer.Tests.T3.') @($halves | ForEach-Object { $_.Filter })
    Assert-SelfTestEqual 'and differ in nothing else' $halves[1].Filter $halves[0].Filter.Replace('FullyQualifiedName!~', 'FullyQualifiedName~')
    Assert-SelfTestEqual 'each writes a TRX file and a log of its own, in a folder of its own' @('suite.trx', 't3\suite-t3.trx', 'test', 'test-t3') @($halves[0].Trx, $halves[1].Trx, $halves[0].Name, $halves[1].Name)
    $one = @(Get-SuiteHalves 'FullyQualifiedName~T3.Foo')
    Assert-SelfTestEqual 'a request''s filter keeps the suite in one piece, into the same file as ever' '1|Category!=Live&(FullyQualifiedName~T3.Foo)|suite.trx' ('{0}|{1}|{2}' -f $one.Count, $one[0].Filter, $one[0].Trx)
    Assert-SelfTestEqual 'a half that ran green passed, one with a failing test failed' 'passed|failed' ('{0}|{1}' -f (Get-SuiteHalfState $false $true 0), (Get-SuiteHalfState $false $true 1))
    Assert-SelfTestEqual 'one that timed out, or left no TRX file - even with exit 0, as when no test matched - is broken' 'broken|broken|broken' ('{0}|{1}|{2}' -f (Get-SuiteHalfState $true $true $null), (Get-SuiteHalfState $false $false 1), (Get-SuiteHalfState $false $false 0))
    Assert-SelfTestEqual 'the suite passed only when every half did' 'passed|failed|failed|broken|broken|broken' ('{0}|{1}|{2}|{3}|{4}|{5}' -f (Get-SuiteState @('passed', 'passed')), (Get-SuiteState @('passed', 'failed')), (Get-SuiteState @('failed', 'passed')), (Get-SuiteState @('failed', 'broken')), (Get-SuiteState @('broken', 'passed')), (Get-SuiteState @()))
    Assert-SelfTestEqual 'the self-test that fills the processors waits for the suite to end, and another does not' 'True|' ('{0}|{1}' -f [bool](Get-AloneReason 'Testbed/host/Set-TestbedPause.ps1'), (Get-AloneReason 'Testbed/host/Restart-Guest.ps1'))
    $lines = [System.IO.File]::ReadAllText($PSCommandPath)
    $begun = $lines.IndexOf("`$halvesRunning += [pscust" + 'omobject]')
    $beside = $lines.IndexOf('Invoke-SelfTestScripts $selfTests' + 'Beside')
    $awaited = $lines.IndexOf('$test = Wait-LoggedStep $running' + '.Step')
    $alone = $lines.IndexOf('Invoke-SelfTestScripts $selfTests' + 'Waiting $false')
    $zoned = $lines.IndexOf('Set-TimeZone -Id ' + '$zone')
    Assert-SelfTestEqual 'the halves start, the self-tests run beside them, both halves are awaited, the ones that need the machine follow, and the zone changes last' $true ($begun -gt 0 -and $beside -gt $begun -and $awaited -gt $beside -and $alone -gt $awaited -and $zoned -gt $alone)
    Assert-SelfTestEqual 'the self-tests have a tree of their own: nothing of the suite''s is under it' $true ($lines.Contains("`$SelfTestRoot = Join-Path `$RunRoot 'src-self" + "tests'") -and $lines.Contains('ExtractToDirectory($SourceZip, $SelfTest' + 'Root)') -and $lines.Contains('-WorkingDirectory $SelfTest' + 'Root'))

    Write-Host ''
    Write-Host '== the request =='
    $r = Read-RunRequest ''
    Assert-SelfTestEqual 'an empty request gets every default: Release' 'Release' $r.Request['configuration']
    Assert-SelfTestEqual 'and the 40-minute suite limit' 40 $r.Request['testTimeoutMinutes']
    Assert-SelfTestEqual 'and no unknown key' 0 @($r.Unknown).Count
    $r = Read-RunRequest '{"filter":"FullyQualifiedName~X","skipSelfTests":true,"selfTestInclude":["Testbed\\host\\*"],"revision":{"sha":"abc"},"filtr":"oops"}'
    Assert-SelfTestEqual 'the filter is read' 'FullyQualifiedName~X' $r.Request['filter']
    Assert-SelfTestEqual 'a boolean is read' $true $r.Request['skipSelfTests']
    Assert-SelfTestEqual 'an include pattern is turned to forward slashes' 'Testbed/host/*' (@($r.Request['selfTestInclude'])[0])
    Assert-SelfTestEqual 'a misspelt key is reported, not ignored' 'filtr' (@($r.Unknown) -join ',')
    $threw = $false
    try { [void](Read-RunRequest '{"configuration":"Retail"}') } catch { $threw = $true }
    Assert-SelfTestEqual 'an unknown configuration is refused' $true $threw
    $threw = $false
    try { [void](Read-RunRequest '{"testTimeoutMinutes":0}') } catch { $threw = $true }
    Assert-SelfTestEqual 'a zero time limit is refused' $true $threw

    Write-Host ''
    Write-Host '== missing packages =='
    $log = @(
        '  Determining projects to restore...'
        'C:\OutlookAI-Q5\run\src\McpServer\X\X.csproj : error NU1101: Unable to find package Contoso.Widgets. No packages exist with this id in source(s): testbed-offline'
        'C:\OutlookAI-Q5\run\src\McpServer\X\X.csproj : error NU1102: Unable to find package xunit with version (>= 2.9.4)'
        'C:\OutlookAI-Q5\run\src\McpServer\Y\Y.csproj : error NU1101: Unable to find package Contoso.Widgets. No packages exist with this id in source(s): testbed-offline'
        'C:\OutlookAI-Q5\run\src\McpServer\Y\Y.csproj : error NU1103: Unable to find package Some.Pre with version (>= 1.0.0)'
    ) -join "`r`n"
    Assert-SelfTestEqual 'NU1101, NU1102 and NU1103 each name their package, once' @('Contoso.Widgets', 'Some.Pre', 'xunit') (Get-MissingPackages $log)
    Assert-SelfTestEqual 'a restore that failed for another reason names none' 0 @(Get-MissingPackages 'error NU1301: Unable to load the service index for source https://api.nuget.org/v3/index.json.').Count
    Assert-SelfTestEqual 'a clean restore names none' 0 @(Get-MissingPackages '  Restored C:\x\x.csproj (in 1,2 sec).').Count

    $approximate = "X.csproj : warning NU1603: Contoso.Tests 1.0.0 depends on Contoso.Widgets (>= 1.2.0) but Contoso.Widgets 1.2.0 was not found. An approximate best match of Contoso.Widgets 1.3.0 was resolved."
    $approximateQuoted = "X.csproj : warning NU1603: 'Contoso.Tests' depends on 'Contoso.Gears' (>= 1.2.0) but 'Contoso.Gears' 1.2.0 was not found. 'Contoso.Gears' 1.3.0 was resolved instead."
    Assert-SelfTestEqual 'a version taken in place of the one asked for (NU1603) names its package, in both wordings' @('Contoso.Gears', 'Contoso.Widgets') (Get-ApproximatedPackages "$approximate`r`n$approximate`r`n$approximateQuoted")
    Assert-SelfTestEqual 'and is no missing package by the other codes, so it has a check of its own' 0 @(Get-MissingPackages $approximate).Count
    Assert-SelfTestEqual 'a clean restore approximates none' 0 @(Get-ApproximatedPackages '  Restored C:\x\x.csproj (in 1,2 sec).').Count
    Assert-SelfTestEqual 'a request says when the packages were staged for this very revision; by default they were not' 'False|True' ('{0}|{1}' -f (Read-RunRequest '').Request['packagesFresh'], (Read-RunRequest '{"packagesFresh":true}').Request['packagesFresh'])

    Write-Host ''
    Write-Host '== which scripts have a self-test =='
    Assert-SelfTestEqual 'a [switch] $SelfTest parameter is found' 'yes' (Test-DeclaresSelfTest "[CmdletBinding()]`nparam([string] `$VMName, [switch] `$SelfTest)`n'body'")
    Assert-SelfTestEqual 'one in a parameter set is found' 'yes' (Test-DeclaresSelfTest "param([Parameter(Mandatory = `$true, ParameterSetName = 'SelfTest')] [switch] `$SelfTest)")
    Assert-SelfTestEqual 'a mention in a comment is not' 'no' (Test-DeclaresSelfTest "# run me with -SelfTest`nparam([string] `$Name)")
    Assert-SelfTestEqual 'a [string] $SelfTest is not a switch' 'no' (Test-DeclaresSelfTest 'param([string] $SelfTest)')
    Assert-SelfTestEqual 'a script with no param() block has none' 'no' (Test-DeclaresSelfTest "'just a body'")
    Assert-SelfTestEqual 'a script that does not parse is reported as such' 'unparseable' (Test-DeclaresSelfTest 'param([switch] $SelfTest')
    Assert-SelfTestEqual 'no include list selects every script' $true (Test-SelfTestSelected 'Testbed/host/Restart-Guest.ps1' @())
    Assert-SelfTestEqual 'an include list selects its matches' $true (Test-SelfTestSelected 'Testbed/host/Restart-Guest.ps1' @('Testbed/host/*'))
    Assert-SelfTestEqual 'and only them' $false (Test-SelfTestSelected 'Tools/Switch-AddInBuild.ps1' @('Testbed/host/*'))
    $thisText = [System.IO.File]::ReadAllText($PSCommandPath)
    Assert-SelfTestEqual 'this script declares its own -SelfTest, so a run tests this file too' 'yes' (Test-DeclaresSelfTest $thisText)

    Write-Host ''
    Write-Host '== the verdict =='
    Assert-SelfTestEqual 'everything ok is PASS' 'PASS' (Get-RunVerdict -Restore ok -Build ok -Suite passed -SelfTestsFailed 0)
    Assert-SelfTestEqual 'a skipped suite with passing self-tests is PASS' 'PASS' (Get-RunVerdict -Restore skipped -Build skipped -Suite skipped -SelfTestsFailed 0)
    Assert-SelfTestEqual 'a failing test is FAIL' 'FAIL' (Get-RunVerdict -Restore ok -Build ok -Suite failed -SelfTestsFailed 0)
    Assert-SelfTestEqual 'a failing self-test is FAIL' 'FAIL' (Get-RunVerdict -Restore ok -Build ok -Suite passed -SelfTestsFailed 1)
    Assert-SelfTestEqual 'a missing package outranks everything after it' 'PACKAGES-MISSING' (Get-RunVerdict -Restore missing -Build skipped -Suite skipped -SelfTestsFailed 3)
    Assert-SelfTestEqual 'a build failure outranks a failing self-test' 'BUILD-FAILED' (Get-RunVerdict -Restore ok -Build failed -Suite skipped -SelfTestsFailed 1)
    Assert-SelfTestEqual 'a broken suite is SUITE-BROKEN, not FAIL' 'SUITE-BROKEN' (Get-RunVerdict -Restore ok -Build ok -Suite broken -SelfTestsFailed 0)
    Assert-SelfTestEqual 'a green suite whose zone pass failed a test is FAIL' 'FAIL' (Get-RunVerdict -Restore ok -Build ok -Suite passed -SelfTestsFailed 0 -ZonePass failed)
    Assert-SelfTestEqual 'a broken zone pass is SUITE-BROKEN, as a broken suite is' 'SUITE-BROKEN' (Get-RunVerdict -Restore ok -Build ok -Suite passed -SelfTestsFailed 0 -ZonePass broken)
    Assert-SelfTestEqual 'a zone pass that selected no test is no failure' 'PASS' (Get-RunVerdict -Restore ok -Build ok -Suite passed -SelfTestsFailed 0 -ZonePass none-selected)
    Assert-SelfTestEqual 'every verdict has an exit code, and PASS alone has 0' 'PASS' (@($Verdicts.Keys | Where-Object { $Verdicts[$_] -eq 0 }) -join ',')

    Write-Host ''
    Write-Host '== the zone pass (Q144) =='
    Assert-SelfTestEqual 'with no request filter it is the suite, narrowed to the marked tests' 'Category!=Live&TimeZone=Machine' (Get-ZonePassFilter '')
    Assert-SelfTestEqual 'a request filter narrows it as it narrows the suite' 'Category!=Live&(FullyQualifiedName~T1.Foo)&TimeZone=Machine' (Get-ZonePassFilter 'FullyQualifiedName~T1.Foo')
    Assert-SelfTestEqual 'a test run is no-build, no-restore, into a named TRX file, with a hang timeout' @('test', 'p.csproj', '-c', 'Release', '--no-build', '--no-restore', '--filter', 'F', '--logger', 'trx;LogFileName=zone.trx', '--results-directory', 'd', '--blame-hang-timeout', '15m', '--blame-hang-dump-type', 'none') (Get-TestArguments -Project 'p.csproj' -Configuration 'Release' -Filter 'F' -TrxName 'zone.trx' -TrxDir 'd' -HangTimeoutMinutes 15)
    Assert-SelfTestEqual 'the line dotnet test ends with is found' 'Passed!  - Failed:     0, Passed:   383, Skipped:     0, Total:   383' (Get-TestSummaryLine "Starting test execution`r`n  Passed!  - Failed:     0, Passed:   383, Skipped:     0, Total:   383`r`n")
    Assert-SelfTestEqual 'a request that names no zone asks for no zone pass' '' ((Read-RunRequest '').Request['zonePassTimeZone'])
    Assert-SelfTestEqual 'a zone the request names is read' 'W. Europe Standard Time' ((Read-RunRequest '{"zonePassTimeZone":"W. Europe Standard Time"}').Request['zonePassTimeZone'])
    $threw = $false
    try { [void](Read-RunRequest '{"zonePassTimeZone":"UTC; Remove-Item C:\\x"}') } catch { $threw = $true }
    Assert-SelfTestEqual 'a zone that is no time-zone id is refused, not handed to Set-TimeZone' $true $threw
    function ZoneState([string] $SwitchError = '', [string] $RestoreError = '', $ExitCode = 0, [bool] $TimedOut = $false, [bool] $TrxPresent = $true, [bool] $NoTestMatched = $false) {
        return (Get-ZonePassState -SwitchError $SwitchError -RestoreError $RestoreError -ExitCode $ExitCode -TimedOut $TimedOut -TrxPresent $TrxPresent -NoTestMatched $NoTestMatched)
    }
    Assert-SelfTestEqual 'reached the zone, ran green, came back: passed' 'passed' (ZoneState).State
    Assert-SelfTestEqual 'a marked test that fails there: failed' 'failed' (ZoneState -ExitCode 1).State
    Assert-SelfTestEqual 'the VM did not reach the zone: broken, saying so' 'broken|True' ('{0}|{1}' -f (ZoneState -SwitchError 'Access is denied').State, (ZoneState -SwitchError 'Access is denied').Why.Contains('did not reach the zone'))
    Assert-SelfTestEqual 'the VM could not be put back: broken, even with every test green' 'broken' (ZoneState -RestoreError 'Access is denied').State
    Assert-SelfTestEqual 'a run that timed out: broken' 'broken' (ZoneState -ExitCode $null -TimedOut $true -TrxPresent $false).State
    Assert-SelfTestEqual 'no TRX file after a clean exit that matched no test: none-selected - a revision before Q144 marks none' 'none-selected' (ZoneState -TrxPresent $false -NoTestMatched $true).State
    Assert-SelfTestEqual 'no TRX file after a clean exit for another reason: broken' 'broken' (ZoneState -TrxPresent $false).State
    Assert-SelfTestEqual 'no TRX file after a crash: broken, whatever the log says' 'broken' (ZoneState -ExitCode 1 -TrxPresent $false -NoTestMatched $true).State

    Write-Host ''
    Write-Host '== the guard is a real one =='
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $guard = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Assert-TestbedGuestLocal' }, $true))
    Assert-SelfTestEqual 'Assert-TestbedGuestLocal is defined once' 1 $guard.Count
    $guardText = ''
    if ($guard.Count -eq 1) { $guardText = $guard[0].Body.Extent.Text }
    Assert-SelfTestEqual 'it reads the account' $true $guardText.Contains('$env:USERNAME')
    Assert-SelfTestEqual 'it reads the computer name' $true $guardText.Contains('$env:COMPUTERNAME')
    Assert-SelfTestEqual 'it throws' $true ($guardText -match '\bthrow\b')
    Assert-SelfTestEqual 'it compares the whole computer name, not a prefix' $true ($guardText.Contains('[string]::Equals(') -and -not $guardText.Contains('StartsWith('))

    Write-Host ''
    Write-Host '== the run log is appended with sharing, so the host can read it while it grows =='
    $say = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Write-RunLog' }, $true))
    Assert-SelfTestEqual 'Write-RunLog is defined once' 1 $say.Count
    $sayText = ''
    $sayAddContent = 0
    if ($say.Count -eq 1) {
        $sayText = $say[0].Body.Extent.Text
        $sayAddContent = @($say[0].Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Add-Content' }, $true)).Count
    }
    Assert-SelfTestEqual 'it appends through a stream opened with FileShare.ReadWrite' $true $sayText.Contains('[System.IO.FileShare]::ReadWrite')
    Assert-SelfTestEqual 'and never through Add-Content, whose handle shuts every reader out (2026-10-03)' 0 $sayAddContent

    Write-Host ''
    Write-Host '== a zip that fails part-way is not left for the host to take for the whole result =='
    $complete = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Complete-Run' }, $true))
    Assert-SelfTestEqual 'Complete-Run is defined once' 1 $complete.Count
    $zipCatch = ''
    if ($complete.Count -eq 1) {
        foreach ($t in @($complete[0].Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $true))) {
            if ($t.Body.Extent.Text.Contains('CreateFromDirectory') -and $t.CatchClauses.Count -gt 0) { $zipCatch = $t.CatchClauses[0].Body.Extent.Text }
        }
    }
    Assert-SelfTestEqual 'the zip''s catch removes the zip it may have left' $true ($zipCatch.Contains('Remove-Item -LiteralPath $ResultsZip'))
    $doneAt = -1
    $zipAt = -1
    if ($complete.Count -eq 1) {
        $body = $complete[0].Body.Extent.Text
        $doneAt = $body.IndexOf('$DoneFile')
        $zipAt = $body.IndexOf('CreateFromDirectory')
    }
    Assert-SelfTestEqual 'and done.txt is still written after it, last' $true ($zipAt -ge 0 -and $doneAt -gt $zipAt)

    Write-Host ''
    Write-Host '== the zone pass puts the VM back in its own zone, whatever happens in it =='
    $zoneSetters = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Set-TimeZone' }, $true))
    Assert-SelfTestEqual 'the zone is set in two places: into the zone pass, and back' 2 $zoneSetters.Count
    $restoring = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] -and $null -ne $n.Finally }, $true) |
        Where-Object { @($_.Finally.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Set-TimeZone' }, $true)).Count -eq 1 })
    Assert-SelfTestEqual 'the one that sets it back is in a finally' 1 $restoring.Count
    $restoreBody = ''
    if ($restoring.Count -eq 1) { $restoreBody = $restoring[0].Finally.Extent.Text }
    Assert-SelfTestEqual 'and sets back the zone the run found, not a name of its own' $true ($restoreBody.Contains('Set-TimeZone -Id $homeZone'))

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---------------------------------------------------------------------------------------------
# THE GUARD. First, before any directory, file or process. See the banner.
# ---------------------------------------------------------------------------------------------
function Assert-TestbedGuestLocal {
    $who = $env:USERNAME
    $userOk = $false
    foreach ($candidate in $ExpectedUser) {
        if ($who -eq $candidate) { $userOk = $true }
    }
    $machine = $env:COMPUTERNAME
    $machineOk = [string]::Equals($machine, $ExpectedComputerName, [System.StringComparison]::OrdinalIgnoreCase)
    if ($userOk -and $machineOk) { return }

    throw @"
REFUSING TO RUN.

  logged on as : '$who'          (allowed: $($ExpectedUser -join ', '))
  computer name: '$machine'      (must be exactly: '$ExpectedComputerName')

This builds a revision and executes its test code. Q94 moved that OFF the maintainer's workstation,
and the two Outlook guests are not for it either: it runs on the build VM, OutlookAI-Build, whose
computer name is OAI-BUILD, and nowhere else. Testbed/host/Invoke-TestsOnBuildVm.ps1 is how to run
it. Do not 'fix' this by widening either default; the defaults are the guard.
"@
}

Assert-TestbedGuestLocal

# ---------------------------------------------------------------------------------------------
# Everything below runs on OAI-BUILD.
# ---------------------------------------------------------------------------------------------
if (-not $PSBoundParameters.ContainsKey('RequestPath')) { $RequestPath = Join-Path $RunRoot 'request.json' }
$ResultsDir = Join-Path $RunRoot 'results'
$SourceZip = Join-Path $RunRoot 'Source.zip'
$SourceRoot = Join-Path $RunRoot 'src'
$SelfTestRoot = Join-Path $RunRoot 'src-selftests'
$OfflineConfig = Join-Path $RunRoot 'NuGet.offline.config'
$RunLog = Join-Path $ResultsDir 'run.log'
$RunJson = Join-Path $ResultsDir 'run.json'
$ResultsZip = Join-Path $RunRoot 'results.zip'
# The private list of personal data (Q196 (c)): where the host stages it, beside the run - the name
# Invoke-TestsOnBuildVm.ps1 copies it to - and where the guard reads it, in the .work of the self-tests' tree.
$StagedPrivateList = Join-Path $RunRoot 'personal-data\identifiers.json'
$PlacedPrivateList = Join-Path $SelfTestRoot '.work\personal-data\identifiers.json'
$DoneFile = Join-Path $RunRoot 'done.txt'

foreach ($stale in @($ResultsZip, $DoneFile)) {
    if (Test-Path -LiteralPath $stale) { Remove-Item -LiteralPath $stale -Force }
}
if (Test-Path -LiteralPath $ResultsDir) { Remove-Item -LiteralPath $ResultsDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $ResultsDir | Out-Null

function Write-RunLog([string] $m) {
    # In UTC, the VM's own zone, so the zone pass's change of zone does not move this log's clock.
    $line = "[{0:HH:mm:ss}] {1}" -f [DateTime]::UtcNow, $m
    Write-Host $line
    # APPENDED THROUGH A STREAM THAT LETS OTHERS READ AND WRITE, NEVER Add-Content: the host
    # follows this log while it is written, and Windows PowerShell 5.1's Add-Content opens a file
    # so that nobody else may read it while it appends - and fails itself while anyone is reading.
    # Measured 2026-10-03, both ways: this script lost a line to the host's read, and the host's
    # read failed on this script's append, which ended a finished run as INFRA. UTF-8 without a
    # byte order mark; retried, in case something else - a scanner - holds the file for a moment.
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($line + "`r`n")
    for ($attempt = 1; $attempt -le 10; $attempt++) {
        try {
            $stream = [System.IO.File]::Open($RunLog, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
            try { $stream.Write($bytes, 0, $bytes.Length) }
            finally { $stream.Dispose() }
            break
        }
        catch { Start-Sleep -Milliseconds (50 * $attempt) }
    }
}

# Every process this script starts: a file for stdout, a file for stderr, a time limit, and the
# whole tree stopped at the limit. Start-Process -PassThru drops the native handle once the process
# exits unless .Handle is read first, after which ExitCode reads $null - measured on OAI-INDEXED
# 2026-09-17 by guest/Install-DotnetSdk.ps1, which this restates.
function Stop-ProcessTree([int] $RootId) {
    $all = @(Get-CimInstance -ClassName Win32_Process -ErrorAction SilentlyContinue)
    $ids = New-Object 'System.Collections.Generic.List[int]'
    $ids.Add($RootId)
    for ($i = 0; $i -lt $ids.Count; $i++) {
        foreach ($p in $all) { if ([int]$p.ParentProcessId -eq $ids[$i] -and -not $ids.Contains([int]$p.ProcessId)) { $ids.Add([int]$p.ProcessId) } }
    }
    for ($i = $ids.Count - 1; $i -ge 0; $i--) {
        try { Stop-Process -Id $ids[$i] -Force -ErrorAction Stop } catch { }
    }
    return $ids.Count
}

function Start-LoggedStep {
    param(
        [Parameter(Mandatory = $true)] [string]   $FilePath,
        [Parameter(Mandatory = $true)] [string[]] $Arguments,
        [Parameter(Mandatory = $true)] [string]   $LogName,
        [Parameter(Mandatory = $true)] [int]      $TimeoutSeconds,
        [string] $WorkingDirectory,
        [bool]   $BelowNormal = $false
    )
    $out = Join-Path $ResultsDir "$LogName.out.txt"
    $err = Join-Path $ResultsDir "$LogName.err.txt"
    $parent = Split-Path -Parent $out
    if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Force -Path $parent | Out-Null }

    # Start-Process joins the list with spaces and quotes nothing, so an argument holding a space
    # or one of the filter's operators is quoted here - the filter's & and | are only special to
    # cmd.exe, which is not in this path, but its spaces are.
    $quoted = @()
    foreach ($a in $Arguments) {
        if ($a -match '[\s&|()]') { $quoted += ('"' + $a + '"') } else { $quoted += $a }
    }
    $startArgs = @{
        FilePath               = $FilePath
        ArgumentList           = $quoted
        RedirectStandardOutput = $out
        RedirectStandardError  = $err
        NoNewWindow            = $true
        PassThru               = $true
    }
    if ($WorkingDirectory) { $startArgs['WorkingDirectory'] = $WorkingDirectory }
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $process = Start-Process @startArgs
    $null = $process.Handle
    # What it starts inherits this: a child of a below-normal process is one, unless it is told otherwise.
    if ($BelowNormal) { try { $process.PriorityClass = 'BelowNormal' } catch { } }
    return [pscustomobject]@{ Process = $process; Clock = $clock; TimeoutSeconds = $TimeoutSeconds; Out = $out; Err = $err }
}

# Waits for a started step to end, to the time limit it was started with - counted from its start, so what this
# script did meanwhile is no extra time - and stops its whole tree at the limit. Its seconds are the process's own.
function Wait-LoggedStep([object] $Step) {
    $process = $Step.Process
    $left = [Math]::Max([long]0, [long]$Step.TimeoutSeconds * 1000 - $Step.Clock.ElapsedMilliseconds)
    $exited = $process.WaitForExit([int]$left)
    if ($exited) { $process.WaitForExit() }
    $seconds = $Step.Clock.Elapsed.TotalSeconds
    $stopped = 0
    if (-not $exited) { $stopped = Stop-ProcessTree -RootId $process.Id }
    $code = $null
    if ($exited) {
        $code = $process.ExitCode
        $seconds = ($process.ExitTime - $process.StartTime).TotalSeconds
    }
    return [pscustomobject]@{
        ExitCode = $code
        TimedOut = (-not $exited)
        Stopped  = $stopped
        Seconds  = [math]::Round($seconds, 1)
        Out      = $Step.Out
        Err      = $Step.Err
    }
}

# A step this script waits for at once.
function Invoke-LoggedStep {
    param(
        [Parameter(Mandatory = $true)] [string]   $FilePath,
        [Parameter(Mandatory = $true)] [string[]] $Arguments,
        [Parameter(Mandatory = $true)] [string]   $LogName,
        [Parameter(Mandatory = $true)] [int]      $TimeoutSeconds,
        [string] $WorkingDirectory
    )
    return (Wait-LoggedStep (Start-LoggedStep -FilePath $FilePath -Arguments $Arguments -LogName $LogName -TimeoutSeconds $TimeoutSeconds -WorkingDirectory $WorkingDirectory))
}

function Get-LogText($result) {
    $text = ''
    foreach ($f in @($result.Out, $result.Err)) {
        if (Test-Path -LiteralPath $f) {
            $chunk = [System.IO.File]::ReadAllText($f)
            if ($chunk) { $text += $chunk + "`n" }
        }
    }
    return $text
}

function Show-Tail([string] $Text, [int] $Lines = 30) {
    $all = @($Text -split "`r?`n" | Where-Object { $_.Trim() })
    $start = [Math]::Max(0, $all.Count - $Lines)
    for ($i = $start; $i -lt $all.Count; $i++) { Write-RunLog ("    | " + $all[$i]) }
}

# What the run reports, built up phase by phase and written once at the end.
$record = [ordered]@{
    schema        = 1
    script        = 'Testbed/guest/Invoke-BuildVmRun.ps1'
    startedUtc    = [DateTime]::UtcNow.ToString('o')
    finishedUtc   = $null
    verdict       = $null
    exitCode      = $null
    revision      = $null
    request       = $null
    machine       = $null
    phases        = [ordered]@{}
    suite         = $null
    zonePass      = $null
    selfTests     = @()
    selfTestSkips = @()
    privateList   = $null
    missingPackages = @()
    notes         = @()
}

function Complete-Run([string] $Verdict) {
    if ($null -ne $script:memoryJob) {
        try { Stop-Job -Job $script:memoryJob; Remove-Job -Job $script:memoryJob -Force } catch { }
        try {
            $rows = @(Import-Csv -LiteralPath $MemoryLog)
            if ($rows.Count -gt 0) {
                $record['memory'] = [ordered]@{
                    samples         = $rows.Count
                    minFreeMB       = ($rows | ForEach-Object { [int]$_.freeMB } | Measure-Object -Minimum).Minimum
                    maxCommittedMB  = ($rows | ForEach-Object { [int]$_.committedMB } | Measure-Object -Maximum).Maximum
                    physicalMB      = [int]($record['machine'].memoryGB * 1024)
                }
                Write-RunLog ("memory: lowest free {0} MB, highest committed {1} MB, over {2} sample(s)" -f $record['memory'].minFreeMB, $record['memory'].maxCommittedMB, $rows.Count)
            }
        }
        catch { Write-RunLog "memory: could not summarise $MemoryLog - $($_.Exception.Message)" }
    }
    $record['verdict'] = $Verdict
    $record['exitCode'] = $Verdicts[$Verdict]
    $record['finishedUtc'] = [DateTime]::UtcNow.ToString('o')
    ($record | ConvertTo-Json -Depth 8) | Set-Content -LiteralPath $RunJson -Encoding UTF8
    Write-RunLog "VERDICT: $Verdict (exit $($Verdicts[$Verdict]))"
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        if (Test-Path -LiteralPath $ResultsZip) { Remove-Item -LiteralPath $ResultsZip -Force }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($ResultsDir, $ResultsZip)
    }
    catch {
        # A zip that failed part-way - a results file something else holds - is closed on the way
        # out with the files it got before it, and the host would take that for all of them: a
        # run.json without its TRX file, say. Removed, it sends the host to read the results one
        # by one, each with sharing (the host's fetch), and run.json and the TRX file still decide.
        Write-RunLog "could not zip the results: $($_.Exception.Message) - the host reads them one by one"
        try { if (Test-Path -LiteralPath $ResultsZip) { Remove-Item -LiteralPath $ResultsZip -Force } }
        catch { Write-RunLog "and could not remove the partial zip: $($_.Exception.Message)" }
    }
    # Written LAST: its existence is what the host waits for.
    Set-Content -LiteralPath $DoneFile -Value ([string]$Verdicts[$Verdict]) -Encoding ASCII
    exit $Verdicts[$Verdict]
}

# ---------------------------------------------------------------------------------------------
# The request.
# ---------------------------------------------------------------------------------------------
Write-RunLog "Invoke-BuildVmRun on $env:COMPUTERNAME as $env:USERNAME, PowerShell $($PSVersionTable.PSVersion)"
$requestText = ''
if (Test-Path -LiteralPath $RequestPath) { $requestText = [System.IO.File]::ReadAllText($RequestPath) }
else { Write-RunLog "no request at $RequestPath - every default applies" }
try { $read = Read-RunRequest $requestText }
catch { Write-RunLog "REFUSED: the request cannot be read: $($_.Exception.Message)"; Complete-Run 'REFUSED' }
$request = $read.Request
foreach ($u in @($read.Unknown)) { Write-RunLog "REFUSED: the request carries '$u', which this script does not know. A misspelt key would otherwise be ignored and the run would test something other than what was asked."; }
if (@($read.Unknown).Count -gt 0) { Complete-Run 'REFUSED' }
$refusal = Get-FilterRefusal $request['filter']
if ($refusal) { Write-RunLog "REFUSED: $refusal."; Complete-Run 'REFUSED' }
$record['revision'] = $request['revision']
$request.Remove('revision')
$record['request'] = $request

# ---------------------------------------------------------------------------------------------
# The machine, for the record - and so a result that differs from the workstation's can be
# explained by something written down rather than remembered.
# ---------------------------------------------------------------------------------------------
$os = Get-CimInstance -ClassName Win32_OperatingSystem
$cs = Get-CimInstance -ClassName Win32_ComputerSystem
$dotnetExe = Join-Path $DotnetRoot 'dotnet.exe'
$record['machine'] = [ordered]@{
    computerName      = $env:COMPUTERNAME
    user              = $env:USERNAME
    os                = "$($os.Caption) $($os.Version) build $($os.BuildNumber)"
    culture           = (Get-Culture).Name
    uiCulture         = (Get-UICulture).Name
    timeZone          = (Get-TimeZone).Id
    logicalProcessors = [int]$cs.NumberOfLogicalProcessors
    memoryGB          = [math]::Round($cs.TotalPhysicalMemory / 1GB, 1)
    powershell        = $PSVersionTable.PSVersion.ToString()
    sessionId         = (Get-Process -Id $PID).SessionId
    outlookInstalled  = (Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\Outlook.Application')
}
Write-RunLog ("machine: {0}; {1} / {2}; {3}; {4} CPU, {5} GB; session {6}; Outlook.Application registered: {7}" -f $record['machine'].os, $record['machine'].culture, $record['machine'].uiCulture, $record['machine'].timeZone, $record['machine'].logicalProcessors, $record['machine'].memoryGB, $record['machine'].sessionId, $record['machine'].outlookInstalled)

# Memory, sampled every 5 s for the whole run into results\memory.csv: free physical and committed
# megabytes. It is what the VM's RAM was sized from, and what says when it stops being enough.
$MemoryLog = Join-Path $ResultsDir 'memory.csv'
Set-Content -LiteralPath $MemoryLog -Value 'time,freeMB,committedMB' -Encoding ASCII
$memoryJob = Start-Job -ArgumentList $MemoryLog -ScriptBlock {
    param($path)
    while ($true) {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem
        Add-Content -LiteralPath $path -Encoding ASCII -Value ('{0:HH:mm:ss},{1},{2}' -f (Get-Date), [int]($os.FreePhysicalMemory / 1024), [int](($os.TotalVirtualMemorySize - $os.FreeVirtualMemory) / 1024))
        Start-Sleep -Seconds 5
    }
}

$env:MSBUILDDISABLENODEREUSE = '1'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_NOLOGO = '1'
# The live tier's per-run opt-in is a computer name set for one run; it must never be set here.
if ($env:OUTLOOKAI_LIVE_OPT_IN) { Write-RunLog 'OUTLOOKAI_LIVE_OPT_IN was set in this environment; it is cleared for this run.'; $env:OUTLOOKAI_LIVE_OPT_IN = $null }

# ---------------------------------------------------------------------------------------------
# 1. Expand.
# ---------------------------------------------------------------------------------------------
$t0 = Get-Date
if (-not (Test-Path -LiteralPath $SourceZip)) { Write-RunLog "REFUSED: no source archive at $SourceZip."; Complete-Run 'REFUSED' }
foreach ($tree in @($SourceRoot, $SelfTestRoot)) { if (Test-Path -LiteralPath $tree) { Remove-Item -LiteralPath $tree -Recurse -Force } }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($SourceZip, $SourceRoot)
$fileCount = @(Get-ChildItem -LiteralPath $SourceRoot -Recurse -File).Count
$record['phases']['expand'] = [ordered]@{ seconds = [math]::Round(((Get-Date) - $t0).TotalSeconds, 1); files = $fileCount }
Write-RunLog "expanded $fileCount file(s) into $SourceRoot in $($record['phases']['expand'].seconds) s"

$record['privateList'] = 'absent'

$restoreState = 'skipped'
$buildState = 'skipped'
$suiteState = 'skipped'
$halvesRunning = @()

# ---------------------------------------------------------------------------------------------
# 2-4. Restore, build, test.
# ---------------------------------------------------------------------------------------------
if (-not $request['skipSuite']) {
    $projectFull = Join-Path $SourceRoot $TestProject
    if (-not (Test-Path -LiteralPath $projectFull)) { Write-RunLog "REFUSED: the revision has no $TestProject."; Complete-Run 'REFUSED' }
    if (-not (Test-Path -LiteralPath $dotnetExe)) { Write-RunLog "SUITE-BROKEN: no dotnet at $dotnetExe - this VM's base checkpoint has no SDK."; $record['notes'] += "no dotnet at $dotnetExe"; Complete-Run 'SUITE-BROKEN' }

    # The offline configuration, outside the source tree so the revision is built exactly as
    # archived. <clear/> is the load-bearing line: see guest/Install-DotnetSdk.ps1.
    $feedForConfig = [System.Security.SecurityElement]::Escape($OfflineFeed)
    Set-Content -LiteralPath $OfflineConfig -Encoding UTF8 -Value @"
<?xml version="1.0" encoding="utf-8"?>
<configuration>
  <packageSources>
    <clear />
    <add key="testbed-offline" value="$feedForConfig" />
  </packageSources>
  <fallbackPackageFolders>
    <clear />
  </fallbackPackageFolders>
</configuration>
"@

    Write-RunLog "restore: $TestProject, offline feed $OfflineFeed only"
    $restore = Invoke-LoggedStep -FilePath $dotnetExe -Arguments @('restore', $projectFull, '--configfile', $OfflineConfig) -LogName 'restore' -TimeoutSeconds ($request['restoreTimeoutMinutes'] * 60) -WorkingDirectory $SourceRoot
    $restoreText = Get-LogText $restore
    $record['phases']['restore'] = [ordered]@{ seconds = $restore.Seconds; exitCode = $restore.ExitCode; timedOut = $restore.TimedOut }
    # Another version than the revision asks for is not its package: missing, until the host has staged the
    # revision's own - and after that the feed is what nuget.org gives, so it is noted and the run goes on.
    $approximated = @(Get-ApproximatedPackages $restoreText)
    if ($approximated.Count -gt 0 -and $request['packagesFresh']) {
        $record['notes'] += "the restore took another version than the project asks for (NU1603) of $($approximated -join ', '), from packages staged for this revision"
        Write-RunLog "restore: NOTE another version than asked for (NU1603) of $($approximated -join ', '), from packages staged for this revision"
        $approximated = @()
    }
    if ($restore.ExitCode -eq 0 -and -not $restore.TimedOut -and $approximated.Count -gt 0) {
        $restoreState = 'missing'
        $record['missingPackages'] = $approximated
        Write-RunLog "restore: the offline feed holds only another version than the project asks for (NU1603) of $($approximated.Count) package(s): $($approximated -join ', ')"
    }
    elseif ($restore.ExitCode -eq 0 -and -not $restore.TimedOut) {
        $restoreState = 'ok'
        Write-RunLog "restore: ok in $($restore.Seconds) s"
    }
    else {
        $missing = @(Get-MissingPackages $restoreText)
        if ($missing.Count -gt 0) {
            $restoreState = 'missing'
            $record['missingPackages'] = $missing
            Write-RunLog "restore: the offline feed lacks $($missing.Count) package(s): $($missing -join ', ')"
        }
        else {
            $restoreState = 'failed'
            Write-RunLog "restore: FAILED (exit $($restore.ExitCode), timed out: $($restore.TimedOut))"
            Show-Tail $restoreText
        }
    }

    if ($restoreState -eq 'ok') {
        Write-RunLog "build: $($request['configuration']), no restore"
        $build = Invoke-LoggedStep -FilePath $dotnetExe -Arguments @('build', $projectFull, '-c', $request['configuration'], '--no-restore', '-nodeReuse:false') -LogName 'build' -TimeoutSeconds ($request['buildTimeoutMinutes'] * 60) -WorkingDirectory $SourceRoot
        $record['phases']['build'] = [ordered]@{ seconds = $build.Seconds; exitCode = $build.ExitCode; timedOut = $build.TimedOut }
        if ($build.ExitCode -eq 0 -and -not $build.TimedOut) {
            $buildState = 'ok'
            Write-RunLog "build: ok in $($build.Seconds) s"
        }
        else {
            $buildState = 'failed'
            Write-RunLog "build: FAILED (exit $($build.ExitCode), timed out: $($build.TimedOut)) in $($build.Seconds) s"
            Show-Tail (Get-LogText $build) 40
        }
    }

    # 4. The suite, started here and awaited below, once the self-tests have run beside it.
    if ($buildState -eq 'ok') {
        $trxRoot = Join-Path $ResultsDir 'trx'
        foreach ($half in @(Get-SuiteHalves $request['filter'])) {
            $trxPath = Join-Path $trxRoot $half.Trx
            $trxDir = Split-Path -Parent $trxPath
            New-Item -ItemType Directory -Force -Path $trxDir | Out-Null
            Write-RunLog "$($half.Name): --filter $($half.Filter)"
            $testArgs = Get-TestArguments -Project $projectFull -Configuration $request['configuration'] -Filter $half.Filter -TrxName (Split-Path -Leaf $trxPath) -TrxDir $trxDir -HangTimeoutMinutes $request['hangTimeoutMinutes']
            $halvesRunning += [pscustomobject]@{ Half = $half; TrxPath = $trxPath; Step = (Start-LoggedStep -FilePath $dotnetExe -Arguments $testArgs -LogName $half.Name -TimeoutSeconds ($request['testTimeoutMinutes'] * 60) -WorkingDirectory $SourceRoot) }
        }
    }
}
else {
    Write-RunLog 'suite: skipped by the request'
}

# ---------------------------------------------------------------------------------------------
# 5. Self-tests, beside the suite (2026-12-28) and whatever the build did: they do not depend on it. In a tree
#    of their own, expanded from the same archive, so that neither they nor a test that reads the repository
#    ever sees a file the other made - and below normal priority, so that the tests, some of which hold an answer
#    to a number of seconds, come first. Those that need the machine to themselves run once the suite has ended.
# ---------------------------------------------------------------------------------------------
$script:selfTestsFailed = 0
$selfTestSeconds = 0.0
$selfTestsWaiting = @()

function Invoke-SelfTestScripts([object[]] $Scripts, [bool] $BesideTheSuite) {
    foreach ($c in $Scripts) {
        $exclusion = @($SelfTestExclusions | Where-Object { $_.Path -eq $c.Relative })
        if ($exclusion.Count -gt 0) {
            $record['selfTestSkips'] += [ordered]@{ path = $c.Relative; reason = $exclusion[0].Why }
            Write-RunLog ("  [{0}/{1}] SKIP {2} - {3}" -f $c.Number, $c.Of, $c.Relative, $exclusion[0].Why)
            continue
        }
        $logName = 'selftests\' + ($c.Relative -replace '[\\/:]', '_')
        $step = Start-LoggedStep -FilePath (Join-Path $PSHOME 'powershell.exe') -Arguments @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $c.Full, '-SelfTest') -LogName $logName -TimeoutSeconds $request['selfTestTimeoutSeconds'] -WorkingDirectory $SelfTestRoot -BelowNormal $BesideTheSuite
        $r = Wait-LoggedStep $step
        $ok = ($r.ExitCode -eq 0 -and -not $r.TimedOut)
        if (-not $ok) { $script:selfTestsFailed++ }
        $lastLine = ''
        $text = Get-LogText $r
        $tail = @($text -split "`r?`n" | Where-Object { $_.Trim() })
        if ($tail.Count -gt 0) { $lastLine = $tail[$tail.Count - 1].Trim() }
        $record['selfTests'] += [ordered]@{
            path     = $c.Relative
            exitCode = $r.ExitCode
            timedOut = $r.TimedOut
            seconds  = $r.Seconds
            passed   = $ok
            lastLine = $lastLine
            log      = ($logName.Replace('\', '/') + '.out.txt')
        }
        $state = 'ok  '
        if (-not $ok) { $state = 'FAIL' }
        Write-RunLog ("  [{0}/{1}] {2} {3} ({4} s) - {5}" -f $c.Number, $c.Of, $state, $c.Relative, $r.Seconds, $lastLine)
    }
}

if (-not $request['skipSelfTests'] -and $restoreState -ne 'missing') {
    $t0 = Get-Date
    [System.IO.Compression.ZipFile]::ExtractToDirectory($SourceZip, $SelfTestRoot)
    # The private list of personal data (Q196 (c)), if the host staged one: into this tree's .work, where the
    # guard looks - never into the results, which are zipped and fetched.
    if (Test-Path -LiteralPath $StagedPrivateList -PathType Leaf) {
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $PlacedPrivateList) | Out-Null
        Move-Item -LiteralPath $StagedPrivateList -Destination $PlacedPrivateList -Force
        $record['privateList'] = 'placed'
        Write-RunLog 'personal data: the staged private list is in place for the self-tests; it is not in the results'
    }
    else { Write-RunLog 'personal data: no private list was staged - check-personal-data will not check the known identifiers' }
    # An EMPTY .git directory at its root. The archive carries no .git and the VM has no git (D5 of
    # Docs/overnight-review-2026-10-03.md); Testbed/host/New-LiveTestSettings.ps1 -SelfTest asks only
    # whether a .git exists above a path, to tell a working tree from the rest of the disk, and two of
    # its checks fail without one. Never in the tree that is built: the SDK's source-control discovery
    # could read it there as a repository that is not one.
    New-Item -ItemType Directory -Force -Path (Join-Path $SelfTestRoot '.git') | Out-Null
    $record['notes'] += 'an empty .git directory was made at the root of the self-tests'' own tree (New-LiveTestSettings.ps1 -SelfTest tells a working tree by it)'
    $candidates = @()
    foreach ($root in @('Testbed', 'Tools')) {
        $dir = Join-Path $SelfTestRoot $root
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -Recurse -File -Filter '*.ps1' | Sort-Object FullName)) {
            $relative = $f.FullName.Substring($SelfTestRoot.Length + 1).Replace('\', '/')
            $declares = Test-DeclaresSelfTest ([System.IO.File]::ReadAllText($f.FullName))
            if ($declares -eq 'unparseable') { $record['notes'] += "$relative does not parse under Windows PowerShell $($PSVersionTable.PSVersion); its self-test, if any, could not be found"; $script:selfTestsFailed++; continue }
            if ($declares -eq 'yes') { $candidates += [pscustomobject]@{ Relative = $relative; Full = $f.FullName; Number = 0; Of = 0 } }
        }
    }
    foreach ($e in $SelfTestExclusions) {
        if (@($candidates | Where-Object { $_.Relative -eq $e.Path }).Count -eq 0) {
            $record['notes'] += "the self-test exclusion for $($e.Path) names a script that no longer declares -SelfTest; delete the entry"
        }
    }
    $selected = @($candidates | Where-Object { Test-SelfTestSelected $_.Relative $request['selfTestInclude'] })
    # Beside the suite first, then those that need the machine to themselves; the numbers follow that order.
    $selfTestsBeside = @($selected | Where-Object { -not (Get-AloneReason $_.Relative) })
    $selfTestsWaiting = @($selected | Where-Object { Get-AloneReason $_.Relative })
    $n = 0
    foreach ($c in @($selfTestsBeside) + @($selfTestsWaiting)) { $n++; $c.Number = $n; $c.Of = $selected.Count }
    $excludedPaths = @($SelfTestExclusions | ForEach-Object { $_.Path })
    Write-RunLog ("self-tests: {0} script(s) declare -SelfTest; {1} selected, {2} excluded by reason, {3} kept for when the suite has ended" -f $candidates.Count, $selected.Count, @($selected | Where-Object { $excludedPaths -contains $_.Relative }).Count, $selfTestsWaiting.Count)
    Invoke-SelfTestScripts $selfTestsBeside ($halvesRunning.Count -gt 0)
    $selfTestSeconds += ((Get-Date) - $t0).TotalSeconds
}
elseif ($request['skipSelfTests']) {
    Write-RunLog 'self-tests: skipped by the request'
}

# ---------------------------------------------------------------------------------------------
# 4, its end: the suite's halves, each awaited to its own time limit. Nothing below starts before both have ended.
# ---------------------------------------------------------------------------------------------
if ($halvesRunning.Count -gt 0) {
    $halfStates = @()
    $halfRecords = @()
    foreach ($running in $halvesRunning) {
        $half = $running.Half
        $test = Wait-LoggedStep $running.Step
        $trxPresent = Test-Path -LiteralPath $running.TrxPath
        $testText = Get-LogText $test
        $summaryLine = Get-TestSummaryLine $testText
        $state = Get-SuiteHalfState -TimedOut $test.TimedOut -TrxPresent $trxPresent -ExitCode $test.ExitCode
        $halfStates += $state
        $halfRecords += [ordered]@{ name = $half.Name; filter = $half.Filter; trx = ('trx/' + $half.Trx.Replace('\', '/')); trxPresent = $trxPresent; state = $state; exitCode = $test.ExitCode; timedOut = $test.TimedOut; seconds = $test.Seconds; summaryLine = $summaryLine }
        if ($test.TimedOut) { Write-RunLog "$($half.Name): STOPPED after $($request['testTimeoutMinutes']) min ($($test.Stopped) process(es) ended)" }
        elseif (-not $trxPresent) { Write-RunLog "$($half.Name): no TRX file (exit $($test.ExitCode)) - the test host did not finish its run" }
        else { Write-RunLog "$($half.Name): exit $($test.ExitCode) in $($test.Seconds) s - $summaryLine" }
        if ($state -ne 'passed') { Show-Tail $testText 40 }
    }
    $suiteState = Get-SuiteState $halfStates
    $record['suite'] = [ordered]@{ filter = (Get-SuiteFilter $request['filter']); state = $suiteState; halves = $halfRecords }
    $record['phases']['test'] = [ordered]@{ seconds = ($halfRecords | ForEach-Object { $_.seconds } | Measure-Object -Maximum).Maximum; halves = $halfRecords.Count; state = $suiteState }
}

# Those that need the machine to themselves, and then the self-tests' tree has done its work: the private list
# leaves it, though the revert would take it anyway.
if ($selfTestsWaiting.Count -gt 0) {
    $t0 = Get-Date
    Invoke-SelfTestScripts $selfTestsWaiting $false
    $selfTestSeconds += ((Get-Date) - $t0).TotalSeconds
}
if (-not $request['skipSelfTests'] -and $restoreState -ne 'missing') { $record['phases']['selfTests'] = [ordered]@{ seconds = [math]::Round($selfTestSeconds, 1); run = @($record['selfTests']).Count; failed = $script:selfTestsFailed } }
if (Test-Path -LiteralPath (Split-Path -Parent $PlacedPrivateList)) {
    Remove-Item -LiteralPath (Split-Path -Parent $PlacedPrivateList) -Recurse -Force
}

# ---------------------------------------------------------------------------------------------
# 4b. The zone pass (Q144, decided by the maintainer 2026-10-11). The suite ran in the VM's own zone,
#     UTC (Q126 (a)), where the machine's zone and UTC are one zone, so a test that compares a local
#     value with a UTC one proves only the identity. The tests marked as able to read the machine's
#     zone run again with the VM in the zone the request names, and the VM goes back to its own zone
#     in a finally, before anything else runs. Only after a suite that ran to its end, and after the
#     self-tests: the zone is the whole machine's, so nothing may run beside this.
# ---------------------------------------------------------------------------------------------

# The zone a process started NOW sees - what the next test host will see, which this process's own,
# cached zone need not be - read through .NET's TimeZoneInfo.Local, as the test host reads it.
function Get-ZoneOfANewProcess([string] $LogName) {
    $probe = Invoke-LoggedStep -FilePath (Join-Path $PSHOME 'powershell.exe') -Arguments @('-NoProfile', '-NonInteractive', '-Command', '[System.TimeZoneInfo]::Local.Id') -LogName $LogName -TimeoutSeconds 60
    if ($probe.TimedOut -or $probe.ExitCode -ne 0) { throw "a new process could not say its zone (exit $($probe.ExitCode), timed out: $($probe.TimedOut))" }
    return ([System.IO.File]::ReadAllText($probe.Out)).Trim()
}

$zonePassState = 'skipped'
if ($request['zonePassTimeZone']) {
    $zone = $request['zonePassTimeZone']
    $zoneFilter = Get-ZonePassFilter $request['filter']
    $record['zonePass'] = [ordered]@{ timeZone = $zone; filter = $zoneFilter; state = 'skipped'; why = 'the suite did not run to its end' }
    if ($request['skipSuite']) { $record['zonePass'].why = 'the suite was skipped' }
}
if ($request['zonePassTimeZone'] -and ($suiteState -eq 'passed' -or $suiteState -eq 'failed')) {
    $t0 = Get-Date
    $homeZone = (Get-TimeZone).Id
    $zoneTrx = Join-Path $trxRoot 'zone.trx'
    $switchError = ''
    $restoreError = ''
    $readBack = ''
    $restoredTo = ''
    $zoneTest = $null
    $zoneText = ''
    Write-RunLog "zone pass: the VM leaves '$homeZone' for '$zone', runs the tests marked $ZonePassMarker again, and comes back"
    try {
        try {
            Set-TimeZone -Id $zone
            $readBack = Get-ZoneOfANewProcess 'zone-pass-check'
            if ($readBack -ne $zone) { $switchError = "Set-TimeZone returned, and a new process reads '$readBack'" }
        }
        catch { $switchError = $_.Exception.Message }
        if (-not $switchError) {
            Write-RunLog "zone pass: a new process reads '$readBack'; test --filter $zoneFilter"
            $zoneArgs = Get-TestArguments -Project $projectFull -Configuration $request['configuration'] -Filter $zoneFilter -TrxName 'zone.trx' -TrxDir $trxRoot -HangTimeoutMinutes $request['hangTimeoutMinutes']
            $zoneTest = Invoke-LoggedStep -FilePath $dotnetExe -Arguments $zoneArgs -LogName 'zone-test' -TimeoutSeconds ($request['testTimeoutMinutes'] * 60) -WorkingDirectory $SourceRoot
            $zoneText = Get-LogText $zoneTest
        }
    }
    finally {
        # Back to the VM's own zone whatever happened above: the run's record says it ran in that zone,
        # and what is added after this one day runs in it.
        try {
            Set-TimeZone -Id $homeZone
            $restoredTo = Get-ZoneOfANewProcess 'zone-pass-restore-check'
            if ($restoredTo -ne $homeZone) { $restoreError = "Set-TimeZone returned, and a new process reads '$restoredTo'" }
        }
        catch { $restoreError = $_.Exception.Message }
    }
    $zoneExit = $null
    $zoneTimedOut = $false
    if ($null -ne $zoneTest) { $zoneExit = $zoneTest.ExitCode; $zoneTimedOut = $zoneTest.TimedOut }
    $zoneTrxPresent = Test-Path -LiteralPath $zoneTrx
    $state = Get-ZonePassState -SwitchError $switchError -RestoreError $restoreError -ExitCode $zoneExit -TimedOut $zoneTimedOut -TrxPresent $zoneTrxPresent -NoTestMatched ($zoneText -match 'No test matches the given testcase filter')
    $zonePassState = $state.State
    $zoneSummaryLine = Get-TestSummaryLine $zoneText
    $record['phases']['zonePass'] = [ordered]@{ seconds = [math]::Round(((Get-Date) - $t0).TotalSeconds, 1); exitCode = $zoneExit; timedOut = $zoneTimedOut }
    $record['zonePass'] = [ordered]@{
        timeZone    = $zone
        homeZone    = $homeZone
        readBack    = $readBack
        restoredTo  = $restoredTo
        filter      = $zoneFilter
        trx         = 'trx/zone.trx'
        trxPresent  = $zoneTrxPresent
        summaryLine = $zoneSummaryLine
        state       = $state.State
        why         = $state.Why
    }
    $said = "zone pass: $($state.State) in $($record['phases']['zonePass'].seconds) s, back in '$restoredTo'"
    if ($state.Why) { $said += " - $($state.Why)" }
    if ($zoneSummaryLine) { $said += " - $zoneSummaryLine" }
    Write-RunLog $said
    if ($state.State -eq 'failed' -or $state.State -eq 'broken') { Show-Tail $zoneText 40 }
}
elseif ($request['zonePassTimeZone']) {
    Write-RunLog "zone pass: not run - $($record['zonePass'].why)"
}

# ---------------------------------------------------------------------------------------------
# 6. The verdict.
# ---------------------------------------------------------------------------------------------
Complete-Run (Get-RunVerdict -Restore $restoreState -Build $buildState -Suite $suiteState -SelfTestsFailed $script:selfTestsFailed -ZonePass $zonePassState)
