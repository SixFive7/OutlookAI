# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    One run on the build VM: builds a commit and runs its tests and its scripts' self-tests, and leaves the
    results in one folder.

.DESCRIPTION
    For the build VM only. It refuses another user than -ExpectedUser and another computer name than
    -ExpectedComputerName. Testbed/host/Invoke-TestsOnBuildVm.ps1 copies it in for every run, beside a request
    file, starts it, follows its log and fetches the results. That script restores the VM before and after the
    run, so nothing here lasts. There is no dry run: the run is what this script is for.

    Every program it starts writes to a file and has a time limit. At the limit that program and everything it
    started are stopped, so a run always ends and says how far it got.

      1. It unpacks <RunRoot>\Source.zip, the `git archive` of one commit, into <RunRoot>\src.
      2. It restores the packages from the offline feed alone. The VM has no network. A package that the feed
         lacks, or has only in another version, ends the run as PACKAGES-MISSING, with its name; the host then
         brings in that commit's packages and runs this again.
      3. It builds the test project and what it refers to.
      4. It runs the tests with the filter Category!=Live. A filter in the request is added to that and cannot
         take its place. Without a filter in the request the suite runs as two halves side by side: the tests of
         the namespace T3, and all others.
      5. Beside the suite, and below normal priority, it runs -SelfTest of every script under Testbed\ and Tools\
         that has one, each in a Windows PowerShell 5.1 of its own. They run in <RunRoot>\src-selftests, a second
         copy of the same archive, so that neither sees a file the other made. Those in $SelfTestsAlone wait
         until the suite has ended. When the host staged the private list of personal data, it stands in that
         copy while they run, for check-personal-data.ps1. It is never among the results.
      6. The zone pass, when the request names a time zone and the suite ran to its end: it puts the VM in that
         zone, runs the tests marked TimeZone=Machine once more and puts the VM back in its own zone. The VM's own
         zone is UTC, where a test that mixes up local time and UTC passes.
      7. It writes run.json, packs the results and writes done.txt last, which is what the host waits for.

    The verdict, and the exit code:

      PASS              0   built; every selected test and every self-test passed
      FAIL              1   built; a test or a self-test failed
      REFUSED           2   the guard, or a request this script will not run
      PACKAGES-MISSING 20   the offline feed lacks a package this commit needs
      RESTORE-FAILED   21   the restore failed for another reason
      BUILD-FAILED     30   the commit does not build
      SUITE-BROKEN     40   dotnet test ran out of time or left no results file, or the zone pass could not
                            switch the VM's time zone or put it back

    The host gives the final verdict, and reads the results files for it: a run whose filter selected no test
    passes here and fails there.

    It never starts Outlook and never sets what allows a live test to run.

.PARAMETER RequestPath
    The request, a JSON file with any of: filter, configuration, skipSuite, skipSelfTests, selfTestInclude
    (patterns on paths such as 'Testbed/host/*'), restoreTimeoutMinutes, buildTimeoutMinutes, testTimeoutMinutes,
    hangTimeoutMinutes, selfTestTimeoutSeconds, zonePassTimeZone (a Windows time-zone id, or empty for no zone
    pass), packagesFresh (the feed holds the packages staged for this very commit) and revision, which is copied
    into run.json. A key it does not know is refused. A file and no parameters, because a test filter holds &, |
    and ( and does not survive a command line. Default: <RunRoot>\request.json.

.PARAMETER RunRoot
    The run's folder on the VM. Everything is written below it, but for the packages that a restore unpacks into
    the user's NuGet folder.

.PARAMETER OfflineFeed
    The folder of packages that Testbed/host/Publish-LiveTierPayload.ps1 staged on the VM.

.PARAMETER TestProject
    The test project, relative to the unpacked commit.

.PARAMETER DotnetRoot
    Where dotnet.exe is.

.PARAMETER ExpectedUser
    The users this runs for. The default is the guard: do not widen it.

.PARAMETER ExpectedComputerName
    The one computer name this runs on. The default is the guard: do not widen it.

.PARAMETER SelfTest
    Check this script's own decisions on made-up input. It runs on any machine.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\OutlookAI-Q5\run\Invoke-BuildVmRun.ps1 -RequestPath C:\OutlookAI-Q5\run\request.json

    On the build VM, as the host starts it.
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

# ---- The fixed parts of a run ----

# No request can take this away. A live test needs a mailbox, and this VM has none.
$LiveExclusion = 'Category!=Live'

# The mark of the tests that can read the machine's time zone, which run a second time in the zone that the request
# names. T1/TimeZoneMarkerTests reads this line and holds it equal to the mark the tests carry.
$ZonePassMarker = 'TimeZone=Machine'

# Self-tests that need the machine to themselves. They run once the suite has ended, and the others beside it.
$SelfTestsAlone = @(
    [pscustomobject]@{ Path = 'Testbed/host/Set-TestbedPause.ps1'; Why = 'it measures how busy this machine is, and fills every processor to do so' }
)

# Each verdict with its exit code.
$Verdicts = [ordered]@{
    'PASS'             = 0
    'FAIL'             = 1
    'REFUSED'          = 2
    'PACKAGES-MISSING' = 20
    'RESTORE-FAILED'   = 21
    'BUILD-FAILED'     = 30
    'SUITE-BROKEN'     = 40
}

# ---- Pure decisions: no file, no process, no state of the machine. -SelfTest drives them. ----

# The request's own filter stands in parentheses, so that its | cannot escape the &.
function Get-SuiteFilter {
    param([string] $RequestFilter)
    if ([string]::IsNullOrWhiteSpace($RequestFilter)) { return $LiveExclusion }
    return ($LiveExclusion + '&(' + $RequestFilter.Trim() + ')')
}

# The suite's two halves, which run side by side: the tests of T3, which drive a server of their own and mostly wait
# for it, and all the others. One after the other they would leave most of the VM's four processors idle. The two
# filters are one condition and its opposite, so every test is in exactly one half, also one in no namespace. Each
# half is a run of its own with its own TRX file. A request's filter keeps the suite in one piece: its tests are
# few, and may lie in one half.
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

# A self-test passed when it ended with exit code 0 and the last count it printed has assertions and no failure. The exit
# code alone is not enough: "exit (Invoke-SelfTest)" ends with 0 when the function gives more than one value, so any
# output that slips out of a self-test would hide its failures.
function Test-SelfTestPassed([object] $ExitCode, [bool] $TimedOut, [string] $Log) {
    if ($TimedOut -or $ExitCode -ne 0) { return $false }
    $counts = [regex]::Matches($Log, '(?m)^(\d+) assertion\(s\), (\d+) failure\(s\)')
    if ($counts.Count -eq 0) { return $false }
    $last = $counts[$counts.Count - 1]
    return ([int]$last.Groups[1].Value -gt 0 -and [int]$last.Groups[2].Value -eq 0)
}

# Without a TRX file a half is broken, whatever its exit code says: dotnet test also exits 0 when no test matched,
# and neither half is ever empty.
function Get-SuiteHalfState {
    param([bool] $TimedOut, [bool] $TrxPresent, [object] $ExitCode)
    if ($TimedOut -or -not $TrxPresent) { return 'broken' }
    if ($ExitCode -eq 0) { return 'passed' }
    return 'failed'
}

# The worst of its halves. No half at all is not a suite that passed.
function Get-SuiteState {
    param([string[]] $States)
    $all = @($States | Where-Object { $_ })
    if ($all.Count -eq 0 -or $all -contains 'broken') { return 'broken' }
    foreach ($s in $all) { if ($s -ne 'passed') { return 'failed' } }
    return 'passed'
}

# Why a self-test needs the machine to itself, or ''.
function Get-AloneReason {
    param([string] $RelativePath)
    foreach ($e in $SelfTestsAlone) { if ($e.Path -eq $RelativePath) { return $e.Why } }
    return ''
}

# For the suite and for the zone pass.
function Get-TestArguments {
    param([string] $Project, [string] $Configuration, [string] $Filter, [string] $TrxName, [string] $TrxDir, [int] $HangTimeoutMinutes)
    return @('test', $Project, '-c', $Configuration, '--no-build', '--no-restore',
        '--filter', $Filter,
        '--logger', "trx;LogFileName=$TrxName",
        '--results-directory', $TrxDir,
        '--blame-hang-timeout', ("{0}m" -f $HangTimeoutMinutes),
        '--blame-hang-dump-type', 'none')
}

# Reads a log that a process may still hold open to write, which ReadAllText refuses: what a step started can
# outlive it for a moment and keep the output file open.
function Read-LogFile([string] $Path) {
    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    try { return (New-Object System.IO.StreamReader($stream)).ReadToEnd() }
    finally { $stream.Dispose() }
}

# The line dotnet test ends a run with, "Passed!  - Failed: 0, Passed: 3346, ...", or ''.
function Get-TestSummaryLine {
    param([string] $Text)
    $summaryLine = ''
    foreach ($line in ($Text -split "`r?`n")) { if ($line -match '(Passed|Failed)!\s+-\s+Failed:') { $summaryLine = $line.Trim() } }
    return $summaryLine
}

# The suite's filter, narrowed to the marked tests.
function Get-ZonePassFilter {
    param([string] $RequestFilter)
    return ((Get-SuiteFilter $RequestFilter) + '&' + $ZonePassMarker)
}

# What the zone pass came to. 'broken' when the VM did not reach the zone or could not be put back, whatever the tests
# did, because run.json would then name a zone the run was not in; also when the test run ran out of time or left no
# TRX file. No TRX file after a clean exit that matched no test is 'none-selected': a request's filter may select none
# of the marked tests.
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

# Why this script will not hand a filter to dotnet test, or $null. One that does not get through intact would test
# something nobody asked for.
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

# The request with every key it may carry, and the defaults. Unknown keys come back as a list: with a misspelt one the
# whole suite would run while the caller believes that they asked for less.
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
    # A Windows time-zone id, or '' for no zone pass. Anything else is refused and never reaches Set-TimeZone.
    $request['zonePassTimeZone'] = ([string]$request['zonePassTimeZone']).Trim()
    if ($request['zonePassTimeZone'] -and $request['zonePassTimeZone'] -notmatch '^[A-Za-z0-9 .()+-]{1,64}$') { throw "zonePassTimeZone '$($request['zonePassTimeZone'])' is not a Windows time-zone id." }
    return [pscustomobject]@{ Request = $request; Unknown = $unknown }
}

# The packages a restore log says the feed lacks: NU1101 (no such package), NU1102 (no such version) and NU1103 (only
# a prerelease).
function Get-MissingPackages {
    param([string] $RestoreLog)
    $ids = @()
    foreach ($m in [regex]::Matches([string]$RestoreLog, 'NU110[123]:\s+Unable to find package\s+([A-Za-z0-9_.\-]+?)(?:\.\s|\s+with version|\s*$)')) {
        $ids += $m.Groups[1].Value
    }
    return @($ids | Sort-Object -Unique)
}

# The packages a restore took in another version than a project asks for, because the feed has only that one. NU1603
# is a warning, so the restore succeeds and the tests would run on something the commit does not name.
# "NU1603: A depends on B (>= 1.2.0) but B 1.2.0 was not found. An approximate best match of B 1.3.0 was resolved."
# Newer SDKs end it with "B 1.3.0 was resolved instead."
function Get-ApproximatedPackages {
    param([string] $RestoreLog)
    $ids = @()
    foreach ($m in [regex]::Matches([string]$RestoreLog, 'NU1603:[^\r\n]*?\bbut\s+''?([A-Za-z0-9_.\-]+?)''?\s+\S+\s+was not found')) { $ids += $m.Groups[1].Value }
    return @($ids | Sort-Object -Unique)
}

# Read from the syntax tree, so that a comment or a text that names -SelfTest does not count.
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

# -like, because these are patterns that the caller wrote as patterns. An empty list selects everything.
function Test-SelfTestSelected {
    param([string] $RelativePath, [string[]] $Include)
    $includeList = @($Include | Where-Object { $_ })
    if ($includeList.Count -eq 0) { return $true }
    foreach ($pattern in $includeList) {
        if ($RelativePath -like $pattern) { return $true }
    }
    return $false
}

# The verdict of the run, from what each part reported.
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

function Invoke-SelfTest {
    # Loaded here and nowhere else: this script goes to the VM without ScriptHelpers.ps1, and never runs with
    # -SelfTest there.
    . (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
    Start-SelfTest

    Write-Host "Invoke-BuildVmRun.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). It starts no process, and writes one temporary file."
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
    Write-Host '== the suite in two halves, side by side =='
    $halves = @(Get-SuiteHalves '')
    Assert-SelfTestEqual 'the whole suite is two halves' 2 $halves.Count
    Assert-SelfTestEqual 'their filters are one condition and its opposite, so each test is in exactly one' @('Category!=Live&FullyQualifiedName!~OutlookAI.McpServer.Tests.T3.', 'Category!=Live&FullyQualifiedName~OutlookAI.McpServer.Tests.T3.') @($halves | ForEach-Object { $_.Filter })
    Assert-SelfTestEqual 'and differ in nothing else' $halves[1].Filter $halves[0].Filter.Replace('FullyQualifiedName!~', 'FullyQualifiedName~')
    Assert-SelfTestEqual 'each writes a TRX file and a log of its own, in a folder of its own' @('suite.trx', 't3\suite-t3.trx', 'test', 'test-t3') @($halves[0].Trx, $halves[1].Trx, $halves[0].Name, $halves[1].Name)
    $one = @(Get-SuiteHalves 'FullyQualifiedName~T3.Foo')
    Assert-SelfTestEqual 'a request''s filter keeps the suite in one piece, into suite.trx' '1|Category!=Live&(FullyQualifiedName~T3.Foo)|suite.trx' ('{0}|{1}|{2}' -f $one.Count, $one[0].Filter, $one[0].Trx)
    Assert-SelfTestEqual 'a half that ran green passed, one with a failing test failed' 'passed|failed' ('{0}|{1}' -f (Get-SuiteHalfState $false $true 0), (Get-SuiteHalfState $false $true 1))
    $counted = { param($line, $code = 0, $late = $false) Test-SelfTestPassed $code $late "  OK   one`r`n`r`n$line`r`n" }
    Assert-SelfTestEqual 'a self-test passes on exit code 0 and a count without a failure' 'True|True' "$(& $counted '12 assertion(s), 0 failure(s).')|$(& $counted '12 assertion(s), 0 failure(s); a note.')"
    Assert-SelfTestEqual 'never on exit code 0 alone: a failure in the count, no count, or a count of nothing fails it' 'False|False|False' "$(& $counted '12 assertion(s), 1 failure(s).')|$(& $counted '')|$(& $counted '0 assertion(s), 0 failure(s).')"
    Assert-SelfTestEqual 'nor on a clean count with another exit code, or past its time' 'False|False' "$(& $counted '12 assertion(s), 0 failure(s).' 1)|$(& $counted '12 assertion(s), 0 failure(s).' 0 $true)"
    Assert-SelfTestEqual 'of two counts the last one is its own' 'True|False' "$(& $counted "1 assertion(s), 1 failure(s).`r`n12 assertion(s), 0 failure(s).")|$(& $counted "1 assertion(s), 0 failure(s).`r`n12 assertion(s), 2 failure(s).")"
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
    Write-Host '== the zone pass =='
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
    Assert-SelfTestEqual 'no TRX file after a clean exit that matched no test: none-selected' 'none-selected' (ZoneState -TrxPresent $false -NoTestMatched $true).State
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
    Assert-SelfTestEqual 'and never through Add-Content, whose handle shuts every reader out' 0 $sayAddContent

    Write-Host ''
    Write-Host '== a step''s log is read while another process still holds it =='
    $held = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-held-' + [Guid]::NewGuid().ToString('N') + '.txt')
    $writer = [System.IO.File]::Open($held, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes('Passed!  - Failed:     0')
        $writer.Write($bytes, 0, $bytes.Length)
        $writer.Flush()
        $refused = $false
        try { [void][System.IO.File]::ReadAllText($held) } catch { $refused = $true }
        Assert-SelfTestEqual 'ReadAllText refuses a file that is still open to write' $true $refused
        Assert-SelfTestEqual 'Read-LogFile reads it' 'Passed!  - Failed:     0' (Read-LogFile $held)
    }
    finally {
        $writer.Dispose()
        Remove-Item -LiteralPath $held -Force
    }
    $logText = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-LogText' }, $true))
    Assert-SelfTestEqual 'and every step''s log is read with it' $true ($logText.Count -eq 1 -and $logText[0].Body.Extent.Text.Contains('Read-LogFile $f') -and -not $logText[0].Body.Extent.Text.Contains('ReadAllText'))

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

# ---- The guard, before anything else ----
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

This builds a revision and executes its test code. That runs on the build VMs alone, whose computer
names start with OAI-BUILD: not on the maintainer's workstation, and not on the Outlook guests.
Testbed/host/Invoke-TestsOnBuildVm.ps1 is how to run it. Do not 'fix' this by widening either
default; the defaults are the guard.
"@
}

Assert-TestbedGuestLocal

# ---- From here on only on the build VM ----
if (-not $PSBoundParameters.ContainsKey('RequestPath')) { $RequestPath = Join-Path $RunRoot 'request.json' }
$ResultsDir = Join-Path $RunRoot 'results'
$SourceZip = Join-Path $RunRoot 'Source.zip'
$SourceRoot = Join-Path $RunRoot 'src'
$SelfTestRoot = Join-Path $RunRoot 'src-selftests'
$OfflineConfig = Join-Path $RunRoot 'NuGet.offline.config'
$RunLog = Join-Path $ResultsDir 'run.log'
$RunJson = Join-Path $ResultsDir 'run.json'
$ResultsZip = Join-Path $RunRoot 'results.zip'
# The private list of personal data: where the host puts it, under the name Invoke-TestsOnBuildVm.ps1 gives it, and
# where the guard reads it, in the .work folder of the self-tests' copy.
$StagedPrivateList = Join-Path $RunRoot 'personal-data\identifiers.json'
$PlacedPrivateList = Join-Path $SelfTestRoot '.work\personal-data\identifiers.json'
$DoneFile = Join-Path $RunRoot 'done.txt'

foreach ($stale in @($ResultsZip, $DoneFile)) {
    if (Test-Path -LiteralPath $stale) { Remove-Item -LiteralPath $stale -Force }
}
if (Test-Path -LiteralPath $ResultsDir) { Remove-Item -LiteralPath $ResultsDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $ResultsDir | Out-Null

function Write-RunLog([string] $m) {
    # In UTC, so that the zone pass does not move the clock of this log.
    $line = "[{0:HH:mm:ss}] {1}" -f [DateTime]::UtcNow, $m
    Write-Host $line
    # Through a stream that lets others read and write, and never with Add-Content: in Windows PowerShell 5.1 that
    # shuts out every reader while it writes, and fails itself while somebody reads. The host follows this log while
    # it grows. UTF-8 without a byte order mark. Tried again when a scanner holds the file for a moment.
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

# How this script starts a program: output and errors to a file each, a time limit, and everything it started stopped
# at the limit. .Handle is read first, because Start-Process -PassThru otherwise loses the exit code.
# Each gets a hidden console of its own, because three run at once. A console's code page belongs to all that share
# it, and "dotnet test" sets it to UTF-8 while it runs; a self-test that talks to a program of its own through that
# console would then send it a byte order mark.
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

    # Start-Process joins the list with spaces and quotes nothing.
    $quoted = @()
    foreach ($a in $Arguments) {
        if ($a -match '[\s&|()]') { $quoted += ('"' + $a + '"') } else { $quoted += $a }
    }
    $startArgs = @{
        FilePath               = $FilePath
        ArgumentList           = $quoted
        RedirectStandardOutput = $out
        RedirectStandardError  = $err
        WindowStyle            = 'Hidden'
        PassThru               = $true
    }
    if ($WorkingDirectory) { $startArgs['WorkingDirectory'] = $WorkingDirectory }
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $process = Start-Process @startArgs
    $null = $process.Handle
    # What it starts inherits this priority.
    if ($BelowNormal) { try { $process.PriorityClass = 'BelowNormal' } catch { } }
    return [pscustomobject]@{ Process = $process; Clock = $clock; TimeoutSeconds = $TimeoutSeconds; Out = $out; Err = $err }
}

# The time limit counts from the step's start, so what this script did meanwhile gives it no extra time. The seconds
# are the process's own.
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

# Starts a step and waits for it.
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
            $chunk = Read-LogFile $f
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

# What goes into run.json, filled in part by part and written once, at the end.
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
        # A zip that failed halfway holds the files it got so far, and the host would take those for all of them.
        # Without a zip the host reads the results one by one.
        Write-RunLog "could not zip the results: $($_.Exception.Message) - the host reads them one by one"
        try { if (Test-Path -LiteralPath $ResultsZip) { Remove-Item -LiteralPath $ResultsZip -Force } }
        catch { Write-RunLog "and could not remove the partial zip: $($_.Exception.Message)" }
    }
    # Last, because the host waits for this file.
    Set-Content -LiteralPath $DoneFile -Value ([string]$Verdicts[$Verdict]) -Encoding ASCII
    exit $Verdicts[$Verdict]
}

# ---- The request ----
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

# ---- The machine, so that a result can be explained by what stands in run.json ----
$os = Get-CimInstance -ClassName Win32_OperatingSystem -Property Caption, Version, BuildNumber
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

# Free and committed memory, every 5 s, into results\memory.csv: it says when the VM's memory is no longer enough.
$MemoryLog = Join-Path $ResultsDir 'memory.csv'
Set-Content -LiteralPath $MemoryLog -Value 'time,freeMB,committedMB' -Encoding ASCII
$memoryJob = Start-Job -ArgumentList $MemoryLog -ScriptBlock {
    param($path)
    while ($true) {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -Property FreePhysicalMemory, TotalVirtualMemorySize, FreeVirtualMemory
        Add-Content -LiteralPath $path -Encoding ASCII -Value ('{0:HH:mm:ss},{1},{2}' -f (Get-Date), [int]($os.FreePhysicalMemory / 1024), [int](($os.TotalVirtualMemorySize - $os.FreeVirtualMemory) / 1024))
        Start-Sleep -Seconds 5
    }
}

$env:MSBUILDDISABLENODEREUSE = '1'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_NOLOGO = '1'
# What allows a live test to run is never set here.
if ($env:OUTLOOKAI_LIVE_OPT_IN) { Write-RunLog 'OUTLOOKAI_LIVE_OPT_IN was set in this environment; it is cleared for this run.'; $env:OUTLOOKAI_LIVE_OPT_IN = $null }

# ---- 1. Unpack ----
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

# ---- 2 to 4. Restore, build, test ----
if (-not $request['skipSuite']) {
    $projectFull = Join-Path $SourceRoot $TestProject
    if (-not (Test-Path -LiteralPath $projectFull)) { Write-RunLog "REFUSED: the revision has no $TestProject."; Complete-Run 'REFUSED' }
    if (-not (Test-Path -LiteralPath $dotnetExe)) { Write-RunLog "SUITE-BROKEN: no dotnet at $dotnetExe - this VM's base checkpoint has no SDK."; $record['notes'] += "no dotnet at $dotnetExe"; Complete-Run 'SUITE-BROKEN' }

    # Outside the source, so that the commit is built exactly as it is. Without <clear/> an inherited nuget.org source
    # would make every restore wait for a network that is not there.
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
    # Another version than the commit asks for counts as missing, until the host has staged this commit's own packages.
    # After that it is what nuget.org gives as well, so it is noted and the run goes on.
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
        # With the compiler server, which McpServer/Directory.Build.props switches off elsewhere: here nobody else
        # needs the processors. It is ended after the build, so that the tests have its memory.
        $build = Invoke-LoggedStep -FilePath $dotnetExe -Arguments @('build', $projectFull, '-c', $request['configuration'], '--no-restore', '-nodeReuse:false', '-p:UseSharedCompilation=true') -LogName 'build' -TimeoutSeconds ($request['buildTimeoutMinutes'] * 60) -WorkingDirectory $SourceRoot
        Get-Process -Name 'VBCSCompiler' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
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

    # Started here and waited for below, once the self-tests have run beside it.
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

# ---- 5. The self-tests, also when the build failed ----
#
# Below normal priority, because some of the tests beside them hold an answer to a number of seconds.
$script:selfTestsFailed = 0
$selfTestSeconds = 0.0
$selfTestsWaiting = @()

function Invoke-SelfTestScripts([object[]] $Scripts, [bool] $BesideTheSuite) {
    foreach ($c in $Scripts) {
        $logName = 'selftests\' + ($c.Relative -replace '[\\/:]', '_')
        $step = Start-LoggedStep -FilePath (Join-Path $PSHOME 'powershell.exe') -Arguments @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $c.Full, '-SelfTest') -LogName $logName -TimeoutSeconds $request['selfTestTimeoutSeconds'] -WorkingDirectory $SelfTestRoot -BelowNormal $BesideTheSuite
        $r = Wait-LoggedStep $step
        $lastLine = ''
        $text = Get-LogText $r
        $ok = Test-SelfTestPassed $r.ExitCode $r.TimedOut $text
        if (-not $ok) { $script:selfTestsFailed++ }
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
    # Into this copy's .work folder, where the guard looks, and not among the results, which the host fetches.
    if (Test-Path -LiteralPath $StagedPrivateList -PathType Leaf) {
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $PlacedPrivateList) | Out-Null
        Move-Item -LiteralPath $StagedPrivateList -Destination $PlacedPrivateList -Force
        $record['privateList'] = 'placed'
        Write-RunLog 'personal data: the staged private list is in place for the self-tests; it is not in the results'
    }
    else { Write-RunLog 'personal data: no private list was staged - check-personal-data will not check the known identifiers' }
    # An empty .git folder. The archive has none and the VM has no git, and Testbed/host/New-LiveTestSettings.ps1
    # -SelfTest tells a working tree by it. Never in the tree that is built: the SDK would read it as a repository.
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
    $selected = @($candidates | Where-Object { Test-SelfTestSelected $_.Relative $request['selfTestInclude'] })
    # Those that need the machine to themselves come last, also in the numbering.
    $selfTestsBeside = @($selected | Where-Object { -not (Get-AloneReason $_.Relative) })
    $selfTestsWaiting = @($selected | Where-Object { Get-AloneReason $_.Relative })
    $n = 0
    foreach ($c in @($selfTestsBeside) + @($selfTestsWaiting)) { $n++; $c.Number = $n; $c.Of = $selected.Count }
    Write-RunLog ("self-tests: {0} script(s) declare -SelfTest; {1} selected, {2} kept for when the suite has ended" -f $candidates.Count, $selected.Count, $selfTestsWaiting.Count)
    Invoke-SelfTestScripts $selfTestsBeside ($halvesRunning.Count -gt 0)
    $selfTestSeconds += ((Get-Date) - $t0).TotalSeconds
}
elseif ($request['skipSelfTests']) {
    Write-RunLog 'self-tests: skipped by the request'
}

# ---- 4, its end. Nothing below starts before both halves have ended. ----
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

# The self-tests that need the machine to themselves. After them the private list leaves the self-tests' copy.
if ($selfTestsWaiting.Count -gt 0) {
    $t0 = Get-Date
    Invoke-SelfTestScripts $selfTestsWaiting $false
    $selfTestSeconds += ((Get-Date) - $t0).TotalSeconds
}
if (-not $request['skipSelfTests'] -and $restoreState -ne 'missing') { $record['phases']['selfTests'] = [ordered]@{ seconds = [math]::Round($selfTestSeconds, 1); run = @($record['selfTests']).Count; failed = $script:selfTestsFailed } }
if (Test-Path -LiteralPath (Split-Path -Parent $PlacedPrivateList)) {
    Remove-Item -LiteralPath (Split-Path -Parent $PlacedPrivateList) -Recurse -Force
}

# ---- 6. The zone pass. Last, because the zone is the whole machine's and nothing may run beside it. ----

# The zone that a process started now sees, as the next test host will. This process keeps the zone it started with.
function Get-ZoneOfANewProcess([string] $LogName) {
    $probe = Invoke-LoggedStep -FilePath (Join-Path $PSHOME 'powershell.exe') -Arguments @('-NoProfile', '-NonInteractive', '-Command', '[System.TimeZoneInfo]::Local.Id') -LogName $LogName -TimeoutSeconds 60
    if ($probe.TimedOut -or $probe.ExitCode -ne 0) { throw "a new process could not say its zone (exit $($probe.ExitCode), timed out: $($probe.TimedOut))" }
    return (Read-LogFile $probe.Out).Trim()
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
        # Whatever happened above, because run.json says that the run was in this zone.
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

# ---- 7. The verdict ----
Complete-Run (Get-RunVerdict -Restore $restoreState -Build $buildState -Suite $suiteState -SelfTestsFailed $script:selfTestsFailed -ZonePass $zonePassState)
