# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Invoke-TestsOnBuildVm.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions, and looks up in the script's text what it cannot run. No Hyper-V, no git, no VM and no credential.
#>

# $ScriptPath is the script it tests. Returns 0 when every check held.
function Invoke-SelfTest([string] $ScriptPath) {
    Start-SelfTest
    $ownText = [System.IO.File]::ReadAllText($ScriptPath)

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
    # The run: what follows the -SelfTest line.
    $mainCode = $ownText.Substring($ownText.LastIndexOf('if ($SelfTest) {'))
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
    Assert-SelfTestEqual 'a lease that is not a build run''s holds a member back only while its process lives' 1 $leaseDecisions
    Assert-SelfTestEqual 'a run and the janitor release a lease with the reason it was taken with' $true ($mainCode.Contains('-VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $runId"') -and $mainCode.Contains('-VMName $BuildVmName -Release -Reason "$LeaseReasonPrefix $JanitorRunId"'))
    $janitorText = $mainCode.Substring($mainCode.IndexOf('$janitorLock = Enter-RunnerLock'), $mainCode.IndexOf("Write-History `"janitor `$JanitorRunId") - $mainCode.IndexOf('$janitorLock = Enter-RunnerLock'))
    $leasedAt = $janitorText.IndexOf("'Set-TestbedLease.ps1') -VMName `$BuildVmName -Minutes")
    Assert-SelfTestTrue 'a janitor leases the VM before it asks for it or restores it, so that it never restores over somebody who leased it since' ($leasedAt -gt 0 -and $leasedAt -lt $janitorText.IndexOf('$vm = Get-BuildVm') -and $leasedAt -lt $janitorText.IndexOf('Restore-BaseAndSave'))
    Assert-SelfTestTrue 'and lets go only of a lease it took' $mainCode.Contains('if ($janitorLeased) {')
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
    $oneSkip = ConvertFrom-TrxText ($trxText -replace 'outcome="Failed"', 'outcome="Passed"' -replace 'outcome="Timeout"', 'outcome="Passed"')
    $green = ConvertFrom-TrxText ($trxText -replace 'outcome="(Failed|Timeout|NotExecuted)"', 'outcome="Passed"')
    $empty = ConvertFrom-TrxText '<TestRun xmlns="http://microsoft.com/schemas/VisualStudio/TeamTest/2010"><Results /></TestRun>'
    Assert-SelfTestEqual 'a green suite and green self-tests is PASS' 'PASS' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a failed test is FAIL even if the guest said PASS' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $trx -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    $skipped = Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $oneSkip -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0
    Assert-SelfTestEqual 'a skipped test is FAIL, though the guest said PASS, and the why says so' 'FAIL|1 test(s) were skipped' ('{0}|{1}' -f $skipped.Verdict, $skipped.Why)
    Assert-SelfTestEqual 'a filter that selected nothing is FAIL, not PASS' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $empty -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'a requested suite with no TRX is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $null -SuiteRequested $true -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    $half = Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 0 -TrxFaults @((Get-SuiteTrxFault 't3\suite-t3.trx' $null 2))
    Assert-SelfTestEqual 'half a suite is FAIL, however green, and says which half is missing' 'FAIL|True' ('{0}|{1}' -f $half.Verdict, $half.Why.Contains('t3\suite-t3.trx did not come back'))
    Assert-SelfTestEqual 'a half that came back with no test in it is as good as missing; a narrowed suite of none has its own words, and one with tests has no fault' 'b.trx holds no test||' ('{0}|{1}|{2}' -f (Get-SuiteTrxFault 'b.trx' $empty 2), (Get-SuiteTrxFault 'suite.trx' $empty 1), (Get-SuiteTrxFault 'suite.trx' $green 2))
    Assert-SelfTestEqual 'a failed self-test is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'FAIL' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 5 -SelfTestsFailed 1).Verdict
    Assert-SelfTestEqual 'self-tests only, none selected, is FAIL' 'FAIL' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $null -SuiteRequested $false -SelfTestsRun 0 -SelfTestsFailed 0).Verdict
    Assert-SelfTestEqual 'self-tests only, all green, is PASS' 'PASS' (Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $null -SuiteRequested $false -SelfTestsRun 3 -SelfTestsFailed 0).Verdict
    $ranTests = @('Testbed/host/Restart-Guest.ps1', 'Testbed/guest/Seed-Corpus.ps1')
    Assert-SelfTestEqual 'a pattern of -SelfTestInclude that no self-test answers to is found, beside others that are answered' 'Testbed/host/Restart-Guests.ps1' (@(Get-UnmatchedPatterns @('Testbed/host/Restart-Guests.ps1', 'Testbed/guest/*') $ranTests) -join ',')
    Assert-SelfTestEqual 'and none when every one is, or none was given' '0 0' "$(@(Get-UnmatchedPatterns @('Testbed/host/Restart-Guest.ps1', 'Testbed/guest/*') $ranTests).Count) $(@(Get-UnmatchedPatterns @() $ranTests).Count)"
    $misnamed = Get-HostVerdict -GuestVerdict 'PASS' -InfraError '' -Trx $green -SuiteRequested $true -SelfTestsRun 1 -SelfTestsFailed 0 -NoSelfTestFor @('Testbed/host/Restart-Guests.ps1')
    Assert-SelfTestEqual 'it fails the run, a green suite beside it or not, and is named' "FAIL|no self-test matches 'Testbed/host/Restart-Guests.ps1', which -SelfTestInclude named" "$($misnamed.Verdict)|$($misnamed.Why)"
    Assert-SelfTestTrue 'the run asks that of every run with self-tests' ($mainCode.Contains('if (-not $SkipSelfTests) { $noSelfTestFor = @(Get-UnmatchedPatterns $SelfTestInclude @($selfTests | ForEach-Object { [string]$_.path })) }') -and $mainCode.Contains('-TrxFaults $trxFaults -NoSelfTestFor $noSelfTestFor'))
    Assert-SelfTestTrue 'and the summary''s first line says when the VM was not put back or not saved, whatever the verdict' ([regex]::Matches($mainCode, '\$notAtRest = "\$BuildVmName ').Count -eq 2 -and $mainCode.Contains('if ($notAtRest) { $headline += '))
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
        $s = New-RunSummary -RunId '20261003-091919-d7e58af90183' -Verdict $v -Revision ([ordered]@{ ref = 'HEAD' }) -Filter 'Category!=Live' -Trx $Trx -SelfTests $SelfTests -GuestVerdict 'FAIL' -HostError '' -BuildErrors $BuildErrors -PackagesStaged $false -Timings ([ordered]@{ total = 1.0 }) -GuestPhases ([ordered]@{}) -Results 'C:\x' -Vm 'OutlookAI-Build2'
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
    Assert-SelfTestEqual 'and the why names the zone it failed in' $true ((ZoneVerdict -GuestVerdict 'FAIL' -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure).Why.EndsWith(" in $ZonePassTimeZone"))
    $zoneSkip = ZoneVerdict -ZoneTrx $oneSkip
    Assert-SelfTestEqual 'a test skipped only in the zone pass is FAIL, in its zone' "FAIL|1 test(s) were skipped in $ZonePassTimeZone" ('{0}|{1}' -f $zoneSkip.Verdict, $zoneSkip.Why)
    Assert-SelfTestEqual 'what both passes missed is named for both' '2 test(s) did not pass and 1 test(s) were skipped; 1 test(s) did not pass and 1 test(s) were skipped in W. Europe Standard Time' (ZoneVerdict -GuestVerdict 'FAIL' -Trx $trx -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure).Why
    Assert-SelfTestEqual 'a zone pass that selected no test is no failure - an older revision marks none' 'PASS' (ZoneVerdict -ZonePass (ZoneRecord 'none-selected' 'no test this run selects is marked TimeZone=Machine') -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'nor is one whose TRX file holds no test' 'PASS' (ZoneVerdict -ZoneTrx $empty).Verdict
    Assert-SelfTestEqual 'a zone pass that could not switch the zone is FAIL, saying why' 'FAIL|True' ('{0}|{1}' -f (ZoneVerdict -GuestVerdict 'SUITE-BROKEN' -ZonePass (ZoneRecord 'broken' 'the VM did not reach the zone: Access is denied') -ZoneTrx $null).Verdict, (ZoneVerdict -GuestVerdict 'SUITE-BROKEN' -ZonePass (ZoneRecord 'broken' 'the VM did not reach the zone: Access is denied') -ZoneTrx $null).Why.Contains('did not complete: the VM did not reach the zone'))
    Assert-SelfTestEqual 'and a broken suite with a zone pass that never ran is still the suite''s fault' 'the suite hung, crashed or left no TRX file' (ZoneVerdict -GuestVerdict 'SUITE-BROKEN' -Trx $null -ZonePass (ZoneRecord 'skipped' 'the suite did not run to its end') -ZoneTrx $null).Why
    Assert-SelfTestEqual 'a requested zone pass that left no record is FAIL' 'FAIL' (ZoneVerdict -ZonePass $null -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'one that ran and brought back no TRX file is FAIL' 'FAIL' (ZoneVerdict -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'one that did not run although the suite did is FAIL' 'FAIL' (ZoneVerdict -ZonePass (ZoneRecord 'skipped' 'the suite did not run to its end') -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'a run that asked for none is judged without one' 'PASS' (ZoneVerdict -Requested $false -ZonePass $null -ZoneTrx $null).Verdict
    Assert-SelfTestEqual 'a run that did not finish, whose zone TRX came back failing, is FAIL - a test that failed failed' 'FAIL' (ZoneVerdict -GuestVerdict '' -InfraError $unfinished -ZonePass $null -ZoneTrx $zoneOneFailure).Verdict
    $z = New-RunSummary -RunId '20261117-120000-0123456789ab' -Verdict (ZoneVerdict -GuestVerdict 'FAIL' -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure) -Revision ([ordered]@{ ref = 'HEAD' }) -Filter 'Category!=Live' -Trx $green -SelfTests @() -GuestVerdict 'FAIL' -HostError '' -BuildErrors @() -PackagesStaged $false -Timings ([ordered]@{ total = 1.0 }) -GuestPhases ([ordered]@{}) -Results 'C:\x' -ZonePassRequested $true -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure
    $j = $z | ConvertTo-Json -Depth 6
    Assert-SelfTestEqual 'summary.json: the zone pass''s one failed test is an array of one' $true ($j -match '"zonePass":\s*\{[\s\S]*"failed":\s*\[\s*\{')
    Assert-SelfTestEqual 'and reads back as one, with its zone, state and counts' "1|$ZonePassTimeZone|failed|4" ('{0}|{1}|{2}|{3}' -f @(($j | ConvertFrom-Json).zonePass.failed).Count, ($j | ConvertFrom-Json).zonePass.timeZone, ($j | ConvertFrom-Json).zonePass.state, ($j | ConvertFrom-Json).zonePass.suite.total)
    Assert-SelfTestEqual 'and its one skipped test an array of one' 1 @(($j | ConvertFrom-Json).zonePass.skipped).Count
    Assert-SelfTestEqual 'and it ran every self-test' $false ($j | ConvertFrom-Json).selfTests.narrowed
    $j = (New-RunSummary -RunId '20261117-120000-0123456789ab' -Verdict (ZoneVerdict) -Revision ([ordered]@{ ref = 'HEAD' }) -Filter '' -Trx $null -SelfTests @() -SelfTestsNarrowed $true -GuestVerdict 'PASS' -HostError '' -BuildErrors @() -PackagesStaged $false -Timings ([ordered]@{ total = 1.0 }) -GuestPhases ([ordered]@{}) -Results 'C:\x') | ConvertTo-Json -Depth 6
    Assert-SelfTestEqual 'a run of only some self-tests says so, because the release counts them' $true ($j | ConvertFrom-Json).selfTests.narrowed
    Assert-SelfTestEqual 'a run that asked for no zone pass has none in summary.json' $true ($j -match '"zonePass":\s*null')
    $lines = @(Format-ZonePassLines -Requested $true -ZonePass (ZoneRecord 'failed') -ZoneTrx $zoneOneFailure)
    Assert-SelfTestEqual 'summary.txt: the zone pass''s counts and filter' "zone pass  ${ZonePassTimeZone}: 4 total: 2 passed, 1 failed, 1 skipped - filter Category!=Live&TimeZone=Machine" $lines[0]
    Assert-SelfTestEqual 'and the zones a new process read in it and after it' "           a new process read '$ZonePassTimeZone' in it and '$BuildVmTimeZone' after it" $lines[1]
    Assert-SelfTestEqual 'a pass that selected nothing says so' "zone pass  ${ZonePassTimeZone}: no test this run selects is marked - filter Category!=Live&TimeZone=Machine" (@(Format-ZonePassLines -Requested $true -ZonePass (ZoneRecord 'none-selected') -ZoneTrx $null)[0])
    Assert-SelfTestEqual 'a broken one says why' "zone pass  ${ZonePassTimeZone}: broken - the VM did not reach the zone: x" (@(Format-ZonePassLines -Requested $true -ZonePass (ZoneRecord 'broken' 'the VM did not reach the zone: x') -ZoneTrx $null)[0])
    Assert-SelfTestEqual 'a run without the suite has none' 'zone pass  skipped, with the suite' (@(Format-ZonePassLines -Requested $false -ZonePass $null -ZoneTrx $null)[0])
    $list = New-Object System.Collections.Generic.List[string]
    Add-TestList -Lines $list -Title 'FAILED IN THE ZONE PASS' -Tests @($zoneOneFailure.Failed) -TrxFile 'vm\trx\zone.trx'
    Assert-SelfTestEqual 'summary.txt lists the zone pass''s failed tests under their own title' 'FAILED IN THE ZONE PASS|  T1.A.Fails|      Assert.Equal() Failure' (@($list | Where-Object { $_ }) -join '|')
    $list = New-Object System.Collections.Generic.List[string]
    Add-TestList -Lines $list -Title 'FAILED TESTS' -Tests @() -TrxFile 'vm\trx\suite.trx'
    Assert-SelfTestEqual 'and adds nothing when none failed' 0 $list.Count
    Add-TestList -Lines $list -Title 'SKIPPED TESTS' -Tests @($oneSkip.Skipped) -TrxFile 'vm\trx\suite.trx'
    Assert-SelfTestEqual 'a skipped test is listed by its name' 'SKIPPED TESTS|  T1.A.Skips' (@($list | Where-Object { $_ }) -join '|')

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
    $retry = $ownText.IndexOf('$code = Invoke-GuestRun -Attempt 2')
    $restage = if ($retry -gt 0) { $ownText.LastIndexOf('if ($privateList) { Copy-Item', $retry) } else { -1 }
    Assert-SelfTestEqual 'and stages it again before a second attempt, which expands the source afresh' $true ($retry -gt 0 -and $restage -gt $ownText.LastIndexOf('Add-GuestPackages $packageFeed', $retry))
    $j = New-RunSummary -RunId 'x' -Verdict ([pscustomobject]@{ Verdict = 'PASS'; Why = '' }) -Revision ([ordered]@{}) -Filter '' -Trx $null -SelfTests @() -GuestVerdict 'PASS' -HostError '' -BuildErrors @() -PackagesStaged $false -Timings ([ordered]@{}) -GuestPhases ([ordered]@{}) -Results 'C:\x' -Vm 'OutlookAI-Build' -PersonalData $none.State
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
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref] $null, [ref] $null)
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
    function Get-RunCalls([string] $Command) {
        return @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq $Command }, $true))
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
    Assert-SelfTestEqual 'the janitor waits on its run''s process handle, and for a lock on the testbed''s files' $true ($ownText.Contains('$ended = $watched.WaitForExit(60000)') -and $runnerLock.Count -eq 1 -and $runnerLock[0].Body.Extent.Text.Contains('[void](Wait-TestbedChange)') -and -not $runnerLock[0].Body.Extent.Text.Contains('Start-Sleep'))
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
    $readyAt = $ownText.LastIndexOf('$packageFeed = Get-PackageFeed -RepoRoot $repo -Sha $sha -StoreRoot $packageStore -OutDir $feedDir -MadeBy $runId -BeforeStaging')
    $storeText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'PackageFeedStore.ps1'))
    Assert-SelfTestEqual 'and once a machine found the stored ones wanting, they are staged afresh and take their place, under the key''s lock' '1|True|True' ('{0}|{1}|{2}' -f [regex]::Matches($ownText, '-LockMinutes 1 -Fresh').Count, $storeText.Contains('elseif ($null -ne $lock) { $why = Copy-StoredPackageFeed'), ($storeText.IndexOf('try { Save-PackageFeed -StoreRoot') -gt $storeText.IndexOf('elseif ($null -ne $lock) { $why = Copy-StoredPackageFeed')))
    Assert-SelfTestEqual 'the packages are ready before the run queues for a VM, and a staging waits at the gate first' $true ($readyAt -gt 0 -and $readyAt -lt $ownText.LastIndexOf('try { $lock = Enter-PoolVm') -and $ownText.IndexOf('Wait-TestbedGate -Run $runId', $readyAt) -gt $readyAt)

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
    foreach ($mark in @('$look = Test-TestbedGate', 'if (-not $look.Go) { $gated = $true', '[System.IO.File]::Open($script:lockPath', '$start = Enter-TestbedStart -Look $look -Run $runId', 'if (-not $start.Go) { $held.Dispose()', "'Set-TestbedLease.ps1') -VMName `$name", 'Register-TestbedStart -Start $start', 'finally { Exit-TestbedStart $start }', 'finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }', '$ahead = Get-TestbedQueueTurn')) { $at[$mark] = $body.IndexOf($mark) }
    Assert-SelfTestEqual 'every turn looks at the switch and the load before it opens any member''s lock' $true ($at['$look = Test-TestbedGate'] -ge 0 -and $at['$look = Test-TestbedGate'] -lt $at['[System.IO.File]::Open($script:lockPath'])
    Assert-SelfTestEqual 'and a turn the gate holds back opens none' $true ($at['if (-not $look.Go) { $gated = $true'] -gt $at['$look = Test-TestbedGate'] -and $at['if (-not $look.Go) { $gated = $true'] -lt $at['[System.IO.File]::Open($script:lockPath'])
    Assert-SelfTestEqual 'the start is decided after the lock is had and before the lease is taken' $true ($at['$start = Enter-TestbedStart -Look $look -Run $runId'] -gt $at['[System.IO.File]::Open($script:lockPath'] -and $at['$start = Enter-TestbedStart -Look $look -Run $runId'] -lt $at["'Set-TestbedLease.ps1') -VMName `$name"])
    # Enter-PoolVm whole, on stand-ins for Hyper-V, the gate and the queue. The lease's claim is held on its first turn.
    $poolScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-enter-pool-selftest-' + [guid]::NewGuid().ToString('N'))
    $did = New-Object System.Collections.Generic.List[string]
    try {
        [void](New-Item -ItemType Directory -Path $poolScratch)
        [System.IO.File]::WriteAllText((Join-Path $poolScratch 'Set-TestbedLease.ps1'), @'
param([string] $VMName, [int] $Minutes, [string] $Reason)
$did.Add("asks for $VMName")
if (@($did | Where-Object { $_ -like 'asks*' }).Count -eq 1) { throw "the lease claim on $VMName stayed held for 60 s" }
"Leased $VMName."
'@)
        & {
            $runId = 'r1'; $Ref = 'HEAD'; $repo = 'C:\x'; $RunTimeoutMinutes = 1
            Set-Item function:local:Get-PoolVms { return [pscustomobject]@{ Name = 'OutlookAI-Build2'; Id = 'id-2' } }
            Set-Item function:local:Find-PoolVm { return [pscustomobject]@{ ProcessorCount = 4 } }
            Set-Item function:local:Use-PoolVm { $script:lockPath = Join-Path $poolScratch 'lock' }
            Set-Item function:local:Join-TestbedQueue { $did.Add('joins the queue'); return 'ticket' }
            Set-Item function:local:Exit-TestbedQueue { $did.Add('leaves it') }
            Set-Item function:local:Get-TestbedQueueTurn { return @{} }
            Set-Item function:local:Test-TestbedGate { return [pscustomobject]@{ Go = $true; Why = ''; Note = '' } }
            Set-Item function:local:Get-TestbedLease { }
            Set-Item function:local:Enter-TestbedStart { return [pscustomobject]@{ Go = $true; Why = ''; Claim = $null } }
            Set-Item function:local:Exit-TestbedStart { }
            Set-Item function:local:Register-TestbedStart { }
            Set-Item function:local:Set-TestbedWaiting { }
            Set-Item function:local:Remove-TestbedWaiting { }
            Set-Item function:local:Say { }
            # It throws when the run still has the member's lock, and when a run never gets its turn.
            Set-Item function:local:Wait-TestbedChange {
                $did.Add("waits: $($script:queueWhy)")
                if ($did.Count -gt 12) { throw 'no end to it' }
                [System.IO.File]::Open($script:lockPath, 'Open', 'ReadWrite', 'None').Dispose()
                return $true
            }
            . ([scriptblock]::Create($enterPoolVm[0].Extent.Text.Replace('$PSScriptRoot', '$poolScratch')))
            try {
                $had = Enter-PoolVm @('OutlookAI-Build2') 5
                $did.Add("has the lock: $($null -ne $had)")
                if ($null -ne $had) { $had.Dispose() }
            }
            catch { $did.Add("ends: $($_.Exception.Message)") }
        }
        Assert-SelfTestEqual 'a run that cannot have the lease at its turn lets the lock go, waits on in its old place and asks again' 'joins the queue|asks for OutlookAI-Build2|waits: the lease claim on OutlookAI-Build2 stayed held for 60 s|asks for OutlookAI-Build2|leaves it|has the lock: True' ($did -join '|')
    }
    finally { Remove-Item -LiteralPath $poolScratch -Recurse -Force -ErrorAction SilentlyContinue }
    Assert-SelfTestEqual 'a run told to wait lets the lock go' $true ($at['if (-not $start.Go) { $held.Dispose()'] -gt $at['$start = Enter-TestbedStart -Look $look -Run $runId'])
    Assert-SelfTestEqual 'its start is written once the lease is its, and the claim let go on every path' $true ($at['Register-TestbedStart -Start $start'] -gt $at["'Set-TestbedLease.ps1') -VMName `$name"] -and $at['finally { Exit-TestbedStart $start }'] -gt $at['Register-TestbedStart -Start $start'])
    Assert-SelfTestEqual 'and a run that waited is no longer listed as waiting once it stops' $true ($at['finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }'] -gt $at['finally { Exit-TestbedStart $start }'])
    Assert-SelfTestEqual 'the gate comes before the turn''s place in the queue, so a turn it holds back keeps the ticket and touches nothing else' $true ($at['$look = Test-TestbedGate'] -ge 0 -and $at['$look = Test-TestbedGate'] -lt $at['$ahead = Get-TestbedQueueTurn'] -and $at['$ahead = Get-TestbedQueueTurn'] -lt $at['[System.IO.File]::Open($script:lockPath'])
    $raised = [regex]::Matches($ownText, '(?m)^\s*(?:finally \{ )?(try \{ \$lock = Enter-PoolVm|Set-TestbedRunnerPriority \$(?:true|false)|try \{ \$packageFeed = Get-PackageFeed|\$lock\.Dispose\(\))')
    Assert-SelfTestEqual 'the runner is at normal priority from the machine it takes to the one it lets go, but for a staging meanwhile' 'try { $lock = Enter-PoolVm|Set-TestbedRunnerPriority $true|Set-TestbedRunnerPriority $false|try { $packageFeed = Get-PackageFeed|Set-TestbedRunnerPriority $true|$lock.Dispose()|Set-TestbedRunnerPriority $false' (@($raised | ForEach-Object { $_.Groups[1].Value }) -join '|')
    Assert-SelfTestEqual 'the gate''s time is apart from the queue''s in summary.txt''s time line' $true ($ownText.Contains("foreach (`$k in @('gate', 'queue', "))

    Write-Host ''
    Write-Host '== the runner, the guest script and testbed.json agree =='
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
    Assert-SelfTestEqual 'it writes the TRX files the runner reads: one for a narrowed suite, then the whole suite''s two' (@(@(Get-SuiteTrxFiles 'FullyQualifiedName~X') + @(Get-SuiteTrxFiles '')) -join '|') ($written -join '|')
    Assert-SelfTestEqual 'it reads the zone pass''s zone from the request the runner writes' $true ($guestText.Contains('zonePassTimeZone') -and $guestText.Contains('Set-TimeZone -Id $zone'))

    Write-Host ''
    Write-Host 'NOT COVERED HERE, because it needs Hyper-V and the VM: the lock, the lease, the restore, the resume,'
    Write-Host 'PowerShell Direct, the copy, the detached guest run, the package staging and the fetch. A real run covers them.'
    return (Complete-SelfTest)
}
