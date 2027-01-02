# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Invoke-LiveTierOnGuest.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions, and looks up in the script's text what it cannot run. No Hyper-V, no git, no guest and no credential.
#>

# $ScriptPath is the script it tests. Returns 0 when every check held.
function Invoke-SelfTest([string] $ScriptPath) {
    Start-SelfTest
    $repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    Write-Host "Invoke-LiveTierOnGuest.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No Hyper-V, no git, no guest, no credential."

    Write-Host '== the guests =='
    $i = Get-GuestFacts 'OutlookAI-Indexed'
    Assert-SelfTestEqual 'the indexed guest is a test guest, resting on its frozen checkpoint' @('OAI-INDEXED', 'True', 'CP-24C-FROZEN-CLOCK') @($i.ComputerName, $i.Indexed, $i.Checkpoint)
    $u = Get-GuestFacts 'outlookai-unindexed'
    Assert-SelfTestEqual 'the unindexed guest is one, in any case' @('OutlookAI-Unindexed', 'OAI-UNINDEXED', 'False') @($u.Name, $u.ComputerName, $u.Indexed)
    Assert-SelfTestEqual 'the unindexed guest rests on its frozen checkpoint' 'CP-18B-FROZEN-CLOCK' $u.Checkpoint
    Write-Host '== their clones (TestbedPool.ps1) =='
    Assert-SelfTestEqual 'every source of the two guest pools is a guest here, and nothing else is but the Exchange VM' ((@($TestbedPools['indexed'][0], $TestbedPools['unindexed'][0], 'OutlookAI-Exchange') | Sort-Object) -join '|') ((@($Guests.Keys) | Sort-Object) -join '|')
    foreach ($kindName in @('Indexed', 'Unindexed')) {
        $members = @(Get-KindMembers $kindName)
        $source = Get-GuestFacts $members[0]
        Assert-SelfTestEqual "-Kind $kindName tries the source first" $source.Name $members[0]
        foreach ($clone in @($members | Select-Object -Skip 1)) {
            $f = Get-GuestFacts $clone
            Assert-SelfTestEqual "$clone is a test guest: its source's facts under its own name" "$clone|$($source.Name)|$kindName|$($source.ComputerName)|$($source.Indexed)|$($source.Checkpoint)" ("{0}|{1}|{2}|{3}|{4}|{5}" -f $f.Name, $f.Source, $f.Kind, $f.ComputerName, $f.Indexed, $f.Checkpoint)
        }
    }
    $c = Get-GuestFacts 'outlookai-indexed3'
    Assert-SelfTestEqual 'a clone named in another case is the clone, spelled as the pool spells it' 'OutlookAI-Indexed3|OutlookAI-Indexed' "$($c.Name)|$($c.Source)"
    Assert-SelfTestEqual 'a clone the pool does not list is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Indexed9'))
    Assert-SelfTestEqual 'a build clone is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Build2'))
    $xe = Get-GuestFacts 'OutlookAI-Exchange'
    Assert-SelfTestEqual 'the Exchange VM is a guest of its own, no pool''s and never cloned' 'OutlookAI-Exchange|OutlookAI-Exchange|Exchange|True' "$($xe.Name)|$($xe.Source)|$($xe.Kind)|$($xe.Exchange)"
    $threw = $false; try { [void](Get-KindMembers 'Exchange') } catch { $threw = $true }
    Assert-SelfTestEqual 'there is no third kind' $true $threw
    $runner = [System.IO.File]::ReadAllText($ScriptPath)
    # The run: what follows the -SelfTest line.
    $runCode = $runner.Substring($runner.LastIndexOf('if ($SelfTest) {'))
    Assert-SelfTestEqual 'a clone''s settings are rendered from its source''s section' $true $runner.Contains("'New-LiveTestSettings.ps1') -VMName `$facts.Source")
    Assert-SelfTestEqual 'a lease is taken and renewed in one place, which reads and writes it in one step and throws while it is somebody else''s' '1|0' ("{0}|{1}" -f [regex]::Matches($runCode, [regex]::Escape("'Set-TestbedLease.ps1') -VMName `$Name -Minutes")).Count, [regex]::Matches($runCode, 'Enter-TestbedLeaseClaim').Count)
    Write-Host '== a frozen start =='
    Assert-SelfTestEqual 'a frozen start is verified and handed Outlook as 9a would, not restarted or rebuilt' @('frozen-clock guard', 'Outlook NOT elevated') (Get-PrepareSteps -StartIsFrozen $true -SkipHubReset $false)
    Assert-SelfTestEqual 'and -SkipHubReset changes nothing there' @('frozen-clock guard', 'Outlook NOT elevated') (Get-PrepareSteps -StartIsFrozen $true -SkipHubReset $true)
    $hubReset = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Reset-HubPopulation.ps1'))
    Assert-SelfTestEqual 'the profile a frozen start opens is the one step 9a opens' $true $hubReset.Contains("[string] `$TierProfileName = '$TierProfileName'")
    Assert-SelfTestEqual 'an unfrozen start is restarted and its hub rebuilt' @('restart', 'hub rebuild') (Get-PrepareSteps -StartIsFrozen $false -SkipHubReset $false)
    Assert-SelfTestEqual 'an unfrozen start with -SkipHubReset is only restarted' 'restart' (Get-PrepareSteps -StartIsFrozen $false -SkipHubReset $true)
    Write-Host '== a signature setting before Outlook starts =='
    Assert-SelfTestEqual 'a frozen start makes the setting between the clock guard and Outlook''s start' @('frozen-clock guard', 'signature setting GroupPolicy, before Outlook starts', 'Outlook NOT elevated') (Get-PrepareSteps -StartIsFrozen $true -SkipHubReset $false -SignatureSettings 'GroupPolicy')
    Assert-SelfTestEqual 'no step asked for is no refusal' '' (Get-SignatureSettingsRefusal '' $true $false 'G' 'F')
    Assert-SelfTestEqual 'a frozen start of an Outlook guest may take it' '' (Get-SignatureSettingsRefusal 'Preference' $false $true '' '')
    Assert-SelfTestEqual 'refused on the Exchange VM' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $true $true '' '') -like '*Exchange VM*')
    Assert-SelfTestEqual 'refused with a green checkpoint, which would keep it' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $false $true 'CP-GREEN' '') -like '*-GreenCheckpoint*')
    Assert-SelfTestEqual 'refused with -Filter' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $false $true '' 'Category=Live') -like '*-Filter*')
    Assert-SelfTestEqual 'refused from a start that is not frozen' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $false $false '' '') -like '*not frozen*')
    $f = Get-LiveFilter $false '' '' $false 'GroupPolicy'
    Assert-SelfTestEqual 'the run is narrowed to the test that measures what Outlook inserts' @("Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex&FullyQualifiedName~$SignatureInsertsTest", 'True') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'and with -SignatureDialog to the dialog''s test' $true ((Get-LiveFilter $false '' '' $false 'GroupPolicy' $true).Filter.EndsWith("&FullyQualifiedName~$SignatureDialogTest"))
    Assert-SelfTestEqual 'and a suffix narrows it further' $true ((Get-LiveFilter $true '' '&Requires=Transport' $false 'Preference').Filter.EndsWith("&Requires=Transport&FullyQualifiedName~$SignatureInsertsTest"))
    Assert-SelfTestEqual '-SignatureDialog without -SignatureSettings is refused' $true ((Get-SignatureSettingsRefusal '' $false $true '' '' $true) -like '*-SignatureDialog without*')
    $settingsTests = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveSignatureSettingsTests.cs')
    Assert-SelfTestEqual 'the tests the filters name exist' $true ($settingsTests.Contains('public void ' + ($SignatureInsertsTest.Split('.')[1])) -and $settingsTests.Contains('public void ' + ($SignatureDialogTest.Split('.')[1])))
    $stepCs = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveSignatureSettingsStep.cs')
    Assert-SelfTestEqual 'the suite reads the scenario from the variable this sets' $true ($stepCs.Contains("`"$SignatureSettingsVariable`"") -and $runner.Contains("`$SignatureSettingsVariable = '$SignatureSettingsVariable'") -and $runner.Contains('`$env:$SignatureSettingsVariable = '))
    Assert-SelfTestEqual 'and knows the scenarios this takes' $true $stepCs.Contains('Scenarios { get; } = new[] { GroupPolicy, Preference, PreferenceNoOwnNew, NoSetting }')
    $settingsScript = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$SignatureSettingsScript"))
    Assert-SelfTestEqual 'the guest script takes the same scenarios' $true ($settingsScript.Contains("[ValidateSet('GroupPolicy', 'Preference', 'PreferenceNoOwnNew', 'NoSetting')] [string] `$Scenario") -and $runner.Contains("[ValidateSet('GroupPolicy', 'Preference', 'PreferenceNoOwnNew', 'NoSetting')] [string] `$SignatureSettings"))
    Assert-SelfTestEqual 'and the same value kinds, with the same default' $true ($settingsScript.Contains("[ValidateSet('ExpandString', 'String')] [string] `$ValueKind = 'ExpandString'") -and $runner.Contains("[ValidateSet('ExpandString', 'String')] [string] `$SignatureValueKind = 'ExpandString'") -and $runner.Contains("-Scenario `$SignatureSettings -ValueKind `$SignatureValueKind -Execute"))
    $stepAt = $runner.LastIndexOf("Invoke-Guest 'signature-settings'")
    $frozenStartAt = $runner.LastIndexOf("-Profile '`$TierProfileName'; ")
    Assert-SelfTestEqual 'the setting is made before the frozen start''s Outlook starts' $true ($stepAt -gt 0 -and $frozenStartAt -gt $stepAt)
    Assert-SelfTestEqual 'no step, no dialog reading' '' (Get-SignatureDialogLines '' 'C:\G' 'C:\R')
    Assert-SelfTestEqual 'a step without -SignatureDialog leaves the dialog unopened' '' (Get-SignatureDialogLines 'GroupPolicy' 'C:\G' 'C:\R' $false)
    $dialogLines = Get-SignatureDialogLines 'GroupPolicy' 'C:\G' 'C:\R'
    Assert-SelfTestEqual 'a step reads the dialog into the run''s folder' $true $dialogLines.Contains("& 'C:\G\$SignatureDialogScript' -OutPath 'C:\R\$SignatureDialogReading' *> 'C:\R\signature-dialog.log'")
    Assert-SelfTestEqual 'and tells the suite where' $true $dialogLines.Contains("`$env:$SignatureDialogVariable = 'C:\R\$SignatureDialogReading'")
    Assert-SelfTestEqual 'the suite reads the dialog from the variable this sets' $true $stepCs.Contains("`"$SignatureDialogVariable`"")
    Assert-SelfTestEqual 'the probe is a guest script' $true (Test-Path -LiteralPath (Join-Path $repo "Testbed\guest\$SignatureDialogScript"))
    Assert-SelfTestEqual 'the dialog is read before the suite starts' $true ($runner.LastIndexOf('$($dialogLines)Set-Location') -gt 0 -and $runner.LastIndexOf('$($dialogLines)Set-Location') -lt $runner.LastIndexOf('& dotnet test McpServer'))
    Assert-SelfTestEqual 'and its reading is fetched with the results' $true $runner.Contains("-Include '*.trx', 'console.txt', 'signature-dialog.*'")

    Write-Host '== the suite is built and proven on the guest once a run =='
    $sdkScript = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-DotnetSdk.ps1'))
    $alreadyThere = "  already an SDK matching '11.' at C:\Program Files\dotnet\dotnet.exe - skipping the installer`r`n  dotnet: C:\Program Files\dotnet\dotnet.exe   (found via PATH)`r`nVERDICT: TEST-READY`r`nSDK-EXECUTE-EXIT 0"
    Assert-SelfTestEqual 'an SDK that was there, found by PATH and TEST-READY is not asked a second time' $false (Test-SdkCheckNeedsNewSession $alreadyThere)
    Assert-SelfTestEqual 'one this call installed is: its PATH shows only in a new session' $true (Test-SdkCheckNeedsNewSession $alreadyThere.Replace('skipping the installer', 'running the installer'))
    Assert-SelfTestEqual 'one found by its folder alone is' $true (Test-SdkCheckNeedsNewSession $alreadyThere.Replace('(found via PATH)', '(found via DotnetRoot)'))
    Assert-SelfTestEqual 'one that is not TEST-READY is' $true (Test-SdkCheckNeedsNewSession $alreadyThere.Replace('TEST-READY', 'BROKEN'))
    Assert-SelfTestEqual 'and no answer is' $true (Test-SdkCheckNeedsNewSession '')
    Assert-SelfTestEqual 'a suite that is TEST-READY lets the run go on' $true ($null -eq (Get-SdkCheckRefusal $alreadyThere))
    $sdkRefusal = { param([string] $text) $x = Get-SdkCheckRefusal $text; "$($x.Stage): $($x.Why)" }
    Assert-SelfTestEqual 'one that does not build there is the commit''s, whatever the probe after it says' 'BUILD: the suite is not TEST-READY on the guest - it did not build, enumerate or run there (guest\sdk-execute.log)' (& $sdkRefusal "  FAIL rung 3: x`r`n  OK   rung 2: the SDK restores, builds and runs net11.0-windows offline.`r`nVERDICT: BROKEN`r`nSDK-EXECUTE-EXIT 1")
    Assert-SelfTestEqual 'nor is a suite that lists and does not run' 'BUILD' (& $sdkRefusal "  OK   rung 3: x`r`n  FAIL rung 4: x`r`nSDK-EXECUTE-EXIT 1").Substring(0, 5)
    Assert-SelfTestEqual 'an SDK that builds nothing at all is the guest''s' 'INFRA: the SDK on the guest builds no project at all, so nothing is known about the suite - guest\sdk-execute.log' (& $sdkRefusal "  FAIL rung 3: x`r`n  FAIL rung 2: x`r`nVERDICT: BROKEN`r`nSDK-EXECUTE-EXIT 1")
    Assert-SelfTestEqual 'and so is a check that did not end' @('INFRA', 'INFRA') @((& $sdkRefusal 'GUEST-CALL-THREW: x').Substring(0, 5), (& $sdkRefusal '').Substring(0, 5))
    Assert-SelfTestEqual 'the suite is built beside the prepare from a frozen checkpoint whose guest has the SDK, and nowhere else' 'True|False|False|False' ((@((Test-SuiteBuiltBeside $true "SDK-THERE`r`nSWAP-DONE x"), (Test-SuiteBuiltBeside $true 'SWAP-DONE x'), (Test-SuiteBuiltBeside $false "SDK-THERE`r`nSWAP-DONE x"), (Test-SuiteBuiltBeside $true 'no SDK-THERE')) | ForEach-Object { "$_" }) -join '|')
    Assert-SelfTestEqual 'the guest script says these words' $true ($sdkScript.Contains("`$(`$existing.Path) - skipping the installer`"") -and $sdkScript.Contains("(found via `$(`$dotnet.From))`"") -and $sdkScript.Contains("From = 'PATH'") -and $sdkScript.Contains("`$VerdictTestReady = 'TEST-READY'") -and $sdkScript.Contains('Say "VERDICT: $verdict"'))
    Assert-SelfTestEqual 'and those of a check that failed' $true ($sdkScript.Contains('FAIL rung 2: the throwaway console project') -and $sdkScript.Contains('FAIL rung 3: ') -and $sdkScript.Contains('FAIL rung 4: '))
    Assert-SelfTestEqual 'its -Execute goes on to the four checks: only -SkipVerify leaves them out, and the runner never passes it' '1|0' ("{0}|{1}" -f [regex]::Matches($sdkScript, '(?m)^\s*if \(\$SkipVerify\) \{').Count, [regex]::Matches($runner, 'Install-DotnetSdk\.ps1[^\r\n]*-Skip[V]erify').Count)
    $suiteLine = $runner.Substring($runner.LastIndexOf('& dotnet test McpServer'), 200)
    Assert-SelfTestEqual 'the suite runs what the check built, and builds nothing again' $true $suiteLine.Contains(' -c Release --no-build --filter ')

    Write-Host '== the commit''s packages come from the store the two runners share (PackageFeedStore.ps1) =='
    $feedAt = $runner.LastIndexOf('[void](Get-PackageFeed -RepoRoot $tree -Sha $sha')
    $sourceAt = $runner.LastIndexOf("-OutDir (Join-Path `$runDir 'livetier') -Ref HEAD -SkipPackages")
    Assert-SelfTestEqual 'they are ready before the source is archived, which leaves them alone' $true ($feedAt -gt 0 -and $sourceAt -gt $feedAt)
    Assert-SelfTestEqual 'and the guest gets the copy the store proved' $true $runner.Contains("(Join-Path `$runDir 'livetier\NuGet.zip')")

    $hostStart = [DateTime]::SpecifyKind([DateTime]::new(2026, 10, 3, 21, 0, 0), [DateTimeKind]::Utc)
    Assert-SelfTestEqual 'crash events are searched from the GUEST''s clock - a frozen guest''s is hours behind the host''s' '2026-10-03T14:50:00.0000000Z' (Get-CrashEventsSince -GuestRunStartUtc '2026-10-03T14:51:00.0000000Z' -HostRunStartUtc $hostStart)
    Assert-SelfTestEqual 'and from the host''s only when the guest''s could not be read' '2026-10-03T20:59:00.0000000Z' (Get-CrashEventsSince -GuestRunStartUtc '' -HostRunStartUtc $hostStart)
    Assert-SelfTestEqual 'which says nothing of a frozen guest: its log is then not searched, and no count comes of it' '|2026-10-03T14:50:00.0000000Z' "$(Get-CrashEventsSince -GuestRunStartUtc '' -HostRunStartUtc $hostStart -Frozen $true)|$(Get-CrashEventsSince -GuestRunStartUtc '2026-10-03T14:51:00.0000000Z' -HostRunStartUtc $hostStart -Frozen $true)"
    Assert-SelfTestTrue 'the suite''s own call gives the guest''s time, whether or not the clock was read before it' ($runCode.Contains("`$atStart = (Read-GuestClock `$o).Before`n    if (`$null -ne `$atStart) { `$guestRunStartUtc = `$atStart.Utc.ToString('o') }"))
    # The guest's search, run here against a log of its own: Windows answers a search that finds nothing with an error.
    $searchLog = {
        param([string] $Kind)
        function Get-WinEvent {
            [CmdletBinding()] param([System.Collections.IDictionary] $FilterHashtable)
            if ($Kind -eq 'none') { Write-Error -Message 'No events were found that match the specified selection criteria.' -ErrorId 'NoMatchingEventsFound' }
            elseif ($Kind -eq 'shut') { Write-Error -Message 'The event log service is not available.' -ErrorId 'Unavailable' }
            else { [pscustomobject]@{ TimeCreated = [DateTime]::UtcNow; Message = 'Faulting application name: OUTLOOK.EXE' }; [pscustomobject]@{ TimeCreated = [DateTime]::UtcNow; Message = 'Faulting application name: other.exe' } }
        }
        # ps51-native-stderr-ok: a script block, which starts no program
        $said = [string](& ([scriptblock]::Create((Get-CrashEventsScript '2026-10-03T14:50:00.0000000Z'))) 2>&1 | Out-String -Width 400)
        if ($said -match 'CRASHES (\d+)') { return $Matches[1] }
        return 'no count'
    }
    Assert-SelfTestEqual 'a log with one crash of Outlook counts one, one that holds none counts none, and one that cannot be read counts nothing at all' '1|0|no count' "$(& $searchLog 'one')|$(& $searchLog 'none')|$(& $searchLog 'shut')"
    # A backtick before the variable: the line is text for the guest.
    Assert-SelfTestEqual 'what waits on the guest waits by a stopwatch, because the guest''s clock can jump' 0 ([regex]::Matches($runner, '`\$\w+ = \(Get-Date\)\.Add').Count)
    Assert-SelfTestEqual 'the crash search takes the guest''s clock read before the suite' $true $runner.Contains("`$since = Get-CrashEventsSince -GuestRunStartUtc `$guestRunStartUtc")
    Assert-SelfTestEqual 'the frozen branch calls the guard with -Verify' $true $runner.Contains("'Set-GuestClockFrozen.ps1') -VMName `$facts.Name -Verify -Checkpoint `$Checkpoint")
    Assert-SelfTestTrue 'and once more when everything is ready, because preparing the guest takes some of the time its clock allows' ($runCode.IndexOf("if (`$startIsFrozen) { Confirm-FrozenClock 'frozen-clock-before-suite' }") -gt $runCode.IndexOf('Confirm-SuiteReady (Complete-GuestCall $call)') -and $runCode.IndexOf("Confirm-FrozenClock 'frozen-clock-before-suite'") -lt $runCode.IndexOf('$suiteStarted = $true'))
    $x = Get-GuestFacts 'OutlookAI-Exchange'
    Assert-SelfTestEqual 'the Exchange VM is one, never frozen, resting on its newest checkpoint' @('OAI-EXCHANGE', 'True', 'True', 'CP-12B-WINDOWS-UPDATED') @($x.ComputerName, $x.Indexed, $x.Exchange, $x.Checkpoint)
    Assert-SelfTestEqual 'the PST guests are not' @('False', 'False') @((Get-GuestFacts 'OutlookAI-Indexed').Exchange, (Get-GuestFacts 'OutlookAI-Unindexed').Exchange)
    Assert-SelfTestEqual 'the build VM is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Build'))
    Assert-SelfTestEqual 'the retired test VM is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-TestVM'))
    Assert-SelfTestEqual 'a padded name is refused' $true ($null -eq (Get-GuestFacts ' OutlookAI-Indexed'))
    Assert-SelfTestEqual 'a prefix is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Index'))
    Assert-SelfTestEqual 'nothing is refused' $true ($null -eq (Get-GuestFacts ''))

    Write-Host '== the filter =='
    $f = Get-LiveFilter $true '' ''
    Assert-SelfTestEqual 'the indexed guest runs LiveRunFilters.Guest, not narrowed' @('Category=Live&Requires!=DelegateStore&Requires!=CachedExchange', 'False') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'the unindexed guest also leaves SearchIndex out' 'Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex' (Get-LiveFilter $false '' '').Filter
    $f = Get-LiveFilter $true '' '&FullyQualifiedName~X'
    Assert-SelfTestEqual 'a suffix narrows it' @('Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&FullyQualifiedName~X', 'True') @($f.Filter, $f.Narrowed)
    $f = Get-LiveFilter $true '' '' $true
    Assert-SelfTestEqual 'the Exchange VM runs LiveRunFilters.ExchangeTestAccount' $FilterExchange $f.Filter
    Assert-SelfTestEqual 'which reads and writes: it leaves no test out for writing' $false $FilterExchange.Contains('Writes=')
    Assert-SelfTestEqual 'and that run is not narrowed' $false $f.Narrowed
    $f = Get-LiveFilter $true '' '&Writes=Nothing' $true
    Assert-SelfTestEqual 'past Office''s grace a suffix narrows it to LiveRunFilters.ExchangeTestAccountWritesNothing' @(($FilterExchange + '&Writes=Nothing'), 'True') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'the Exchange VM carries its state forward by default' @('resume as the last run left it', 'pause Windows'' own updates', 'the test account keeps all its mail', 'Outlook NOT elevated', 'preflight') (Get-ExchangeStartPlan $false)
    Assert-SelfTestEqual 'and a named checkpoint is restored and its data files set aside' $true ((Get-ExchangeStartPlan $true) -contains 'set the .ost files aside')
    Assert-SelfTestEqual 'with the search index rebuilt after them, and its roots waited for after Outlook starts' 'set the .ost files aside|rebuild the search index|the test account keeps all its mail|Outlook NOT elevated|wait for one index root per indexed store' ((@(Get-ExchangeStartPlan $true) | Select-Object -Skip 3 -First 5) -join '|')
    Assert-SelfTestEqual 'and the runner asks the reset script for both' $true ($runner.Contains("Reset-OutlookOfflineStore.ps1' -Execute -ResetSearchIndex") -and $runner.Contains("Reset-OutlookOfflineStore.ps1' -WaitForIndexRoots"))
    Write-Host '== Windows'' own updates on the Exchange VM (section 4.23) =='
    Assert-SelfTestEqual 'they are paused before anything else is done there, whichever way the run starts' @('pause Windows'' own updates', 'pause Windows'' own updates', 'pause Windows'' own updates') @(@(Get-ExchangeStartPlan $false)[1], @(Get-ExchangeStartPlan $true)[1], @(Get-ExchangeStartPlan $true $SharedProfileName)[1])
    Assert-SelfTestEqual 'and installed only when asked: once Outlook is closed, before its data files go aside, and paused again' 'restart|update Windows to the end|pause Windows'' own updates|set the .ost files aside' ((@(Get-ExchangeStartPlan $true '' $true) | Select-Object -Skip 2 -First 4) -join '|')
    Assert-SelfTestEqual 'which is refused nowhere it is not asked, and on the Exchange VM with both names' @('', '') @((Get-UpdateWindowsRefusal $false $false '' ''), (Get-UpdateWindowsRefusal $true $true 'CP-A' 'CP-B'))
    Assert-SelfTestEqual 'and is on another machine, or without either name' @($true, $true, $true) @((Get-UpdateWindowsRefusal $true $false 'CP-A' 'CP-B').Contains('no other test machine has internet'), (Get-UpdateWindowsRefusal $true $true '' 'CP-B').Contains('-Checkpoint'), (Get-UpdateWindowsRefusal $true $true 'CP-A' '').Contains('-GreenCheckpoint'))
    $paused = Read-UpdatesPaused "GUEST-CLOCK-BEFORE x`r`nPAUSED until 2027-02-03`r`nWINDOWS 25H2 26200.10251 updated=2026-12-30`r`nWINDOWS-UPDATES-EXIT 0`r`n"
    Assert-SelfTestEqual 'the pause as the guest says it' @('2027-02-03', '25H2 26200.10251', '2026-12-30', '') @($paused.Until, $paused.Windows, $paused.Updated, $paused.Why)
    Assert-SelfTestEqual 'a refusal is said in its own words, and no answer at all is one too' @('Windows does not say so', 'the guest''s script threw: no', 'the guest did not say that they are paused') @((Read-UpdatesPaused "PAUSE-FAILED Windows does not say so`r`nWINDOWS-UPDATES-EXIT 1").Why, (Read-UpdatesPaused 'GUEST-CALL-THREW: no').Why, (Read-UpdatesPaused "PAUSED until 2027-02-03`r`nWINDOWS-UPDATES-EXIT 1").Why)
    $round = Read-UpdateRound "  downloaded: result 2`r`nINSTALLED result=2 error=0x00000000 2026-12 Security Update (KB1) (26200.1)`r`nINSTALLED result=4 error=0x80070643 A tool - KB2`r`nRESTART-NEEDED to finish and to look for more`r`nWINDOWS-UPDATES-EXIT 0`r`n"
    Assert-SelfTestEqual 'a round of installing: what went in, what did not, and that there may be more' @('2026-12 Security Update (KB1) (26200.1)|A tool - KB2 (NOT installed, result 4)', 'False', '') @(($round.Installed -join '|'), [string]$round.NoneLeft, $round.Why)
    $round = Read-UpdateRound "NONE-LEFT`r`nWINDOWS 25H2 26200.1 updated=2026-12-30`r`nWINDOWS-UPDATES-EXIT 0"
    Assert-SelfTestEqual 'the last round has nothing left' @('0', 'True', '') @([string]@($round.Installed).Count, [string]$round.NoneLeft, $round.Why)
    Assert-SelfTestEqual 'and one that failed, or said nothing, stops the run' @('none of 2 update(s) went in', 'the guest did not say how its updates ended') @((Read-UpdateRound "INSTALL-FAILED none of 2 update(s) went in`r`nWINDOWS-UPDATES-EXIT 1").Why, (Read-UpdateRound '').Why)
    $day = [DateTime]::new(2027, 1, 3, 12, 0, 0, [DateTimeKind]::Utc)
    $still = Read-UpdatesReport "UPDATE 05:45:02 defender began Security Intelligence Update`r`nUPDATE 05:45:40 defender installed Security Intelligence Update`r`nUPDATE 05:46:01 store installed 9WZDNCRFJBH4-Photos`r`nUPDATE 05:46:09 windows failed 2026-11 Security Update (KB1)`r`nREPORT-DONE`r`n"
    Assert-SelfTestEqual 'an event log with none of Windows'' own in it, one that failed being none' "updates    Windows' own paused until 2027-02-03, by Windows' own pause; by its event log none of Windows' own began during the run and Windows did not restart, while 1 of Defender's and 1 of the Store's went in (Windows 25H2 26200.10251, last updated 2026-12-30)" (Format-UpdatesLine $paused $still $day)
    $moved = Read-UpdatesReport "UPDATE 04:48:55 windows began 2026-11 Security Update (KB1)`r`nRESTART-BY-WINDOWS 05:13:46 C:\WINDOWS\MoUsoCoreWorker.exe (GUEST)`r`nREPORT-DONE`r`n"
    Assert-SelfTestEqual 'an update that began and a restart are named with their times' $true (Format-UpdatesLine $paused $moved $day).Contains('WINDOWS DID NOT KEEP STILL ALL THE SAME: 04:48:55 began 2026-11 Security Update (KB1); restarted the machine at 05:13:46 C:\WINDOWS\MoUsoCoreWorker.exe (GUEST)')
    Assert-SelfTestEqual 'a log that was not read is said, not passed as still' @($true, $true) @((Format-UpdatesLine $paused $null $day).Contains('NOT READ'), (Format-UpdatesLine $paused (Read-UpdatesReport 'GUEST-CALL-THREW: no') $day).Contains('NOT READ'))
    Assert-SelfTestEqual 'the moment to update again is named after 35 days, and when it was never done' @($false, $true, $true) @((Format-UpdatesLine $paused $still ([DateTime]::new(2027, 2, 3))).Contains('- DUE:'), (Format-UpdatesLine $paused $still ([DateTime]::new(2027, 2, 4))).Contains('- DUE:'), (Format-UpdatesLine (Read-UpdatesPaused "PAUSED until 2027-02-03`r`nWINDOWS 25H2 26200.8037 updated=never`r`nWINDOWS-UPDATES-EXIT 0") $still $day).Contains('-UpdateWindows'))
    Assert-SelfTestEqual 'a run that never paused them says so, and why' @("updates    Windows' own were not paused: the run stopped before that", 'updates    NOT PAUSED: Windows does not say so') @((Format-UpdatesLine $null $null $day), (Format-UpdatesLine (Read-UpdatesPaused 'PAUSE-FAILED Windows does not say so') $null $day))
    $updatesText = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$WindowsUpdatesScript"))
    Assert-SelfTestEqual 'the guest''s script says each of the lines read here' '' (@(@('"PAUSED until ', '"PAUSE-FAILED ', '"WINDOWS $(', "'INSTALL-FAILED ", "('INSTALLED result={0} error=0x{1:X8} {2}'", "'NONE-LEFT'", "'RESTART-NEEDED ", '"UPDATE $(', '"RESTART-BY-WINDOWS $(', "'REPORT-DONE'") | Where-Object { -not $updatesText.Contains($_) }) -join ' | ')
    Write-Host '== the test account keeps all its mail while tests run (section 4.23) =='
    $period = Read-OfflinePeriod "WROTE section x value 00036649: 0C000000 = 12 -> 00000000 = 0`r`nPAIR before=12,0 after=0,0 others=same`r`n" $KeepsAllMail
    Assert-SelfTestEqual 'what the guest''s script says of the write' @('12,0', 'True', '') @($period.Before, [string]$period.Wrote, $period.Why)
    Assert-SelfTestEqual 'a write that did not take, or changed another account''s, is said' @('it reads 12 months after the write', 'another account''s period changed with it') @((Read-OfflinePeriod 'PAIR before=12,0 after=12,0 others=same' $KeepsAllMail).Why, (Read-OfflinePeriod 'PAIR before=12,0 after=0,0 others=CHANGED' $KeepsAllMail).Why)
    $threw = Read-OfflinePeriod 'GUEST-CALL-THREW: Outlook is running' $KeepsAllMail
    Assert-SelfTestEqual 'a script that wrote nothing leaves nothing to put back' @('False', 'the guest''s script threw: Outlook is running') @([string]$threw.Wrote, $threw.Why)
    Assert-SelfTestEqual 'one that keeps all already is what a killed run left, and is refused' @($true, '') @((Read-OfflinePeriod 'PAIR before=0,0 after=0,0 others=same' $KeepsAllMail).Why.Contains('-Checkpoint'), (Read-OfflinePeriod 'PAIR before=0,0 after=12,0 others=same' '12,0').Why)
    Assert-SelfTestEqual 'a pair in Outlook''s words' @('all', '12 months', '14 days') @((Format-OfflinePeriod '0,0'), (Format-OfflinePeriod '12,0'), (Format-OfflinePeriod '0,14'))
    Assert-SelfTestEqual 'the summary says how it went back, and shouts when it did not' @($true, $true, $true) @((Format-OfflinePeriodLine ([pscustomobject]@{ Before = '12,0'; Back = 'stands again, with Outlook closed' })).EndsWith('its own period of 12 months stands again, with Outlook closed'), (Format-OfflinePeriodLine ([pscustomobject]@{ Before = ''; Back = '' })).Contains('NOT BACK'), (Format-OfflinePeriodLine $null).Contains('did not change it'))
    $periodText = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$OfflinePeriodScript"))
    Assert-SelfTestEqual 'the guest''s script says the lines read here' $true ($periodText.Contains('"PAIR before={0} after={1} others={2}"') -and $periodText.Contains('"WROTE section '))
    Write-Host '== a mailbox that is not one of the user''s own accounts (section 4.21) =='
    Assert-SelfTestEqual 'neither run asked for is no refusal' '' (Get-SharedMailboxRefusal $false '' $false 'G' 'F')
    Assert-SelfTestEqual 'either may run on the Exchange VM' @('', '') @((Get-SharedMailboxRefusal $true '' $true '' ''), (Get-SharedMailboxRefusal $false 'Test Mailbox' $true '' ''))
    Assert-SelfTestEqual 'and nowhere else' $true ((Get-SharedMailboxRefusal $true '' $false '' '').Contains('the Exchange VM') -and (Get-SharedMailboxRefusal $false 'Test Mailbox' $false '' '').Contains('the Exchange VM'))
    Assert-SelfTestEqual 'not both in one' $true (Get-SharedMailboxRefusal $true 'Test Mailbox' $true '' '').Contains('are two runs')
    Assert-SelfTestEqual 'not with -Filter' $true (Get-SharedMailboxRefusal $true '' $true '' 'Category=Live').Contains('-FilterSuffix')
    Assert-SelfTestEqual 'and no green checkpoint keeps the second profile' $true (Get-SharedMailboxRefusal $false 'Test Mailbox' $true 'CP-GREEN' '').Contains('-GreenCheckpoint')
    $f = Get-LiveFilter $true '' '' $true '' $false $FilterSharedMailbox
    Assert-SelfTestEqual 'the second run takes its own filter' $FilterSharedMailbox $f.Filter
    Assert-SelfTestEqual 'and a suffix narrows it' ($FilterSharedMailbox + '&FullyQualifiedName~X') (Get-LiveFilter $true '' '&FullyQualifiedName~X' $true '' $false $FilterSharedMailbox).Filter
    Assert-SelfTestEqual 'past Office''s grace both keep to the tests that write nothing, the OR in brackets' "($FilterSharedMailbox)&Writes=Nothing" (Get-OfficeLicenceFilter $FilterSharedMailbox ([pscustomobject]@{ State = 'expired' })).Filter
    Assert-SelfTestEqual 'the default profile is read off the guest''s listing' 'OutlookAI-Shared' (Get-DefaultProfileRead "outlook hive : HKCU:\x`r`nDefaultProfile   : OutlookAI-Shared`r`nPickLogonProfile : 0`r`n")
    Assert-SelfTestEqual 'and a listing without one reads as none' '' (Get-DefaultProfileRead "GUEST-CALL-THREW: no`r`n")
    Assert-SelfTestEqual 'an ordinary run stands on the first profile, and the second run may start from it' @('', '') @((Get-StandingProfileRefusal 'Outlook' ''), (Get-StandingProfileRefusal 'Outlook' 'Test Mailbox'))
    Assert-SelfTestEqual 'the second run again may stand on the second' '' (Get-StandingProfileRefusal 'OutlookAI-Shared' 'Test Mailbox')
    Assert-SelfTestEqual 'and an ordinary run is refused there, naming the way back' $true (Get-StandingProfileRefusal 'OutlookAI-Shared' '').Contains('-Checkpoint')
    Assert-SelfTestEqual 'any other profile, or none read, stops every run' @($true, $true) @(((Get-StandingProfileRefusal 'Other' 'Test Mailbox') -ne ''), ((Get-StandingProfileRefusal '' '') -ne ''))
    $sharedPlan = @(Get-ExchangeStartPlan $false $SharedProfileName)
    Assert-SelfTestEqual 'the second profile is made before Outlook starts on it, and the signatures after the sign-in' $true ([array]::IndexOf($sharedPlan, "make the empty profile $SharedProfileName") -lt [array]::IndexOf($sharedPlan, 'sign the real mailbox in') -and [array]::IndexOf($sharedPlan, 'sign the real mailbox in') -lt [array]::IndexOf($sharedPlan, 'its two default signatures') -and [array]::IndexOf($sharedPlan, 'its two default signatures') -lt [array]::IndexOf($sharedPlan, 'Outlook NOT elevated'))
    Assert-SelfTestEqual 'and shared mailboxes are set to be kept whole before that start, in that profile alone' @('its two default signatures|shared mailboxes kept whole|Outlook NOT elevated', 'False', 'False') @((@($sharedPlan | Select-Object -Skip 9 -First 3) -join '|'), (@(Get-ExchangeStartPlan $true) -contains 'shared mailboxes kept whole'), (@(Get-ExchangeStartPlan $false) -contains 'shared mailboxes kept whole'))
    $cachedMode = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.Core.AddIn\CachedModeSettings.cs')
    Assert-SelfTestEqual 'that is the value OutlookAI Settings writes, under its key' $true ($cachedMode.Contains("public const string DisableSyncSliderForSharedMailbox = `"$SharedCacheValue`";") -and $cachedMode.Contains("public const string SubKeyName = `"$(Split-Path -Leaf $SharedCacheKey)`";"))
    foreach ($write in $true, $false) {
        $parseErrors = $null
        [void][System.Management.Automation.Language.Parser]::ParseInput((Get-SharedCacheScript $write), [ref] $null, [ref] $parseErrors)
        Assert-SelfTestEqual "the guest's half parses, and writes only when told to: $write" @('0', "$write") @("$(@($parseErrors).Count)", "$((Get-SharedCacheScript $write).Contains('New-ItemProperty'))")
    }
    Assert-SelfTestEqual 'and it writes only while no Outlook runs' $true ((Get-SharedCacheScript $true) -replace '\s+', ' ').Contains('if ($null -eq $outlook) { if (-not (Test-Path')
    $cacheLine = [regex]::Match((Get-SharedCacheScript $true), "'SHARED-CACHE [^']*'").Value.Trim("'")
    $cacheAt = [DateTime]::new(2026, 12, 29, 17, 0, 0, [DateTimeKind]::Utc)
    $cacheSet = Read-SharedCache ($cacheLine -f 1, $cacheAt, 'none')
    $cacheNow = Read-SharedCache ($cacheLine -f 1, $cacheAt.AddMinutes(9), $cacheAt.AddMinutes(5).ToString('o'))
    Assert-SelfTestEqual 'its line reads back as written, in any time zone' @('True', '17:00:00', '', '17:05:00') @("$($cacheSet.On)", $cacheSet.AtUtc.ToString('HH:mm:ss'), "$($cacheSet.OutlookUtc)", $cacheNow.OutlookUtc.ToString('HH:mm:ss'))
    $cacheFacts = Get-SharedCacheFacts $cacheSet $cacheNow
    Assert-SelfTestEqual 'set with Outlook closed and still on after its start: the run goes on and says both times' @('', 'True') @($cacheFacts.Refusal, "$($cacheFacts.Line.Contains('set at 17:00:00 UTC with Outlook closed') -and $cacheFacts.Line.Contains('Outlook started at 17:05:00 UTC'))")
    Assert-SelfTestEqual 'a second profile an earlier run made keeps it' @('', 'True') @((Get-SharedCacheFacts $null $cacheNow).Refusal, "$((Get-SharedCacheFacts $null $cacheNow).Line.Contains('set by the run that made this profile'))")
    $cacheRefusals = @(
        (Get-SharedCacheFacts $cacheSet $null).Refusal,
        (Get-SharedCacheFacts $cacheSet (Read-SharedCache ($cacheLine -f '', $cacheAt, 'none'))).Refusal,
        (Get-SharedCacheFacts $cacheSet (Read-SharedCache ($cacheLine -f 1, $cacheAt, 'none'))).Refusal,
        (Get-SharedCacheFacts (Read-SharedCache ($cacheLine -f 1, $cacheAt, $cacheAt.AddMinutes(-9).ToString('o'))) $cacheNow).Refusal,
        (Get-SharedCacheFacts $cacheSet (Read-SharedCache ($cacheLine -f 1, $cacheAt, $cacheAt.AddMinutes(-9).ToString('o')))).Refusal)
    Assert-SelfTestEqual 'not on, no Outlook, set under a running Outlook, or an Outlook older than the setting: each stops the run' 'is not on|is not on|does not run|was not set while|since before' (@($cacheRefusals | ForEach-Object { [regex]::Match($_, 'is not on|does not run|was not set while|since before').Value }) -join '|')
    $cacheSetAt = $runner.LastIndexOf("Invoke-Guest 'shared-cache' (Get-SharedCacheScript `$true)")
    $cacheStartAt = $runner.LastIndexOf("-Profile '`$outlookProfile' -MinUptimeSeconds 240")
    $cacheReadAt = $runner.LastIndexOf("Invoke-Guest 'shared-cache-read' (Get-SharedCacheScript `$false)")
    $resetAt = $runner.LastIndexOf("Reset-GuestDataFiles 'reset-ost-signed-in'")
    Assert-SelfTestEqual 'the data file of the sign-in goes aside before that' $true ($resetAt -gt $runner.LastIndexOf('-Mode NewProfile -Account $secondProfile.Account') -and $cacheSetAt -gt $resetAt)
    Assert-SelfTestEqual 'the run sets it before it starts Outlook and reads it again after' $true ($cacheSetAt -gt 0 -and $cacheStartAt -gt $cacheSetAt -and $cacheReadAt -gt $cacheStartAt)
    $signatureStep = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$SignatureSettingsScript"))
    Assert-SelfTestEqual 'the signature script opens for the profile this makes' $true $signatureStep.Contains("`$SharedProfileName = '$SharedProfileName'")
    Write-Host '== an earlier OutlookAI''s policy unlocks at Outlook''s start (section 4.24) =='
    Assert-SelfTestEqual 'the run not asked for is no refusal' '' (Get-EarlierPolicyRefusal $false $false '' '' 'G' 'F' $true)
    Assert-SelfTestEqual 'it runs on the Exchange VM from a named checkpoint, which it may name twice' @('', '') @((Get-EarlierPolicyRefusal $true $true 'CP' '' '' '' $false), (Get-EarlierPolicyRefusal $true $true 'CP' 'cp' '' '' $false))
    Assert-SelfTestEqual 'nowhere else' $true (Get-EarlierPolicyRefusal $true $false 'CP' '' '' '' $false).Contains('the Exchange VM')
    Assert-SelfTestEqual 'never carried forward' $true (Get-EarlierPolicyRefusal $true $true '' '' '' '' $false).Contains('without -Checkpoint')
    Assert-SelfTestEqual 'never resting on another checkpoint' $true (Get-EarlierPolicyRefusal $true $true 'CP' 'CP-2' '' '' $false).Contains('leave -RestingCheckpoint out')
    Assert-SelfTestEqual 'and with no green checkpoint, no filter and no shared mailbox' @($true, $true, $true) @(((Get-EarlierPolicyRefusal $true $true 'CP' '' 'G' '' $false) -ne ''), ((Get-EarlierPolicyRefusal $true $true 'CP' '' '' 'Category=Live' $false) -ne ''), ((Get-EarlierPolicyRefusal $true $true 'CP' '' '' '' $true) -ne ''))
    Assert-SelfTestEqual 'its one test is there' $true (Test-Path -LiteralPath (Join-Path $repo "McpServer\OutlookAI.McpServer.Tests\T2\$($FilterEarlierPolicy -replace '^.*~T2\.', '').cs"))
    Assert-SelfTestEqual 'each second profile holds one account, and an ordinary run has none' @('OutlookAI-Shared bystander', 'OutlookAI-Policy hub', $true) @(((Get-SecondProfile 'Test Mailbox' $false) | ForEach-Object { "$($_.Name) $($_.Account)" }), ((Get-SecondProfile '' $true) | ForEach-Object { "$($_.Name) $($_.Account)" }), ($null -eq (Get-SecondProfile '' $false)))
    Assert-SelfTestEqual 'a machine left on that profile takes no run but one from a checkpoint' @($true, $true) @((Get-StandingProfileRefusal $PolicyProfileName '').Contains('Give this run -Checkpoint'), (Get-StandingProfileRefusal $PolicyProfileName 'Test Mailbox').Contains('Give this run -Checkpoint'))
    $takers = @{}
    foreach ($set in 'not set', '0', '1') { $takers[$set] = (@('Software\A\DoAging', 'Software\A\EmptyTrash', 'Software\B\DoAging', 'Software\B\EmptyTrash', 'Software\C\DoAging') | ForEach-Object { "MAIL-TAKER $_ = not set" }) + "MAIL-TAKER Software\C\EmptyTrash = $set   " -join "`r`n" }
    Assert-SelfTestEqual 'not set and 0 are off' @('', '') @((Get-MailTakerRefusal $takers['not set']), (Get-MailTakerRefusal $takers['0']))
    Assert-SelfTestEqual 'one that is on stops the run, and is named' $true (Get-MailTakerRefusal $takers['1']).EndsWith(': Software\C\EmptyTrash = 1')
    Assert-SelfTestEqual 'and so does one that was not read' $true (Get-MailTakerRefusal 'GUEST-CALL-THREW: no').StartsWith('0 of the 6 values')
    $err = $null
    $takerScript = Get-MailTakerScript
    [void][System.Management.Automation.Language.Parser]::ParseInput($takerScript, [ref] $null, [ref] $err)
    Assert-SelfTestEqual 'the guest''s half parses, and prints what this reads, run here on a user with none of them set' '0|6' "$(@($err).Count)|$(@([regex]::Matches(([scriptblock]::Create($takerScript).Invoke() | Out-String -Width 400), '(?m)^MAIL-TAKER Software\\\S+\\(DoAging|EmptyTrash) = ')).Count)"
    $policyPlan = @(Get-ExchangeStartPlan $true $PolicyProfileName) -join '|'
    $planOrder = @('AutoArchive', 'the tested commit', 'sign the test account in', 'the add-in off', 'both still off', 'no profile but', 'earlier OutlookAI', 'Outlook NOT elevated') | ForEach-Object { $policyPlan.IndexOf($_) }
    Assert-SelfTestEqual 'nothing is made before both are read, and the add-in is off and the real mailbox''s profile gone before the policy is written' "$(@($planOrder | Sort-Object) -join ',')|True" "$($planOrder -join ',')|$($planOrder[0] -gt 0)"
    $order = @('Confirm-NoMailTaker ''before the second profile is made''', "        Install-GuestAddIn`n", "Invoke-Guest 'make-profile'", "                    Disable-GuestAddIn`n", 'Confirm-NoMailTaker ''before the policy is written''', "Invoke-Guest 'earlier-policy'", "`$o = Invoke-Guest 'start-outlook' `"& '`$GuestRoot\Start-OutlookUnelevated.ps1' -Profile '`$outlookProfile'") | ForEach-Object { $runCode.IndexOf($_) }
    Assert-SelfTestEqual 'and the run does it in that order' "$(@($order | Sort-Object) -join ',')|True" "$($order -join ',')|$($order[0] -gt 0)"
    $restAt = $runCode.IndexOf('if ($EarlierPolicy) { $exchangeFilter = $FilterEarlierPolicy; $RestingCheckpoint = $Checkpoint }')
    Assert-SelfTestEqual 'it rests on the checkpoint it started from, decided before the run asks whether the machine is carried forward' $true ($restAt -gt 0 -and $restAt -lt $runCode.IndexOf('$exchangeRestCarry = [bool]$facts.Exchange -and -not $RestingCheckpoint'))
    $os = Get-OutlookStartFacts "  ACTIVATION-WIZARD-DISMISSED 8 s: class NUIDialog, by its Close button`r`nOK: OUTLOOK.EXE pid 9548`r`nACTIVATION-WIZARD-DISMISSALS 1`r`nSTART-OUTLOOK-EXIT 0" 'Outlook'
    Assert-SelfTestEqual 'a start that closed the activation wizard records one dismissal' 1 $os['activationWizardDismissed']
    Assert-SelfTestEqual 'and the summary line says so' "outlook    started by this run, NOT elevated, on profile 'Outlook'; Office's activation wizard dismissed 1 time(s)" (Format-OutlookStartLine $os)
    Assert-SelfTestEqual 'a starter that reported nothing reads as not reported, never as zero' $true ((Format-OutlookStartLine (Get-OutlookStartFacts 'OK: OUTLOOK.EXE pid 1' 'X')) -match 'NOT REPORTED')
    Assert-SelfTestEqual 'no start at all reads as not started' 'outlook    not started by this run (it was running already)' (Format-OutlookStartLine $null)
    Assert-SelfTestEqual 'and a suffix narrows it' ($FilterExchange + '&FullyQualifiedName~Y') (Get-LiveFilter $true '' '&FullyQualifiedName~Y' $true).Filter
    Assert-SelfTestEqual 'a suffix that does not start with & is refused' $true ($null -ne (Get-LiveFilter $true '' 'FullyQualifiedName~X').Refusal)
    Assert-SelfTestEqual 'a filter that is not Category=Live is refused' $true ($null -ne (Get-LiveFilter $true 'FullyQualifiedName~X' '').Refusal)
    Assert-SelfTestEqual 'two classes in a suffix are both held to what the guest has, and to what a signature setting measures' "$FilterBase$FilterUnindexedExtra&(FullyQualifiedName~A|FullyQualifiedName~B)|$FilterBase&(FullyQualifiedName~A|FullyQualifiedName~B)&FullyQualifiedName~$SignatureInsertsTest" "$((Get-LiveFilter $false '' '&FullyQualifiedName~A|FullyQualifiedName~B').Filter)|$((Get-LiveFilter $true '' '&FullyQualifiedName~A|FullyQualifiedName~B' -SignatureSettings 'NoSetting').Filter)"
    Assert-SelfTestEqual 'an OR in brackets stands as it is, and so does one that is part of a name' "$FilterBase&(Requires=A|Requires=B)|$FilterBase&DisplayName~a\|b" "$((Get-LiveFilter $true '' '&(Requires=A|Requires=B)').Filter)|$((Get-LiveFilter $true '' '&DisplayName~a\|b').Filter)"
    Assert-SelfTestEqual 'a whole filter keeps both of its choices live' 'Category=Live&(FullyQualifiedName~A|FullyQualifiedName~T1.B)' (Get-LiveFilter $true 'Category=Live&FullyQualifiedName~A|FullyQualifiedName~T1.B' '').Filter
    Assert-SelfTestEqual 'one that leaves Category=Live before the first & is refused, and so are brackets that do not close' 'True True True True' ((@('Category=Live|FullyQualifiedName~T1.B', 'Category=LiveNot&X', 'Category=Live&(A|B', 'Category=Live&A)|(B') | ForEach-Object { $null -ne (Get-LiveFilter $true $_ '').Refusal }) -join ' ')
    Assert-SelfTestTrue 'in a suffix too' ($null -ne (Get-LiveFilter $true '' '&A)|(B').Refusal)
    $f = Get-LiveFilter $false 'Category=Live&Requires=SearchIndex' ''
    Assert-SelfTestEqual 'a whole filter is taken as given, and narrows' @('Category=Live&Requires=SearchIndex', 'True') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'filter and suffix together are refused' $true ($null -ne (Get-LiveFilter $true 'Category=Live' '&X').Refusal)
    Assert-SelfTestEqual 'a double quote is refused' $true ($null -ne (Get-LiveFilter $true '' '&FullyQualifiedName~"x').Refusal)
    Assert-SelfTestEqual 'a dollar sign is refused' $true ($null -ne (Get-LiveFilter $true '' '&FullyQualifiedName~$env:x').Refusal)
    Assert-SelfTestEqual 'a backtick is refused' $true ($null -ne (Get-LiveFilter $true 'Category=Live`n' '').Refusal)

    Write-Host '== the lease =='
    $now = 1800000000L
    $mine = "$LeaseReasonPrefix r1"
    Assert-SelfTestEqual 'a run''s lease reason is this runner''s name and the run id' 'Invoke-LiveTierOnGuest r1' $mine
    Assert-SelfTestEqual 'no lease is free' 'free' (Get-LeaseDecision $null $mine $now)
    Assert-SelfTestEqual 'an expired lease is free' 'free' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now - 1; reason = 'someone' }) $mine $now)
    Assert-SelfTestEqual 'an unreadable expiry is free' 'free' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = 'soon'; reason = 'someone' }) $mine $now)
    Assert-SelfTestEqual 'a live lease of this run is ours' 'ours' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r1'; holderPid = $PID; holderHost = $env:COMPUTERNAME; byHand = $false }) $mine $now)
    Assert-SelfTestEqual 'a run of another checkout that has the same run id is another run: theirs while it runs, gone once it has ended' 'theirs gone' (@($true, $false | ForEach-Object { $runs = $_; Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r1'; holderPid = 4242; holderHost = $env:COMPUTERNAME; byHand = $false }) $mine $now -IsAlive { param($r) $runs } }) -join ' ')
    Assert-SelfTestEqual 'a live lease of another run is theirs' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r2' }) $mine $now)
    Assert-SelfTestEqual 'a live lease of another agent is theirs' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'agent accec8f1: folder-path tests' }) $mine $now)
    Assert-SelfTestEqual 'every lease decision of the run asks with the run''s own reason' 2 ([regex]::Matches($runner, 'Get-LeaseDecision [^\r\n]*"\$LeaseReasonPrefix \$runId"')).Count
    $dead = [pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r2'; holderPid = 4242; holderStartUnix = $now - 900; holderHost = $env:COMPUTERNAME; holderScript = 'Invoke-LiveTierOnGuest.ps1'; byHand = $false }
    Assert-SelfTestEqual 'a live lease of another run whose process has ended is gone - taken as a free one is, so a host that restarted holds no run off' 'gone' (Get-LeaseDecision $dead $mine $now -IsAlive { param($r) $false })
    Assert-SelfTestEqual 'while that process runs, it is theirs' 'theirs' (Get-LeaseDecision $dead $mine $now -IsAlive { param($r) $true })
    Assert-SelfTestEqual 'a lease taken by hand is theirs although the process that wrote it has ended' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'maintenance'; holderPid = 4242; holderHost = $env:COMPUTERNAME; byHand = $true }) $mine $now -IsAlive { param($r) $false })
    Assert-SelfTestEqual 'and so is one another computer''s process holds' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'x'; holderPid = 4242; holderHost = 'OAI-ELSEWHERE'; byHand = $false }) $mine $now -IsAlive { param($r) $false })
    Assert-SelfTestEqual 'every lease decision of the run asks whether a holder''s process lives, as a queue ticket''s' 2 ([regex]::Matches($runner, 'Get-LeaseDecision [^\r\n]*-IsAlive \$\{function:Test-TestbedTicketAlive\}')).Count
    Assert-SelfTestEqual 'and the run releases its lease with the reason it took it with' $true ($runner.Contains('''Set-TestbedLease.ps1'') -VMName $facts.Name -Release -Reason "$LeaseReasonPrefix $runId"'))

    Write-Host '== the gate (TestbedLoad.ps1) and the queue (TestbedPool.ps1): before the build, and on every turn of the lease wait, asking Hyper-V nothing =='
    Assert-SelfTestEqual 'the run''s code is found after the -SelfTest line' $true ($runCode.Length -gt 1000)
    $at = @{}
    $claimAt = $runCode.IndexOf('$made = New-RunDirectory -Parent $ResultsRoot -RunId (New-RunId $started $sha (Get-RunLabel $facts.Name))')
    Assert-SelfTestEqual 'the run claims its directory with New-RunDirectory (ScriptHelpers.ps1), from the run id New-RunId makes, and goes by the name it gives' $true ($claimAt -gt 0 -and $runCode.IndexOf('$runId = $made.RunId') -gt $claimAt)
    Assert-SelfTestEqual 'before its log, its build tree or its folder on the guest is named after it, and never with New-Item -Force' $true ($claimAt -gt 0 -and $claimAt -lt $runCode.IndexOf("`$script:LogPath = Join-Path `$runDir 'run.log'") -and $claimAt -lt $runCode.IndexOf("`$tree = Join-Path `$runDir 'tree'") -and $claimAt -lt $runCode.IndexOf('$guestRunDir = Join-Path $GuestRunsRoot $runId') -and -not $runCode.Contains('New-Item -ItemType Directory -Force -Path $runDir'))
    foreach ($mark in @('$gate = Wait-TestbedGate -Run $runId', "& (Join-Path `$PSScriptRoot 'Publish-GuestPayload.ps1')", '$look = Test-TestbedGate', 'if ($gated) { $why += $look.Why }', '$ticket = Join-TestbedQueue -Run $runId', '$ahead = Get-TestbedQueueTurn', '$held = Get-TestbedLease -VMName $guest.Name', '-Ask { Get-GuestRunRefusal $guest }', '$start = Enter-TestbedStart -Look $look -Run $runId', 'if (-not $start.Go) { $gated = $true', 'try { Use-Lease 60 $guest.Name }', 'Register-TestbedStart -Start $start', 'finally { Exit-TestbedStart $start }', '[void](Wait-TestbedChange)', 'finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }', '# ---- STAGE.')) { $at[$mark] = $runCode.IndexOf($mark) }
    Assert-SelfTestEqual 'the gate is passed before the build - the run''s first load on this host' $true ($at['$gate = Wait-TestbedGate -Run $runId'] -gt 0 -and $at['$gate = Wait-TestbedGate -Run $runId'] -lt $at["& (Join-Path `$PSScriptRoot 'Publish-GuestPayload.ps1')"])
    Assert-SelfTestEqual 'every turn of the lease wait looks at it again before it tries a guest' $true ($at['$look = Test-TestbedGate'] -gt $at["& (Join-Path `$PSScriptRoot 'Publish-GuestPayload.ps1')"] -and $at['if ($gated) { $why += $look.Why }'] -gt $at['$look = Test-TestbedGate'] -and $at['if ($gated) { $why += $look.Why }'] -lt $at['try { Use-Lease 60 $guest.Name }'])
    Assert-SelfTestTrue 'a lease that cannot be had now is a reason to wait on, in the same place, and ends nothing' ($runCode.Contains('try { Use-Lease 60 $guest.Name } catch { $refused = $_.Exception.Message }') -and $runCode.Contains('$why += $refused') -and [regex]::Matches($runCode, 'Join-TestbedQueue ').Count -eq 1)
    Assert-SelfTestEqual 'the lease is taken only once the start is decided under the gate''s claim' $true ($at['$start = Enter-TestbedStart -Look $look -Run $runId'] -gt $at['$look = Test-TestbedGate'] -and $at['$start = Enter-TestbedStart -Look $look -Run $runId'] -lt $at['try { Use-Lease 60 $guest.Name }'] -and $at['if (-not $start.Go) { $gated = $true'] -lt $at['try { Use-Lease 60 $guest.Name }'])
    Assert-SelfTestEqual 'its start is written once the lease is its, and the claim let go on every path' $true ($at['Register-TestbedStart -Start $start'] -gt $at['try { Use-Lease 60 $guest.Name }'] -and $at['finally { Exit-TestbedStart $start }'] -gt $at['Register-TestbedStart -Start $start'])
    Assert-SelfTestEqual 'and the guest is touched only after all of it' $true ($at['finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }'] -gt $at['finally { Exit-TestbedStart $start }'] -and $at['# ---- STAGE.'] -gt $at['finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }'])
    $raised = [regex]::Matches($runCode, '(?m)^\s*(Set-TestbedRunnerPriority \$(?:true|false)|# ---- STAGE\.|Say ''lease released'')')
    Assert-SelfTestEqual 'the runner is at normal priority from the guest it takes until it has let it go' 'Set-TestbedRunnerPriority $true|# ---- STAGE.|Say ''lease released''|Set-TestbedRunnerPriority $false' (@($raised | ForEach-Object { $_.Groups[1].Value }) -join '|')
    Assert-SelfTestEqual 'the gate comes before the turn''s place in the queue, so a turn it holds back keeps the ticket and tries no guest' $true ($at['$look = Test-TestbedGate'] -lt $at['$ahead = Get-TestbedQueueTurn'] -and $at['$ahead = Get-TestbedQueueTurn'] -lt $at['$held = Get-TestbedLease -VMName $guest.Name'])
    Assert-SelfTestEqual 'a run waiting for a guest holds a ticket and reads its turn on every pass' $true ($at['$ticket = Join-TestbedQueue -Run $runId'] -gt 0 -and $at['$ahead = Get-TestbedQueueTurn'] -gt $at['$ticket = Join-TestbedQueue -Run $runId'])
    Assert-SelfTestEqual 'whether a guest is free is its lease file, read before Hyper-V is asked anything about it' $true ($at['$held = Get-TestbedLease -VMName $guest.Name'] -gt $at['$ahead = Get-TestbedQueueTurn'] -and $at['$held = Get-TestbedLease -VMName $guest.Name'] -lt $at['-Ask { Get-GuestRunRefusal $guest }'])
    Assert-SelfTestEqual 'and what does not change in a run - its checkpoints - is asked once a run; its memory is the gate''s budget, at the start' $true ($runCode.Contains('$refusal = Get-KeptRefusal -Kept $refusals -Name $guest.Name') -and -not $runCode.Contains('MemoryStartup') -and -not $runCode.Contains('Test-HostHasRoom'))
    Assert-SelfTestEqual 'between passes it sleeps on the testbed''s files, and leaves the queue on every path' $true ($at['[void](Wait-TestbedChange)'] -gt $at['try { Use-Lease 60 $guest.Name }'] -and $at['finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }'] -gt $at['[void](Wait-TestbedChange)'])
    # A guest that Hyper-V refuses, and a question it does not answer.
    $kept = @{}
    $asked = @{ Count = 0; Fail = 1 }
    $askGuest = { $asked.Count++; if ($asked.Count -le $asked.Fail) { throw 'the RPC server is unavailable' }; '' }
    Assert-SelfTestEqual 'a question Hyper-V does not answer refuses no guest for good: it says so, and keeps nothing' 'Hyper-V did not answer about OutlookAI-Indexed, which is asked again on the next turn: the RPC server is unavailable|0' "$(Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed' -Ask $askGuest)|$($kept.Count)"
    Assert-SelfTestEqual 'nor does it end the run' '' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed'))
    Assert-SelfTestEqual 'the next turn asks again, and the guest can be had' '|2' "$(Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed' -Ask $askGuest)|$($asked.Count)"
    Assert-SelfTestEqual 'and that answer is kept: a third turn asks nothing' '|2' "$(Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed' -Ask $askGuest)|$($asked.Count)"
    [void](Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed3' -Ask { 'OutlookAI-Indexed3 has no checkpoint named ''CP-X''.' })
    Assert-SelfTestEqual 'one guest refused and one free: the run goes on, for the free one' '' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed', 'OutlookAI-Indexed3'))
    Assert-SelfTestEqual 'one refused and one not asked about yet, its lease somebody else''s: it goes on too' '' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed3', 'OutlookAI-Unindexed'))
    [void](Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Unindexed' -Ask { 'Hyper-V has no VM named ''OutlookAI-Unindexed'' here.' })
    Assert-SelfTestEqual 'all refused: it ends, and says why of each' 'OutlookAI-Indexed3 has no checkpoint named ''CP-X''. Hyper-V has no VM named ''OutlookAI-Unindexed'' here.' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed3', 'OutlookAI-Unindexed'))
    $refusedVerdict = Get-LiveVerdict 'REFUSED' 'no guest can ever take this run' $null $null -1 $null $false
    Assert-SelfTestEqual 'with exit 4, a request that cannot be met' 'REFUSED|4|no guest can ever take this run' "$($refusedVerdict.Verdict)|$($ExitCodes[$refusedVerdict.Verdict])|$($refusedVerdict.Why)"
    $neverAt = $runCode.IndexOf('$never = Get-NoGuestLeft -Kept $refusals -Candidates $candidates')
    Assert-SelfTestTrue 'on the turn that finds it, before the run waits again' ($neverAt -gt $at['try { Use-Lease 60 $guest.Name }'] -and $neverAt -lt $at['[void](Wait-TestbedChange)'] -and $runCode.Contains('if ($never) { $stage = ''REFUSED'''))
    $askText = $runCode.Substring($runCode.IndexOf('function Get-GuestRunRefusal'), $runCode.IndexOf('$startIsFrozen = $false') - $runCode.IndexOf('function Get-GuestRunRefusal'))
    Assert-SelfTestTrue 'whether a guest exists, its checkpoints and its frozen clock are asked with nothing silenced' ($askText.Contains('Get-TestbedVms -Name @($Guest.Name)') -and $askText.Contains('Get-TestbedCheckpointNames $vm[0].Id') -and $askText.Contains('Invoke-TestbedQuestion { Get-VMSnapshot') -and -not $askText.Contains('SilentlyContinue'))
    $noon = [DateTime]'2026-12-28T12:00:00'
    $due = { param([string] $text, [int] $secondsAgo, [bool] $gated) Test-WaitLineDue -Text $text -LastText 'leased' -LastAt $noon.AddSeconds(-$secondsAgo) -Gated $gated -Now $noon }
    Assert-SelfTestEqual 'a waiting run says it when what it waits for changes, under the gate once a minute' 'True|False|True' "$(& $due 'free' 5 $false)|$(& $due '91 % busy' 59 $true)|$(& $due '91 % busy' 60 $true)"
    Assert-SelfTestEqual 'and every ten minutes when nothing changes' 'False|False|True' "$(& $due 'leased' 60 $false)|$(& $due 'leased' 599 $false)|$(& $due 'leased' 600 $false)"
    # A session whose opening fails is opened again, and no command is ever repeated. The guest is stood in for.
    & {
        $TestbedConnectPauseSeconds = 0
        $TestbedRefusedPauseSeconds = 0
        $opening = @{ Tries = 0; Fail = 0; Why = ''; Id = ''; Said = @() }
        function New-PSSession {
            param([string] $VMName, [string] $VMId, $Credential, $ErrorAction)
            $opening.Tries++
            if ($opening.Tries -le $opening.Fail) { throw (New-Object System.Management.Automation.ErrorRecord((New-Object System.InvalidOperationException($opening.Why)), $opening.Id, 'OpenError', $null)) }
            return "session $($opening.Tries) to $VMName$VMId"
        }
        $openIt = {
            param([int] $fail, [string] $why, [string] $id, [double] $minutes)
            $opening.Tries = 0; $opening.Fail = $fail; $opening.Why = $why; $opening.Id = $id; $opening.Said = @()
            $got = ''
            try { $got = Open-TestbedSession -VMName 'OutlookAI-Indexed' -Credential ([System.Management.Automation.PSCredential]::Empty) -Minutes $minutes -Say { param($line) $opening.Said += $line } }
            catch { $got = "threw $($_.Exception.Message)" }
            return "$got|$($opening.Tries)|$($opening.Said.Count)"
        }
        $broken = 'Opening the remote session failed with an unexpected state. State Broken.'
        Assert-SelfTestEqual 'a session that opens is opened once' 'session 1 to OutlookAI-Indexed|1|0' (& $openIt 0 '' '' 3)
        Assert-SelfTestEqual 'one whose opening fails twice opens at the third try' 'session 3 to OutlookAI-Indexed|3|2' (& $openIt 2 $broken 'PSSessionOpenFailed' 3)
        Assert-SelfTestEqual 'and says why, and that it tries again' "PowerShell Direct to OutlookAI-Indexed did not open at try 1: $broken - again over a new connection in 0 s" ([string]$opening.Said[0])
        Assert-SelfTestTrue 'a guest that never answers ends it once the minutes have passed, as "not tested"' ((& $openIt ([int]::MaxValue) $broken 'PSSessionOpenFailed' 0.002) -like "threw PowerShell Direct did not answer within * minutes: $broken|*")
        Assert-SelfTestEqual 'no minutes are one try, for a caller that asks again itself' "threw $broken|1|0" (& $openIt 9 $broken 'PSSessionOpenFailed' 0)
        Assert-SelfTestEqual 'a VM that does not run is not waited for' 'threw The virtual machine is not in running state.|1|0' (& $openIt 9 'The virtual machine is not in running state.' 'InvalidVMState' 3)
        Assert-SelfTestEqual 'a password refused once, as beside another opening, is tried again' 'session 2 to OutlookAI-Indexed|2|1' (& $openIt 1 'The credential is invalid.' 'PSSessionOpenFailed' 3)
        Assert-SelfTestEqual 'and refused a third time ends it, before the account locks' 'threw The credential is invalid.|3|2' (& $openIt 9 'The credential is invalid.' 'PSSessionOpenFailed' 3)
    }
    $openers = @()
    foreach ($file in @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.ps1' -File)) {
        $text = [System.IO.File]::ReadAllText($file.FullName)
        if ($text -notmatch 'PSSession|Invoke-Command') { continue }
        $fileAst = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref] $null, [ref] $null)
        foreach ($c in $fileAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $name = $c.GetCommandName()
            $byVm = ($name -eq 'Invoke-Command' -and @($c.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -like 'VM*' }).Count -gt 0)
            if ($byVm -or $name -eq 'New-PSSession' -or $name -eq 'Enter-PSSession') { $openers += "$($file.Name) $name" }
        }
    }
    Assert-SelfTestEqual 'every session opens there: no other script of the host opens one, but the maker of a VM, which asks every 20 s until Windows is installed' 'New-TestbedVm.ps1 Invoke-Command, TestbedPool.ps1 New-PSSession' (@($openers | Sort-Object) -join ', ')
    # What the guest holds once the tests are done, fetched again when a connection fails.
    $fetchScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-fetch-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedLeaseDirectoryOverride = $fetchScratch
    try {
        $leaseFor = {
            param([int] $seconds, [string] $reason)
            [System.IO.File]::WriteAllText((Join-Path (Get-TestbedLeaseDirectory) 'OutlookAI-Indexed.lease.json'), ([pscustomobject]@{ expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + $seconds; holderPid = $PID; holderHost = $env:COMPUTERNAME; byHand = $false; reason = $reason } | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
        }
        $fetched = @{ Tries = 0; Fail = 0; Said = @() }
        $fetchIt = {
            param([int] $failures, [scriptblock] $meanwhile)
            $fetched.Tries = 0
            $fetched.Fail = $failures
            $fetched.Said = @()
            $got = ''
            try { $got = Invoke-WhileLeased -VMName 'OutlookAI-Indexed' -Reason 'live run S' -What 'fetching the results' -PauseSeconds 0 -Say { param($line) $fetched.Said += $line } -Work { $fetched.Tries++; & $meanwhile; if ($fetched.Tries -le $fetched.Fail) { throw 'State Broken.' }; 'fetched' } }
            catch { $got = "threw $($_.Exception.Message)" }
            return "$got|$($fetched.Tries)|$($fetched.Said.Count)"
        }
        & $leaseFor 1200 'live run S'
        Assert-SelfTestEqual 'a fetch that succeeds runs once and says nothing' 'fetched|1|0' (& $fetchIt 0 { })
        Assert-SelfTestEqual 'one whose connection fails twice is tried a third time, and gives its results' 'fetched|3|2' (& $fetchIt 2 { })
        Assert-SelfTestEqual 'and says why, and that it tries again' 'fetching the results failed at try 1: State Broken. - again over a new connection in 0 s, while the lease lasts' ([string]$fetched.Said[0])
        Assert-SelfTestEqual 'once the lease is another''s it is not tried again' 'threw State Broken.|1|0' (& $fetchIt 9 { & $leaseFor 1200 'live run T' })
        & $leaseFor -5 'live run S'
        Assert-SelfTestEqual 'nor once it has ended' 'threw State Broken.|1|0' (& $fetchIt 9 { })
        & $leaseFor 2 'live run S'
        Assert-SelfTestTrue 'and a renewal inside the fetch does not move that end' ((& $fetchIt ([int]::MaxValue) { Start-Sleep -Milliseconds 100; & $leaseFor 1200 'live run S' }).StartsWith('threw State Broken.|'))
    }
    finally {
        $script:TestbedLeaseDirectoryOverride = ''
        Remove-Item -LiteralPath $fetchScratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    $fetchPart = $runCode.Substring($runCode.IndexOf('# ---- FETCH: results, console, logs, crash events'), $runCode.IndexOf('$trxFile = Get-ChildItem') - $runCode.IndexOf('# ---- FETCH: results, console, logs, crash events'))
    Assert-SelfTestTrue 'the results come back that way, on a lease of half an hour, and so do the crash events' ($fetchPart.IndexOf('Use-Lease 30') -gt 0 -and $fetchPart.IndexOf('Invoke-WhileLeased -VMName') -gt $fetchPart.IndexOf('Use-Lease 30') -and $fetchPart.IndexOf('-Work { Copy-RunResults }') -gt $fetchPart.IndexOf('Invoke-WhileLeased -VMName') -and $runCode.Contains("-Work { Invoke-Guest 'crash-events' `$crashEvents 300 -Session0 }"))
    $retriedPart = $fetchPart.Substring($fetchPart.IndexOf('Invoke-WhileLeased -VMName'), $fetchPart.IndexOf('# VSTest''s logs decide nothing') - $fetchPart.IndexOf('Invoke-WhileLeased -VMName'))
    Assert-SelfTestTrue 'VSTest''s logs get one try outside of it, whose failure is said and ends nothing' (-not $retriedPart.Contains('$guestRunDir\diag') -and $fetchPart.Contains('-GuestPath "$guestRunDir\diag"') -and $fetchPart.Contains('catch { Say "VSTest''s logs did not all come back'))
    # A suite that does not end: its own processes are ended before the fetch, and a file still in use stops no fetch.
    $mark = 'oai' + [guid]::NewGuid().ToString('N').Substring(0, 10)
    $stopScratch = Join-Path ([System.IO.Path]::GetTempPath()) "$mark-stop-selftest"
    New-Item -ItemType Directory -Force -Path $stopScratch | Out-Null
    $standIns = @()
    $open = @()
    try {
        # Copies of cmd.exe under names of their own, never the real names: this machine's suite runs beside this self-test.
        # The first starts before the run has its folder, so it is somebody else's.
        $stopRun = Join-Path $stopScratch 'run'
        foreach ($name in "$mark-hostbefore", "$mark-host", "$mark.Helper", "$mark-outlook") {
            Copy-Item -LiteralPath $env:ComSpec -Destination (Join-Path $stopScratch "$name.exe")
            $standIns += Start-Process -FilePath (Join-Path $stopScratch "$name.exe") -ArgumentList '/c', 'pause' -WindowStyle Hidden -PassThru
            if ($standIns.Count -eq 1) { (New-Item -ItemType Directory -Path $stopRun).CreationTime = $standIns[0].StartTime.AddMilliseconds(1) }
        }
        $stopIt = {
            param([string] $folder)
            # ps51-native-stderr-ok: a script block, which starts no program
            & ([scriptblock]::Create((Get-SuiteStopScript -GuestRunDir $folder -Picture $false -TaskName $mark -Names "$mark-host*", "$mark.*"))) *>&1 | Out-String -Width 400
        }
        $stopSaid = & $stopIt (Join-Path $stopScratch 'never-made')
        Assert-SelfTestTrue 'a run whose folder was never made has started nothing, so nothing is ended' ($stopSaid -match 'SUITE-STOPPED, still there: 0' -and $stopSaid -notmatch 'ENDED' -and @($standIns | Where-Object { $_.HasExited }).Count -eq 0)
        $stopSaid = & $stopIt $stopRun
        Assert-SelfTestEqual 'a hung suite''s test host and helpers are ended, and nothing beside them' 'True True False' ((@($standIns[1].WaitForExit(5000), $standIns[2].WaitForExit(5000), $standIns[3].HasExited)) -join ' ')
        Assert-SelfTestEqual 'one of the same name that ran before this run had its folder goes on' $false $standIns[0].HasExited
        Assert-SelfTestTrue 'the test host first, each said, and what is left' ($stopSaid -match "(?s)ENDED $mark-host \d+.*ENDED $mark\.Helper \d+.*SUITE-STOPPED, still there: 0")
        $stopText = Get-SuiteStopScript -GuestRunDir 'C:\run' -Picture $true
        $parseErrors = $null
        $stopAst = [System.Management.Automation.Language.Parser]::ParseInput($stopText, [ref] $null, [ref] $parseErrors)
        $pictureErrors = $null
        $pictureAst = [System.Management.Automation.Language.Parser]::ParseInput($stopAst.Find({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -eq 'SingleQuotedHereString' }, $true).Value, [ref] $null, [ref] $pictureErrors)
        Assert-SelfTestEqual 'what the guest runs and the picture it takes first both parse, and the picture brings its own function along' '0 0 True' "$(@($parseErrors).Count) $(@($pictureErrors).Count) $($pictureAst.Extent.Text.Contains('CopyFromScreen') -and $pictureAst.Extent.Text.Contains("Save-ScreenPicture 'C:\run\suite-stopped.png'"))"
        Assert-SelfTestTrue 'it ends the test host and the OutlookAI helpers, and by those names never Outlook' ($stopText.Contains("`$own = @('testhost*', 'OutlookAI.*')") -and 'OUTLOOK' -notlike 'OutlookAI.*' -and [regex]::Matches($stopText, 'OUTLOOK''').Count -eq 1)
        $stopAt = $runCode.IndexOf('(Get-SuiteStopScript $guestRunDir (-not $facts.Exchange))')
        Assert-SelfTestTrue 'the run does so once the limit has passed, after the suite''s call and before the fetch, with no picture on the Exchange VM' ($stopAt -gt $runCode.IndexOf('Invoke-Guest ''live'' $liveScript') -and $stopAt -lt $runCode.IndexOf('# ---- FETCH: results, console, logs, crash events'))
        $hung = "TpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:51:54.033, 57598, testhost.exe, TestExecutionRecorder.RecordStart: Starting test: T2.A.Ends.`r`nTpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:55:10.536, 77248, testhost.exe, TestExecutionRecorder.RecordEnd: test: T2.A.Ends execution completed.`r`nTpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:55:10.546, 77249, testhost.exe, TestExecutionRecorder.RecordStart: Starting test: T2.A.Hangs.`r`n"
        $ended = $hung + 'TpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:58:10.546, 77249, testhost.exe, TestExecutionRecorder.RecordEnd: test: T2.A.Hangs execution completed.'
        Assert-SelfTestEqual 'the verdict names the test it was in' " - it was in T2.A.Hangs, since 19:55:10 by the guest's clock" (Get-HungTest $hung)
        Assert-SelfTestEqual 'and none when the last one has ended, no log came back, or its line has another form' '||' "$(Get-HungTest $ended)|$(Get-HungTest '')|$(Get-HungTest 'TestExecutionRecorder.RecordStart: T2.A.Hangs')"

        # Copy-FromGuest.ps1's listing, run here on files held open: as VSTest holds its log, closed to every reader, and a manifest.
        . (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')
        $copyAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'Copy-FromGuest.ps1'), [ref] $null, [ref] $null)
        $listText = $copyAst.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$ListGuestFiles' }, $false).Extent.Text
        # ps51-native-stderr-ok: a script block, which starts no program
        $listFiles = & ([scriptblock]::Create("$listText; `$ListGuestFiles"))
        [System.IO.File]::WriteAllText((Join-Path $stopScratch "$mark-1done.log"), 'done')
        foreach ($h in @("$mark-2held.log", 'Read'), @("$mark-3shut.log", 'None'), @("corpus-$mark.jsonl", 'Read')) {
            $stream = [System.IO.File]::Open((Join-Path $stopScratch $h[0]), 'Create', 'Write', $h[1])
            $open += $stream
            $stream.Write([System.Text.Encoding]::ASCII.GetBytes('so far'), 0, 6)
            $stream.Flush()
        }
        # ps51-native-stderr-ok: a script block, which starts no program
        $listed = @(& $listFiles $stopScratch @('*.log', 'corpus-*.jsonl') 'corpus-*.jsonl' | Sort-Object Name)
        Assert-SelfTestEqual 'a manifest in use, a finished file, one held open for writing, and one nobody may read' "corpus-$mark.jsonl hash:False inuse:False out:False, $mark-1done.log hash:True inuse:False out:False, $mark-2held.log hash:False inuse:True out:False, $mark-3shut.log hash:False inuse:False out:True" (@($listed | ForEach-Object { "$($_.Name) hash:$([bool]$_.Sha256) inuse:$($_.InUse) out:$([bool]$_.LeftOut)" }) -join ', ')
        Assert-SelfTestEqual 'the one held open is fetched as it stands, from a copy beside it; the others from where they are' "so far|6|True|True" "$([System.IO.File]::ReadAllText($listed[2].FullName))|$($listed[2].Length)|$($listed[2].FullName -ne (Join-Path $stopScratch $listed[2].Name))|$($listed[0].FullName -eq (Join-Path $stopScratch $listed[0].Name))"

        # Both copy scripts take a list with commas in one value, which is how `pwsh -File` hands it over. Neither gets as far as
        # a guest here: one names the first file that is not there, the other warns of a file it would collect and then finds no
        # credential in the scratch folder.
        $copySaid = ''
        # ps51-native-stderr-ok: a script of this repository, not a program
        try { & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName 'none' -Path 'no-such-a.txt,no-such-b.txt' -Destination 'C:\x' -RepoRoot $stopScratch } catch { $copySaid = $_.Exception.Message }
        Assert-SelfTestEqual 'Copy-ToGuest.ps1 splits a list of files that comes as one value' 'Not found on the host: no-such-a.txt' $copySaid
        $flat = Join-Path $stopScratch 'flat'
        [void](New-Item -ItemType Directory -Path $flat)
        [System.IO.File]::WriteAllText((Join-Path $flat 'console.txt'), 'x')
        $copySaid = @()
        # ps51-native-stderr-ok: a script of this repository, not a program
        try { & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName 'none' -Include '*.trx,console.txt' -Destination $flat -RepoRoot $stopScratch 3>&1 | ForEach-Object { $copySaid += [string]$_ } } catch { $copySaid += 'threw' }
        Assert-SelfTestTrue 'and Copy-FromGuest.ps1 a list of patterns' ($copySaid[-1] -eq 'threw' -and @($copySaid | Where-Object { $_.Trim() -eq 'console.txt' }).Count -eq 1)

        # Both scripts whole, on a guest that is stood in for. A session into another VM, and a file whose name holds a comma.
        $signIn = Join-Path $stopScratch 'sign-in'
        [void](New-Item -ItemType Directory -Force -Path $signIn)
        $toGuest = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'Copy-ToGuest.ps1'), [ref] $null, [ref] $null)
        $sessionCheck = $toGuest.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Assert-SessionOf' }, $false)
        $copied = @{ To = @(); Into = '' }
        & {
            Set-Item function:local:Get-TestbedVmId { param([string] $Name) return 'id-of-B' }
            if ($sessionCheck) { . ([scriptblock]::Create($sessionCheck.Extent.Text)) } else { function Assert-SessionOf { } }
            Assert-SelfTestThrows 'Copy-ToGuest.ps1 refuses a session into another VM than it names' { Assert-SessionOf 'id-of-A' 'B' } 'Nothing was copied'
            Assert-SessionOf 'id-of-B' 'B'
        }
        $toText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Copy-ToGuest.ps1'))
        Assert-SelfTestTrue 'before it makes a folder or copies a file' ($toText.Contains('Assert-SessionOf ([string]$Session.VMId) $VMName') -and $toText.IndexOf('Assert-SessionOf ([string]$Session.VMId) $VMName') -lt $toText.IndexOf('New-Item -ItemType Directory -Force -Path $d'))
        & {
            function New-PSSession { param($VMName, $VMId, $Credential, $ErrorAction) }
            function Remove-PSSession { param($Session, $ErrorAction) }
            function Invoke-Command { param($Session, [scriptblock] $ScriptBlock, $ArgumentList, $ErrorAction) return $copied.Listed }
            function Copy-Item { param($LiteralPath, $Destination, $ToSession, $FromSession, [switch] $Force, $ErrorAction) $copied.To += [string]$LiteralPath; if ($copied.Act) { & $copied.Act $Destination } }
            $both = Join-Path $signIn 'one,two.zip'
            [System.IO.File]::WriteAllText($both, 'x')
            [System.IO.File]::WriteAllText((Join-Path $signIn 'three.zip'), 'x')
            # The sign-in, for the scripts to read: made-up, in the scratch folder alone.
            $repoScratch = Join-Path $signIn 'repo'
            $fixtures = Join-Path $repoScratch 'McpServer\OutlookAI.McpServer.Tests\live-fixtures'
            [void](New-Item -ItemType Directory -Force -Path $fixtures)
            [System.IO.File]::WriteAllText((Join-Path $fixtures 'vm-credentials.json'), (@{ username = 'someone'; password = '<made-up>'; vmName = '' } | ConvertTo-Json))
            # ps51-native-stderr-ok: a script of this repository, not a program
            & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName 'none' -Path $both, (Join-Path $signIn 'three.zip') -Destination 'C:\x' -RepoRoot $repoScratch 6>$null
            Assert-SelfTestEqual 'Copy-ToGuest.ps1 takes a file whose name holds a comma as the one file it is' 'one,two.zip|three.zip' (@($copied.To | ForEach-Object { Split-Path -Leaf $_ }) -join '|')

            # What comes back from a guest: a name with a folder in it, a file that appears meanwhile, a copy that breaks off.
            $came = Join-Path $signIn 'came'
            $sha = [System.BitConverter]::ToString([System.Security.Cryptography.SHA256]::Create().ComputeHash([System.Text.Encoding]::ASCII.GetBytes('whole'))).Replace('-', '')
            $fetch = {
                param([string] $Name, [string] $Hash, [scriptblock] $Act)
                $copied.Listed = @([pscustomobject]@{ FullName = "C:\x\$Name"; Name = $Name; Length = 5; Sha256 = $Hash; InUse = $false; LeftOut = '' })
                $copied.Act = $Act
                # ps51-native-stderr-ok: a script of this repository, not a program
                try { & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName 'none' -Destination $came -RepoRoot $repoScratch 6>$null; return 'done' } catch { return $_.Exception.Message }
            }
            $left = { return (@(Get-ChildItem -LiteralPath $signIn -Recurse -File | Where-Object { $_.FullName -notlike "$repoScratch*" -and $_.Extension -ne '.zip' } | ForEach-Object { "$($_.Name)=$([System.IO.File]::ReadAllText($_.FullName))" }) -join ', ') }
            foreach ($name in @('..\corpus-out.jsonl', '..\..\out.log', 'out.log:stream', '..')) {
                Assert-SelfTestEqual "a guest's file called '$name' is refused, and nothing is written anywhere" 'True|' "$((& $fetch $name $sha { param($to) [System.IO.File]::WriteAllText($to, 'whole') }).Contains('no plain file name'))|$(& $left)"
            }
            Assert-SelfTestEqual 'a copy that breaks off leaves no file under any name' 'broke off|' "$(& $fetch 'corpus-x.jsonl' $sha { param($to) [System.IO.File]::WriteAllText($to, 'who'); throw 'broke off' })|$(& $left)"
            Assert-SelfTestEqual 'nor does a manifest that is not the one that was hashed' 'True|' "$((& $fetch 'corpus-x.jsonl' $sha { param($to) [System.IO.File]::WriteAllText($to, 'who') }).Contains('changed on the guest'))|$(& $left)"
            $said = & $fetch 'corpus-x.jsonl' $sha { param($to) [System.IO.File]::WriteAllText($to, 'whole'); [System.IO.File]::WriteAllText((Join-Path $came 'corpus-x.jsonl'), 'the other guest''s') }
            Assert-SelfTestEqual 'a manifest that another copy put there meanwhile stays, and this one says so' "True|corpus-x.jsonl=the other guest's" "$($said.Contains('from another copy at the same time'))|$(& $left)"
            Remove-Item -LiteralPath (Join-Path $came 'corpus-x.jsonl')
            Assert-SelfTestEqual 'a whole one lands under its own name, and again over itself' 'done|done|corpus-x.jsonl=whole' "$(& $fetch 'corpus-x.jsonl' $sha { param($to) [System.IO.File]::WriteAllText($to, 'whole') })|$(& $fetch 'corpus-x.jsonl' $sha { param($to) [System.IO.File]::WriteAllText($to, 'whole') })|$(& $left)"
        }
    }
    finally {
        foreach ($stream in $open) { $stream.Dispose() }
        foreach ($p in $standIns) { if (-not $p.HasExited) { $p.Kill() } }
        Start-Sleep -Milliseconds 200
        Remove-Item -LiteralPath $stopScratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    # TestbedPool.ps1's functions, which the run asks Hyper-V through, by name.
    $poolAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'TestbedPool.ps1'), [ref] $null, [ref] $null)
    $poolBody = @{}
    foreach ($fn in $poolAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { $poolBody[$fn.Name] = $fn.Body.Extent.Text }
    $poolWait = [string]$poolBody['Wait-TestbedHeartbeat']
    $poolRestore = [string]$poolBody['Restore-TestbedCheckpoint']
    Assert-SelfTestEqual 'the heartbeat is one narrow query on the guest''s id, every 2 s' $true ($runCode.Contains('Wait-TestbedHeartbeat -Id (Get-TestbedVmId $facts.Name)') -and $poolRestore.Contains('Wait-TestbedHeartbeat -Id (Get-TestbedVmId $Name)') -and $poolWait.Contains('Test-TestbedHeartbeat $Id') -and $poolWait.Contains('Start-Sleep -Seconds $TestbedHeartbeatSeconds') -and -not $runCode.Contains("Get-VMIntegrationService -VMName `$facts.Name -Name 'Heartbeat'"))
    Assert-SelfTestEqual 'the run''s guest calls share one PowerShell Direct session, opened by the guest''s id' $true ($runCode.Contains('Open-TestbedSession -VMId (Get-TestbedVmId $facts.Name)') -and -not $runCode.Contains('Invoke-Command -VMName') -and ([regex]::Matches($runCode, 'Invoke-Command -Session ')).Count -eq 3 -and $runCode.Contains('$out = Invoke-Command -Session $session -ScriptBlock $GuestCall '))
    Assert-SelfTestEqual 'and each guest call starts as a session of its own did: no exit code from the call before, the folder it started in' $true ($runCode.Contains('$global:LASTEXITCODE = $null') -and $runCode.Contains('Set-Location -LiteralPath $global:OutlookAIGuestStart') -and $runCode.IndexOf('$global:LASTEXITCODE = $null') -lt $runCode.IndexOf('"RUN-REGISTER-EXIT: $LASTEXITCODE"'))
    $restoreAt = $runCode.IndexOf('function Restore-Guest')
    $restoreText = ''
    if ($restoreAt -ge 0) { $restoreText = $runCode.Substring($restoreAt, [Math]::Min(700, $runCode.Length - $restoreAt)) }
    Assert-SelfTestEqual 'a running guest is saved before a checkpoint is restored over it, and its session closed' $true ($restoreText.IndexOf('Close-GuestSession') -gt 0 -and $restoreText.IndexOf('Restore-TestbedCheckpoint -Name $facts.Name -Checkpoint $Name -Start') -gt $restoreText.IndexOf('Close-GuestSession') -and $poolRestore.IndexOf('Save-VM -Name $Name') -gt 0 -and $poolRestore.IndexOf('Save-VM -Name $Name') -lt $poolRestore.IndexOf('Restore-VMSnapshot'))
    # Every restart of the run, however many it has.
    $restarts = ([regex]::Matches($runCode, '&\s+\(Join-Path \$PSScriptRoot ''Restart-Guest\.ps1''\)')).Count
    Assert-SelfTestTrue 'a run restarts its guest in at least two places' ($restarts -ge 2)
    Assert-SelfTestEqual 'and the session is closed before every restart, which ends it' $restarts ([regex]::Matches($runCode, 'Close-GuestSession\s+# ps51-native-stderr-ok:[^\n]*\n\s*&\s+\(Join-Path \$PSScriptRoot ''Restart-Guest\.ps1''\)')).Count
    Assert-SelfTestEqual 'a guest''s state is read with the narrow query, never Get-VM''s' $true ($runCode.Contains('(Get-TestbedVmState $facts.Name)') -and ([string]$poolBody['Get-TestbedVmState']).Contains('Get-TestbedVmStateById') -and -not $runCode.Contains('(Get-VM -Name $facts.Name).State'))

    Write-Host '== the run id =='
    Assert-SelfTestEqual 'when, guest, commit' '20261003-174500-indexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Indexed'))
    Assert-SelfTestEqual 'the unindexed guest' '20261003-174500-unindexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Unindexed'))
    Assert-SelfTestEqual 'the Exchange VM' '20261003-174500-exchange-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Exchange'))
    Assert-SelfTestEqual 'and its clone' '20261003-174500-unindexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Unindexed3'))
    Assert-SelfTestEqual 'and the indexed guest''s clone' '20261003-174500-indexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Indexed3'))
    $threw = $false; try { New-RunId (Get-Date) 'HEAD' (Get-RunLabel 'OutlookAI-Indexed') | Out-Null } catch { $threw = $true }

    Write-Host '== the run marker and the ledger (the Exchange VM) =='
    $when = [DateTime]::SpecifyKind([DateTime]::new(2026, 10, 8, 15, 30, 5), [DateTimeKind]::Utc)
    Assert-SelfTestEqual 'the marker is oair and the UTC second' 'oair20261008153005' (New-RunMarker $when)
    Assert-SelfTestEqual 'and has the shape LiveRunMarker accepts' $true ((New-RunMarker $when) -cmatch '^[a-z0-9]{12,40}$')
    $ledger = @(
        (ConvertTo-LedgerLine 'oair20261008100000' 'r1' 'started' $null $when),
        (ConvertTo-LedgerLine 'oair20261008100000' 'r1' 'finished' $false $when),
        (ConvertTo-LedgerLine 'oair20261008110000' 'r2' 'started' $null $when),
        (ConvertTo-LedgerLine 'oair20261008110000' 'r2' 'finished' $true $when),
        (ConvertTo-LedgerLine 'oair20261008120000' 'r3' 'started' $null $when),
        'not json',
        (ConvertTo-LedgerLine 'BAD' 'r4' 'started' $null $when)
    )
    Assert-SelfTestEqual 'every earlier run is a prior, one that finished clean too, newest first' @('oair20261008120000', 'oair20261008110000', 'oair20261008100000') (Get-PriorRunMarkers $ledger 'oair20261008130000')
    Assert-SelfTestEqual 'the current run is never its own prior' @('oair20261008110000', 'oair20261008100000') (Get-PriorRunMarkers $ledger 'oair20261008120000')
    Assert-SelfTestEqual 'an empty ledger has none' 0 @(Get-PriorRunMarkers @() 'x').Count
    $markedAt = $runCode.IndexOf('$runMarker = New-RunMarker ([DateTime]::UtcNow)')
    $ledgerReadAt = $runCode.IndexOf('$priorMarkers = @(Get-PriorRunMarkers @(Get-Content -LiteralPath $ledgerPath) $runMarker)')
    Assert-SelfTestTrue 'a run takes its marker and reads the ledger once it has the guest, so that no two runs share a marker and none it waited behind is missed' ([regex]::Matches($runCode, 'New-RunMarker ').Count -eq 1 -and $markedAt -gt $runCode.IndexOf("Use-Lease 60 `$guest.Name") -and $ledgerReadAt -gt $markedAt -and $ledgerReadAt -lt $runCode.IndexOf('# ---- STAGE'))
    Assert-SelfTestEqual 'a ref that is not a commit id is refused' $true $threw

    Write-Host '== the TRX reader =='
    $ns = 'xmlns="http://microsoft.com/schemas/VisualStudio/TeamTest/2010"'
    $trx = ConvertFrom-TrxText ("<TestRun $ns><Results>" +
        '<UnitTestResult testName="A.Pass" outcome="Passed" />' +
        '<UnitTestResult testName="A.Fail" outcome="Failed"><Output><ErrorInfo><Message>boom' + "`n" + 'second</Message></ErrorInfo></Output></UnitTestResult>' +
        '<UnitTestResult testName="A.Skip" outcome="NotExecuted" /></Results></TestRun>')
    Assert-SelfTestEqual 'counts' @('3', '1', '1', '1', '0') @($trx.Counts['total'], $trx.Counts['passed'], $trx.Counts['failed'], $trx.Counts['skipped'], $trx.Counts['other'])
    Assert-SelfTestEqual 'a failure keeps its first message line' 'A.Fail: boom' ("$($trx.Failed[0].name): $($trx.Failed[0].message)")
    Assert-SelfTestEqual 'a test that wrote nothing did its work, as far as anyone can tell' 0 @($trx.NotDone).Count
    $green = ConvertFrom-TrxText ("<TestRun $ns><Results><UnitTestResult testName=`"A.Pass`" outcome=`"Passed`" /></Results></TestRun>")
    $empty = ConvertFrom-TrxText ("<TestRun $ns><Results></Results></TestRun>")

    Write-Host '== a passed test that did not do its work is not counted as one that did =='
    $resultXml = { param([string] $name, [string] $outcome, [string] $output) "<UnitTestResult testName=`"$name`" outcome=`"$outcome`"><Output><StdOut>$output</StdOut></Output></UnitTestResult>" }
    $alone = 'NOT RUN: the measurement runs only in a run that selects it alone.'
    $gone = 'PROVED NOTHING: driving the pane iterated nothing - here.'
    $workXml = (& $resultXml 'N.T2.Pass.Works' 'Passed' "looked at 3 stores`nnothing NOT RUN here") +
        (& $resultXml 'N.T2.Window.Waits(cell: &quot;a.b&quot;)' 'Passed' "q149 08:15:02.123: NOT RUN: nothing to drive on this machine (a).") +
        (& $resultXml 'N.T2.Pane.Rewrites' 'Passed' "3 drafts made`n$gone") + (& $resultXml 'N.T2.Pane.Stops' 'Passed' "  $gone") +
        (& $resultXml 'N.T3.Both.Says' 'Passed' "$gone`n$alone") + (& $resultXml 'N.T2.Pane.Fails' 'Failed' $gone)
    foreach ($i in 1..7) { $workXml += (& $resultXml "N.T2.Measure.Cell(n: $i)" 'Passed' $alone) }
    $workTrx = ConvertFrom-TrxText "<TestRun $ns><Results>$workXml</Results></TestRun>"
    $work = Get-SuiteWork $workTrx
    Assert-SelfTestEqual 'of 12 passed, one did its work, nine did not run and two proved nothing; a failed one is only failed' '1|9|2' "$($work.DidTheirWork)|$($work.NotRun.Count)|$($work.ProvedNothing.Count)"
    Assert-SelfTestEqual 'the suite line says so, and the counts beside it stay' 'suite      13 total: 12 passed (1 did their work, 9 NOT RUN, 2 PROVED NOTHING), 1 failed, 0 skipped; dotnet test exit 1' (Format-SuiteLine $workTrx 1)
    $workLines = @(Format-SuiteWorkLines $workTrx @($gone, 'PROVED NOTHING: a fixture saw no store.'))
    Assert-SelfTestEqual 'below it each reason stands once, with how many gave it and which: many by class, few by name, a line of nobody''s as it is' @(
        '', 'NOT RUN - 9 passed test(s) did none of their work, and said why',
        '  8 x the measurement runs only in a run that selects it alone.', '      Measure (7), Both',
        '  1 x nothing to drive on this machine (a).', '      Window.Waits',
        '', 'PROVED NOTHING - 2 passed test(s) found nothing to check, in all or in part',
        '  2 x driving the pane iterated nothing - here.', '      Pane.Rewrites, Pane.Stops',
        '  no passed test''s own: a fixture saw no store.') $workLines
    Assert-SelfTestEqual 'nothing to say is nothing said' 0 @(Format-SuiteWorkLines $green @()).Count
    Assert-SelfTestEqual 'and without a TRX file the console''s lines still stand' 'suite      no TRX file|3|PROVED NOTHING - 0 passed test(s) found nothing to check, in all or in part' "$(Format-SuiteLine $null $null)|$(@(Format-SuiteWorkLines $null @($gone)).Count)|$(@(Format-SuiteWorkLines $null @($gone))[1])"
    Assert-SelfTestEqual 'and it is no part of the verdict: the same run without a failure passes' 'PASS' (Get-LiveVerdict '' '' ([pscustomobject]@{ Counts = @{ total = 1; passed = 1; failed = 0; skipped = 0; other = 0 }; Failed = @(); Skipped = @(); NotDone = @([pscustomobject]@{ name = 'N.T2.Measure.Cell'; kind = 'NOT RUN'; said = $alone }) }) (Read-ConsoleFacts '') 0 0 $true).Verdict
    $workJson = (New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $workTrx $null -1 1 $true) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Indexed' -Filter 'f' -Narrowed $true -Trx $workTrx -Console $null -Crashes -1 -SuiteExit 1 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd') | ConvertTo-Json -Depth 8
    $workBack = $workJson | ConvertFrom-Json
    Assert-SelfTestEqual 'summary.json has the counts, and every name with its reason' "12|1|9|2|N.T2.Pane.Rewrites|$gone" "$($workBack.suite.passed)|$($workBack.suite.passedAndDidTheirWork)|$($workBack.notRun.count)|$($workBack.provedNothing.count)|$(@($workBack.provedNothing.tests)[0].name)|$(@($workBack.provedNothing.tests)[0].said)"
    $measures = (Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\Q149ComposeMeasurement.cs')) + (Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveComposeDrafts.cs'))
    Assert-SelfTestEqual 'the measurements say it in the words and behind the time stamp this reads' $true ($measures.Contains('"NOT RUN: the Q149 measurement') -and $measures.Contains('"q149 " + DateTime.UtcNow.ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture) + ": " + line'))

    Write-Host '== the console reader =='
    $clean = Read-ConsoleFacts ((@(
        '[xUnit.net 00:00:50.26]         post-suite: 0 tagged artifacts (incl. Archive), 0 test folders',
        '[xUnit.net 00:06:14.41]         PROVED NOTHING: the retry-guidance check iterated nothing - here.',
        '  PROVED NOTHING: the retry-guidance check iterated nothing - here.',
        'PROVED NOTHING: step 3b iterated nothing - here.',
        "[xUnit.net 00:08:10.68]             artifact sweep: 4 store(s) - 2 swept, 2 counted and left alone ('bystander@vm.invalid', 'Corpus A')",
        '[xUnit.net 00:08:10.68]             sweep[tier@vm.invalid]: taggedArtifacts=0',
        '  sweep[Corpus A]: taggedArtifacts=0 - COUNTED, NOT SWEPT (declared BYSTANDER)',
        "[tripwire] post-run census of 'tier@vm.invalid': 18 mail folder(s), 18 folder(s) measured, 0 folder(s), 0 item(s) identified, 244 ms.",
        '[tripwire] post-run census in 1331 ms (identified 11 folder(s)/308 item(s)); 0 failure(s), 1 note(s); retry: none needed.'
    )) -join "`r`n")
    Assert-SelfTestEqual 'PROVED NOTHING lines are counted once each' 2 $clean.ProvedNothing.Count
    Assert-SelfTestEqual 'a sweep ran, and every store ended at zero' @('True', '0') @($clean.SweepRan, $clean.ArtifactsLeft)
    Assert-SelfTestEqual 'the census reported no failure' 0 $clean.Tripwire
    $dirty = Read-ConsoleFacts ("artifact sweep: 2 store(s) - 2 swept, 0 counted and left alone`nsweep[a@b]: taggedArtifacts=0`nsweep[c@d]: taggedArtifacts=2`n[tripwire] post-run census in 9 ms (identified 0 folder(s)/0 item(s)); 3 failure(s), 0 note(s); retry: none needed.")
    Assert-SelfTestEqual 'the worst store counts' 2 $dirty.ArtifactsLeft
    Assert-SelfTestEqual 'census failures are read' 3 $dirty.Tripwire
    $silent = Read-ConsoleFacts 'nothing to see'
    Assert-SelfTestEqual 'no sweep is unknown, not zero' @('False', 'True') @($silent.SweepRan, ($null -eq $silent.ArtifactsLeft))
    Assert-SelfTestEqual 'no census is unknown, not zero' $true ($null -eq $silent.Tripwire)

    Write-Host '== console.txt as text =='
    $utf16 = [System.Text.Encoding]::Unicode
    [byte[]] $whole = [byte[]](0xFF, 0xFE) + $utf16.GetBytes('sweep[tier@vm.invalid]: taggedArtifacts=0' + "`r`n" + 'caf' + [char]0xE9 + "`r`n")
    Assert-SelfTestEqual 'a whole run''s file, UTF-16 with its BOM, is read as that, every character kept' @('0', 'True') @((Read-ConsoleFacts (ConvertFrom-ConsoleBytes $whole)).ArtifactsLeft, (ConvertFrom-ConsoleBytes $whole).Contains('caf' + [char]0xE9))
    Assert-SelfTestEqual 'a UTF-8 file with its BOM is read as that' 'sweep[a]: taggedArtifacts=3' (ConvertFrom-ConsoleBytes ([byte[]](0xEF, 0xBB, 0xBF) + [System.Text.Encoding]::UTF8.GetBytes('sweep[a]: taggedArtifacts=3')))
    Assert-SelfTestEqual 'nothing is empty' '' (ConvertFrom-ConsoleBytes ([byte[]]@()))
    Assert-SelfTestEqual 'the run reads its console through the decoder' $true $runCode.Contains('$consoleFacts = Read-ConsoleFacts (ConvertFrom-ConsoleBytes ([System.IO.File]::ReadAllBytes($consoleFile.FullName)))')

    Write-Host '== the artifact ledger''s lines =='
    $ledgerClean = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        'ledger after the folders were swept: 52 item(s) of this run recorded by EntryID in 1 store(s); 0 record(s) not taken - no store, or no marker of 12 characters or more',
        '[xUnit.net 00:08:10.68]     ledger sweep[tier@vm.invalid] after the folders were swept: 52 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        '    ledger sweep[tier@vm.invalid] after the folders were swept: 52 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        '[tripwire] post-run census in 1331 ms (identified 11 folder(s)/308 item(s)); 0 failure(s), 1 note(s); retry: none needed.'
    )) -join "`r`n")
    Assert-SelfTestEqual 'a clean ledger sweep is read' @('True', '0', '52', '0', 'False', '0', '0') @($ledgerClean.LedgerSwept, $ledgerClean.LedgerLeft, $ledgerClean.LedgerLookedUp, $ledgerClean.LedgerFound, $ledgerClean.LedgerAfterRestart, @($ledgerClean.OutlookEnds).Count, @($ledgerClean.NotRestarted).Count)
    $ledgerCrash = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        "OUTLOOK ENDED UNEXPECTEDLY in the collection 'ComposeSurface': pid 6068 with exit code 0xC0000005 - the run's items are swept now, and again once Outlook has been restarted",
        'ledger sweep[tier@vm.invalid] after Outlook ended unexpectedly: 301 looked up by EntryID, 1 found, 1 removed, 0 refused, 0 still in the store',
        'ledger sweep[tier@vm.invalid] after Outlook restarted: 301 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store'
    )) -join "`n")
    Assert-SelfTestEqual 'an unexpected end, the item the tables missed removed, and the sweep after the restart are read' @('1', '1', '1', 'True', '301', 'False') @(@($ledgerCrash.OutlookEnds).Count, $ledgerCrash.LedgerFound, $ledgerCrash.LedgerRemoved, $ledgerCrash.LedgerAfterRestart, $ledgerCrash.LedgerLookedUp, $ledgerCrash.EndedAgain)
    $ledgerLeftOpen = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        'ledger sweep[tier@vm.invalid] after the folders were swept: 9 looked up by EntryID, 2 found, 0 removed, 2 refused, 2 STILL IN THE STORE',
        "LEDGER SWEEP: 2 item(s) this run recorded still open by their EntryID in 'tier@vm.invalid' after the folders were swept (2 refused for want of the tag and a marker they were recorded with, 0 purge(s) failed). The live tier must end with none anywhere (mailbox-safety rule 4) - check the store by hand before running again."
    )) -join "`n")
    Assert-SelfTestEqual 'an item still open by its EntryID is read, in capitals, and its refusal' @('2', '1') @($ledgerLeftOpen.LedgerLeft, @($ledgerLeftOpen.LedgerRefusals).Count)
    $ledgerNoRestart = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        "OUTLOOK ENDED UNEXPECTEDLY in the collection 'Phase2': pid 77 (its exit code not read) - the run's items are swept now, and again once Outlook has been restarted",
        'ledger sweep[tier@vm.invalid] after Outlook ended unexpectedly: 3 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        "OUTLOOK NOT RESTARTED after it ended unexpectedly in the collection 'Phase2': the stop stood aside for a person at the keyboard - zero artifacts is not proven"
    )) -join "`n")
    Assert-SelfTestEqual 'an Outlook not restarted is read' @('1', 'False') @(@($ledgerNoRestart.NotRestarted).Count, $ledgerNoRestart.LedgerAfterRestart)
    $ledgerEndless = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        "OUTLOOK ENDED UNEXPECTEDLY in the collection 'Phase2': pid 77 with exit code 0xC0000005 - the run's items are swept now, and again once Outlook has been restarted",
        'ledger sweep[tier@vm.invalid] after Outlook restarted: 3 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        "OUTLOOK ENDED UNEXPECTEDLY AGAIN while the run's items were swept after the restart, in the collection 'Phase2': pid 81 with exit code 0xC0000005 - zero artifacts is not proven"
    )) -join "`n")
    Assert-SelfTestEqual 'an Outlook that ended during the sweep after the restart is read' 'True' $ledgerEndless.EndedAgain
    $sweepCs = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveArtifactSweep.cs')
    $ledgerCs = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveArtifactLedger.cs')
    Assert-SelfTestEqual 'the lines read here are the ones the suite writes' $true ($sweepCs.Contains('public const string OutlookEndedUnexpectedly = "OUTLOOK ENDED UNEXPECTEDLY";') -and $sweepCs.Contains('public const string OutlookNotRestarted = "OUTLOOK NOT RESTARTED";') -and $sweepCs.Contains('OutlookEndedUnexpectedly + " AGAIN while') -and $sweepCs.Contains('"LEDGER SWEEP: ') -and $ledgerCs.Contains('public const string AfterRestart = "after Outlook restarted";') -and $ledgerCs.Contains('public const string StillThere = "STILL IN THE STORE";') -and $ledgerCs.Contains('" looked up by EntryID, " + Number(Found) + " found, " + Number(Removed) + " removed, "') -and $ledgerCs.Contains('+ Number(Refused) + " refused, " + Number(Still) + " " + (Still > 0 ? StillThere : "still in the store")') -and $ledgerCs.Contains('string line = "ledger sweep[" + Store + "] " + Stage + ": "') -and $ledgerCs.Contains('return "LEDGER SWEEP: "'))

    Write-Host '== PROVEN =='
    Assert-SelfTestEqual 'a commit without the ledger is proven by the folders'' sweep alone' @('True', 'PROVEN by the folders'' sweep, 0 left in every store; the commit under test has no artifact ledger, so nothing was looked up by its EntryID') @((Get-ArtifactProof $clean 0 $false).Proven, (Get-ArtifactProof $clean 0 $false).Text)
    Assert-SelfTestEqual 'with the ledger in the commit and no ledger sweep: not proven' @('False', 'NOT PROVEN - no ledger sweep ran, so no item of this run was looked up by its EntryID') @((Get-ArtifactProof $clean 0 $true).Proven, (Get-ArtifactProof $clean 0 $true).Text)
    Assert-SelfTestEqual 'a clean ledger sweep proves it' @('True', 'PROVEN - 0 left in every store after the folders'' sweep, and no item of this run still open by its EntryID (as many as 52 looked up in one sweep; 0 found and 0 removed by the ledger)') @((Get-ArtifactProof $ledgerClean 0 $true).Proven, (Get-ArtifactProof $ledgerClean 0 $true).Text)
    Assert-SelfTestEqual 'an unexpected end with the sweep after the restart proves it, and says so' @('True', 'True') @((Get-ArtifactProof $ledgerCrash 1 $true).Proven, (Get-ArtifactProof $ledgerCrash 1 $true).Text.EndsWith(', swept again after Outlook restarted'))
    Assert-SelfTestEqual 'an item still open: not proven' 'False' (Get-ArtifactProof $ledgerLeftOpen 0 $true).Proven
    Assert-SelfTestEqual 'Outlook not restarted: not proven' @('False', 'NOT PROVEN - Outlook ended unexpectedly and was not restarted for the second sweep') @((Get-ArtifactProof $ledgerNoRestart 0 $true).Proven, (Get-ArtifactProof $ledgerNoRestart 0 $true).Text)
    Assert-SelfTestEqual 'an Outlook that ended again: not proven' 'False' (Get-ArtifactProof $ledgerEndless 0 $true).Proven
    Assert-SelfTestEqual 'a crash the runner counted with no sweep after a restart: not proven, though the suite saw no end' @('False', 'NOT PROVEN - Outlook ended unexpectedly or crashed, and no sweep ran in a restarted Outlook') @((Get-ArtifactProof $ledgerClean 1 $true).Proven, (Get-ArtifactProof $ledgerClean 1 $true).Text)
    Assert-SelfTestEqual 'unreadable crash events decide nothing' 'True' (Get-ArtifactProof $ledgerClean -1 $true).Proven
    Assert-SelfTestEqual 'a tagged item left by the folders'' sweep: not proven' 'False' (Get-ArtifactProof $dirty 0 $true).Proven
    Assert-SelfTestEqual 'no console: not proven' 'False' (Get-ArtifactProof $null 0 $true).Proven
    $noCounts = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'ledger sweep[tier@vm.invalid] after the folders were swept: 52 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        '[tripwire] post-run census in 1331 ms (identified 11 folder(s)/308 item(s)); 0 failure(s), 1 note(s); retry: none needed.'
    )) -join "`n")
    Assert-SelfTestEqual 'a sweep whose counts did not come back: not proven' 'NOT PROVEN - the artifact sweep reported no store' (Get-ArtifactProof $noCounts 0 $true).Text
    $manyFaults = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=3',
        'ledger sweep[tier@vm.invalid] after the folders were swept: 9 looked up by EntryID, 2 found, 0 removed, 2 refused, 2 STILL IN THE STORE'
    )) -join "`n")
    Assert-SelfTestEqual 'of two reasons the summary says the first' 'NOT PROVEN - most left in a store after a sweep: 3' (Get-ArtifactProof $manyFaults 0 $true).Text
    Assert-SelfTestEqual 'a fact that is not there counts none, where @() would count one' @(0, 0, 2) @((Get-FactCount $null), (Get-FactCount @()), (Get-FactCount @('a', 'b')))
    Assert-SelfTestEqual 'the run asks git whether the commit under test has the ledger' $true ($runCode.Contains('& git -C $repo cat-file -e "${sha}:McpServer/OutlookAI.McpServer.Tests/T2/LiveArtifactLedger.cs"') -and $runCode.Contains('$hasLedger = ($LASTEXITCODE -eq 0)'))
    Assert-SelfTestEqual 'and the verdict, the green checkpoint, the summary, summary.json and the Exchange marker ledger are told' $true ($runCode.Contains('$verdict = Get-LiveVerdict $stage $stageWhy $trx $consoleFacts $crashes $suiteExit $narrowed $hasLedger') -and $runCode.Contains('(Get-LiveVerdict $stage $stageWhy $trx $consoleFacts $crashes $suiteExit $narrowed $hasLedger).Verdict -eq ''PASS''') -and $runCode.Contains('$artifactText = (Get-ArtifactProof $consoleFacts $crashes $hasLedger).Text') -and $runCode.Contains('-CrashDumps $crashDumpState -HasLedger $hasLedger') -and $runCode.Contains('$ledgerOutcome = (Get-ArtifactProof $consoleFacts $crashes $hasLedger).Proven'))

    Write-Host '== the verdict =='
    Assert-SelfTestEqual 'green tests and clean proofs are PASS' 'PASS' (Get-LiveVerdict '' '' $green $clean 0 0 $false).Verdict
    Assert-SelfTestEqual 'a failed test is FAIL' 'FAIL' (Get-LiveVerdict '' '' $trx $clean 0 1 $false).Verdict
    Assert-SelfTestEqual 'an Outlook crash fails a green run' 'FAIL' (Get-LiveVerdict '' '' $green $clean 1 0 $false).Verdict
    Assert-SelfTestEqual 'an artifact left fails a green run' 'FAIL' (Get-LiveVerdict '' '' $green $dirty 0 0 $false).Verdict
    Assert-SelfTestEqual 'a full run with no sweep is FAIL - not proven' 'FAIL' (Get-LiveVerdict '' '' $green $silent 0 0 $false).Verdict
    Assert-SelfTestEqual 'a narrowed run with no sweep can PASS' 'PASS' (Get-LiveVerdict '' '' $green $silent 0 0 $true).Verdict
    Assert-SelfTestEqual 'a non-zero dotnet exit over a green TRX is FAIL' 'FAIL' (Get-LiveVerdict '' '' $green $clean 0 1 $false).Verdict
    Assert-SelfTestEqual 'an exit of dotnet test that did not come back is FAIL, in a narrowed run too: a fixture may have failed' 'FAIL FAIL' "$((Get-LiveVerdict '' '' $green $clean 0 $null $false).Verdict) $((Get-LiveVerdict '' '' $green $clean 0 $null $true).Verdict)"
    Assert-SelfTestEqual 'so is a console that did not come back' 'FAIL FAIL' "$((Get-LiveVerdict '' '' $green $null 0 0 $false).Verdict) $((Get-LiveVerdict '' '' $green $null 0 0 $true).Verdict)"
    Assert-SelfTestEqual 'a full run whose sweep''s counts did not come back is FAIL, in the proof''s own words' 'zero tagged artifacts is not proven: the artifact sweep reported no store' (Get-LiveVerdict '' '' $green $noCounts 0 0 $false $true).Why
    Assert-SelfTestEqual 'and a narrowed one is not held to it' 'PASS' (Get-LiveVerdict '' '' $green $noCounts 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'the verdict says every reason' 'zero tagged artifacts is not proven: most left in a store after a sweep: 3; zero tagged artifacts is not proven: the ledger sweep found as many as 2 item(s) of this run still open by their EntryID' (Get-LiveVerdict '' '' $green $manyFaults 0 0 $true $true).Why
    Assert-SelfTestEqual 'a filter that selected nothing is FAIL' 'FAIL' (Get-LiveVerdict '' '' $empty $clean 0 0 $true).Verdict
    Assert-SelfTestEqual 'an item of the run still open by its EntryID fails even a narrowed run' 'FAIL' (Get-LiveVerdict '' '' $green $ledgerLeftOpen 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'an Outlook not restarted for the second sweep fails a narrowed run' 'FAIL' (Get-LiveVerdict '' '' $green $ledgerNoRestart 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'an Outlook that ended again fails a narrowed run' 'FAIL' (Get-LiveVerdict '' '' $green $ledgerEndless 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'a full run of a commit with the ledger and no ledger sweep is FAIL' 'FAIL' (Get-LiveVerdict '' '' $green $clean 0 0 $false $true).Verdict
    Assert-SelfTestEqual 'and of a commit without it is PASS' 'PASS' (Get-LiveVerdict '' '' $green $clean 0 0 $false $false).Verdict
    Assert-SelfTestEqual 'a full run with a clean ledger sweep is PASS' 'PASS' (Get-LiveVerdict '' '' $green $ledgerClean 0 0 $false $true).Verdict
    Assert-SelfTestEqual 'and with an unexpected end swept again after the restart too' 'PASS' (Get-LiveVerdict '' '' $green $ledgerCrash 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'no TRX after the suite ran is FAIL' 'FAIL' (Get-LiveVerdict '' '' $null $clean 0 0 $false).Verdict
    Assert-SelfTestEqual 'nor is a green run whose crashes could not be counted' 'FAIL' (Get-LiveVerdict '' '' $green $clean -1 0 $false).Verdict
    Assert-SelfTestEqual 'a stage that broke is BUILD' 'BUILD' (Get-LiveVerdict 'BUILD' 'the payload did not build' $null $null -1 $null $false).Verdict
    Assert-SelfTestEqual 'a run that never reached the suite is INFRA' 'INFRA' (Get-LiveVerdict 'INFRA' 'the lease stayed taken' $null $null -1 $null $false).Verdict
    Assert-SelfTestEqual 'an unfinished run still fails on what failed' 'FAIL' (Get-LiveVerdict 'INFRA' 'the guest went away' $trx $null -1 $null $false).Verdict
    $passedRun = [pscustomobject]@{ Verdict = 'PASS'; Why = '' }
    Assert-SelfTestEqual 'green tests on a guest that was left as asked stay a PASS' 'PASS||PASS' "$((Add-RestFaults $passedRun @()).Verdict)|$((Add-RestFaults $passedRun @()).Why)|$((Add-RestFaults $passedRun $null).Verdict)"
    Assert-SelfTestEqual 'on one that was not they are none, and the reason stands on the first line' 'INFRA|the tests passed, but the guest was not saved; the checkpoint X was not taken' "$((Add-RestFaults $passedRun @('the guest was not saved', 'the checkpoint X was not taken')).Verdict)|$((Add-RestFaults $passedRun @('the guest was not saved', 'the checkpoint X was not taken')).Why)"
    Assert-SelfTestEqual 'a failed test stays the verdict' 'FAIL|1 test(s) did not pass - and the guest was not saved' "$((Add-RestFaults ([pscustomobject]@{ Verdict = 'FAIL'; Why = '1 test(s) did not pass' }) @('the guest was not saved')).Verdict)|$((Add-RestFaults ([pscustomobject]@{ Verdict = 'FAIL'; Why = '1 test(s) did not pass' }) @('the guest was not saved')).Why)"
    Assert-SelfTestTrue 'the run notes each of them: a green checkpoint not taken, a lease lost, a period not put back, a checkpoint not restored, a guest not saved' ((@('$restFaults += "the checkpoint $GreenCheckpoint was not taken', '$restFaults += "the guest was not put at rest', '$restFaults += "the test account''s period is still changed', '$restFaults += "$restOn was not restored', 'if (-not $checkpointActions[''saved'']) { $restFaults += ') | Where-Object { -not $runCode.Contains($_) }).Count -eq 0 -and $runCode.Contains("`$verdict = Add-RestFaults `$verdict `$restFaults`n"))
    Assert-SelfTestEqual 'exit codes' @('0', '1', '2', '3', '4') @($ExitCodes['PASS'], $ExitCodes['FAIL'], $ExitCodes['BUILD'], $ExitCodes['INFRA'], $ExitCodes['REFUSED'])

    Assert-SelfTestEqual 'the start names the guest it takes, for the processor budget, and its ticket, for the order the budget is given out in' $true ($runCode.Contains('$start = Enter-TestbedStart -Look $look -Run $runId -VmName $guest.Name -Ticket $ticket'))

    Write-Host '== the clock held (guest\Set-GuestClockHold.ps1) =='
    $held = Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=False`r`nCLOCK-HOLD-EXIT 0"
    Assert-SelfTestEqual 'periodic time adjustment on at the normal rate, and exit 0: held' 'True' $held.Held
    Assert-SelfTestEqual 'and the run says so' "Windows' hourly check of the clock against the VM's hardware clock is off (periodic time adjustment on, 156250 per 156250, the normal rate)" $held.Text
    Assert-SelfTestEqual 'still off, as every frozen checkpoint holds it: not held' @('False', 'it reads periodic time adjustment off, 156250 per 156250') @((Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=True`r`nCLOCK-HOLD-EXIT 1").Held, (Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=True`r`nCLOCK-HOLD-EXIT 1").Text)
    Assert-SelfTestEqual 'on at another rate, which would make the clock run fast or slow: not held' 'False' (Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156000 increment=156250 disabled=False`r`nCLOCK-HOLD-EXIT 0").Held
    Assert-SelfTestEqual 'the right state with the script''s exit not 0: not held' 'False' (Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=False`r`nCLOCK-HOLD-EXIT 1").Held
    Assert-SelfTestEqual 'a call that failed: not held, and why' @('False', 'the call failed: this account may not change the system time here') @((Get-ClockHoldVerdict "CLOCK-HOLD-FAILED this account may not change the system time here`r`nCLOCK-HOLD-EXIT 1").Held, (Get-ClockHoldVerdict "CLOCK-HOLD-FAILED this account may not change the system time here`r`nCLOCK-HOLD-EXIT 1").Text)
    Assert-SelfTestEqual 'no state at all: not held' @('False', 'the guest reported no state') @((Get-ClockHoldVerdict 'GUEST-CALL-THREW: x').Held, (Get-ClockHoldVerdict 'GUEST-CALL-THREW: x').Text)
    $holdScript = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$ClockHoldScript"))
    Assert-SelfTestEqual 'the guest script prints the line this verdict reads' $true ($holdScript.Contains('return "CLOCK-HOLD adjustment=$Adjustment increment=$Increment disabled=$Disabled"') -and $holdScript.Contains('Write-Host "CLOCK-HOLD-FAILED $why"'))
    $holdAt = $runCode.IndexOf('$o = Invoke-Guest ''clock-hold''')
    Assert-SelfTestEqual 'the clock is held after the restore and once the script is staged, before anything else on the guest' $true ($holdAt -gt $runCode.IndexOf('Restore-Guest $Checkpoint') -and $holdAt -gt $runCode.IndexOf("`$o = Invoke-Guest 'scripts' ") -and $runCode.IndexOf("`$o = Invoke-Guest 'scripts' ") -gt 0 -and $holdAt -lt $runCode.IndexOf("Invoke-Guest 'swap'"))
    Assert-SelfTestEqual 'on a frozen guest only, and before the frozen-clock guard and the suite' $true ($runCode.Substring(0, $holdAt).TrimEnd().EndsWith('if ($startIsFrozen) {') -and $holdAt -lt $runCode.IndexOf("Confirm-FrozenClock 'frozen-clock'"))
    Assert-SelfTestEqual 'a clock not held stops the run before the tests, as staging that failed' $true ($runCode.Contains('if (-not $clockHold.Held) { throw "the guest''s hourly clock check is still on'))
    Assert-SelfTestEqual 'and the guest gets THIS checkout''s script, whatever commit is tested' $true ($OwnGuestScripts -contains $ClockHoldScript -and $runCode.Contains('Where-Object { $OwnGuestScripts -notcontains $_.Name -and $_.Name -notlike ''*.SelfTest.ps1'' }') -and $runCode.Contains('$OwnGuestScripts | ForEach-Object { [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\guest\$_")) }'))
    Assert-SelfTestEqual 'summary.json records it' $true ($runCode.Contains("`$summary['clockHold'] = [ordered]@{ held = [bool]`$clockHold.Held; state = `$clockHold.Text }"))

    Write-Host '== summary.json =='
    $one = New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $trx $clean 0 1 $false) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Indexed' -Filter 'f' -Narrowed $false -Trx $trx -Console $clean -Crashes 0 -SuiteExit 1 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd'
    $json = $one | ConvertTo-Json -Depth 8
    $back = $json | ConvertFrom-Json
    Assert-SelfTestEqual 'one failed test is still an array' $true ($json -match '"failed":\s*\[')
    Assert-SelfTestEqual 'one skipped test is still an array' $true ($json -match '"skipped":\s*\[')
    Assert-SelfTestEqual 'the PROVED NOTHING lines are an array' $true ($json -match '"lines":\s*\[')
    Assert-SelfTestEqual 'the verdict, exit code and proofs round-trip' @('FAIL', '1', 'True', 'True') @($back.verdict, $back.exitCode, $back.artifacts.proven, $back.tripwire.reported)
    $withLedger = (New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $green $ledgerCrash 1 0 $true $true) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Unindexed3' -Filter 'f' -Narrowed $true -Trx $green -Console $ledgerCrash -Crashes 1 -SuiteExit 0 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd' -HasLedger $true) | ConvertTo-Json -Depth 8
    $ledgerBack = ($withLedger | ConvertFrom-Json).artifacts
    Assert-SelfTestEqual 'summary.json says what the ledger proved' @('True', 'True', 'True', '1', '1', '0') @($ledgerBack.proven, $ledgerBack.ledger.inCommit, $ledgerBack.ledger.sweptAfterRestart, $ledgerBack.ledger.removed, @($ledgerBack.ledger.outlookEndedUnexpectedly).Count, $ledgerBack.ledger.leftOpenByEntryId)
    Assert-SelfTestEqual 'and its lists are arrays at every length' $true ($withLedger -match '"outlookEndedUnexpectedly":\s*\[' -and $withLedger -match '"notRestarted":\s*\[' -and $withLedger -match '"refusals":\s*\[')
    Assert-SelfTestEqual 'durations read as minutes and seconds' @('59 s', '1 m 00 s', '40 m 59 s') @((Format-Seconds 59.4), (Format-Seconds 60), (Format-Seconds 2459.9))
    $withDump = New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $green $clean 1 0 $false) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Indexed' -Filter 'f' -Narrowed $true -Trx $green -Console $clean -Crashes 1 -SuiteExit 0 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd' -CrashDumps ([ordered]@{ armed = $true; files = @([ordered]@{ name = 'OUTLOOK.EXE.4242.dmp'; fetched = $true }) })
    $dumpJson = $withDump | ConvertTo-Json -Depth 8
    Assert-SelfTestEqual 'one crash dump is still an array' $true ($dumpJson -match '"files":\s*\[')
    Assert-SelfTestEqual 'and the dump state round-trips' @('True', 'OUTLOOK.EXE.4242.dmp') @(($dumpJson | ConvertFrom-Json).crashDumps.armed, @(($dumpJson | ConvertFrom-Json).crashDumps.files)[0].name)

    Write-Host '== crash dumps =='
    $d = @(ConvertFrom-DumpListing "WERFAULT-LEFT 0`r`nDUMP 1288490188 OUTLOOK.EXE.4242.dmp`r`nDUMP 52428800 WINWORD.EXE.17.dmp`r`nnoise DUMP 1 x.dmp`r`n")
    Assert-SelfTestEqual 'the guest''s listing is read line by line, the program from the name' @('OUTLOOK.EXE.4242.dmp', '1288490188', 'OUTLOOK.EXE', 'WINWORD.EXE') @($d[0].Name, $d[0].Bytes, $d[0].Program, $d[1].Program)
    Assert-SelfTestEqual 'only whole DUMP lines count' 2 $d.Count
    Assert-SelfTestEqual 'no listing is no dump' 0 @(ConvertFrom-DumpListing 'WERFAULT-LEFT 0').Count
    Assert-SelfTestEqual 'an Outlook dump is a crash even when its event was not found' 1 (Merge-CrashCount 0 $d)
    Assert-SelfTestEqual 'the events count when they say more' 3 (Merge-CrashCount 3 $d)
    Assert-SelfTestEqual 'unreadable events with an Outlook dump are that dump' 1 (Merge-CrashCount -1 $d)
    Assert-SelfTestEqual 'unreadable events and no dump stay unreadable' -1 (Merge-CrashCount -1 @())
    Assert-SelfTestEqual 'a Word dump alone is no Outlook crash' 0 (Merge-CrashCount 0 @($d[1]))
    Assert-SelfTestEqual 'a dump that was there before the suite is no crash of this run, and is not fetched' @('0', '0') @(@(Select-NewDump $d $d).Count, (Merge-CrashCount 0 @(Select-NewDump $d $d)))
    Assert-SelfTestEqual 'one that came since is, beside an old one' @('WINWORD.EXE.17.dmp', '1') @((Select-NewDump $d @($d[0])).Name, @(Select-NewDump $d @($d[0])).Count)
    Assert-SelfTestEqual 'so is one of an old name and another size' 1 @(Select-NewDump @($d[0]) @(ConvertFrom-DumpListing 'DUMP 5 OUTLOOK.EXE.4242.dmp')).Count
    Assert-SelfTestEqual 'a guest without any before counts them all, and none is none' @('2', '0') @(@(Select-NewDump $d @()).Count, @(Select-NewDump @() $d).Count)
    $w = @(ConvertFrom-WerListing "WERFAULT-LEFT 0`r`nDUMP 9 OUTLOOK.EXE.1.dmp`r`nWERFILE 31548 AppCrash_OUTLOOK.EXE_ab12_cd34_5e6f.Report.wer  `r`nWER-REPORTS 1`r`nnoise WERFILE 1 x.wer`r`n")
    Assert-SelfTestEqual 'WER''s report files are read line by line, name and size, and nothing else is' @('1', 'AppCrash_OUTLOOK.EXE_ab12_cd34_5e6f.Report.wer', '31548') @($w.Count, $w[0].Name, $w[0].Bytes)
    Assert-SelfTestEqual 'a WER file is no dump, and a dump no WER file' @('1', '1') @(@(ConvertFrom-DumpListing "DUMP 9 OUTLOOK.EXE.1.dmp`r`nWERFILE 3 a.Report.wer").Count, @(ConvertFrom-WerListing "DUMP 9 OUTLOOK.EXE.1.dmp`r`nWERFILE 3 a.Report.wer").Count)
    $saverAt = $runCode.IndexOf('function Save-CrashDumps {')
    $werReadAt = $runCode.IndexOf('$script:werFound = @(ConvertFrom-WerListing $o)', [Math]::Max(0, $saverAt))
    $noDumpAt = $runCode.IndexOf('if ($script:dumpsFound.Count -eq 0) { return }', [Math]::Max(0, $saverAt))
    $beforeAt = $runCode.IndexOf('$script:dumpsBefore = @(ConvertFrom-DumpListing $o)')
    Assert-SelfTestEqual 'the dumps of earlier runs are listed at the arming, before the suite' $true ($beforeAt -gt 0 -and $beforeAt -lt $runCode.IndexOf('$suiteStarted = $true'))
    Assert-SelfTestEqual 'and only what came since, and what WER reported since, is copied, by name' $true ($runCode.Contains('-Include @($script:dumpsFound | ForEach-Object { $_.Name })') -and $runCode.Contains('-Include @($script:werFound | ForEach-Object { $_.Name })'))
    Assert-SelfTestEqual 'WER''s reports of an Outlook crash are kept even when no dump was written' $true ($saverAt -gt 0 -and $saverAt -lt $werReadAt -and $werReadAt -lt $noDumpAt)
    $stores = @('ProgramData\Microsoft\Windows\WER\ReportQueue', 'ProgramData\Microsoft\Windows\WER\ReportArchive', 'AppData\Local\Microsoft\Windows\WER\ReportQueue', 'AppData\Local\Microsoft\Windows\WER\ReportArchive')
    Assert-SelfTestEqual 'and every WER store is searched, the machine''s and each user''s' 4 @($stores | Where-Object { $at = $runCode.IndexOf($_, [Math]::Max(0, $saverAt)); $at -gt $saverAt -and $at -lt $werReadAt }).Count
    $dumpScript = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$CrashDumpScript"))
    Assert-SelfTestEqual 'the guest script''s default folder is the one fetched' $true $dumpScript.Contains("[string]   `$DumpFolder = '$GuestDumpDir'")
    Assert-SelfTestEqual 'every run arms the dumps, with this checkout''s script' $true ($runCode.Contains("& '`$GuestRoot\`$CrashDumpScript' -Execute -DumpFolder '`$GuestDumpDir'") -and $OwnGuestScripts -contains $CrashDumpScript)
    $sample = "CRASH DUMP x
EXCEPTION  access violation (0xC0000005), flags 0x0, on thread 4242
           at 0x00007FF8A1B2C3D4  wwlib.dll+0x7BA1A (fn wwlib.dll+0x7B900 +0x11A)
           READING 0x0000000000000018 - a null (or near-null) pointer

REGISTERS  x
  rax 0x0

STACK      the faulting thread
  00  wwlib.dll+0x7BA1A (fn wwlib.dll+0x7B900 +0x11A)
  01  combase.dll!CoTaskMemFree+0x10
  02  ntdll.dll!RtlUserThreadStart+0x2C
  (3 frame(s); end of stack)
"
    $hl = @(Get-DumpHeadline $sample 2)
    Assert-SelfTestEqual 'the headline: the exception, where, how - and the top frames, no more than asked' @('access violation', 'wwlib.dll+0x7BA1A', 'READING', '00  wwlib.dll+0x7BA1A', '01  combase.dll!CoTaskMemFree+0x10', '5') @($hl[0].Substring(11, 16), $hl[1].Substring(23, 17), $hl[2].Substring(0, 7), $hl[3].Substring(0, 21), $hl[4], $hl.Count)
    Assert-SelfTestEqual 'a report with no exception has no headline' 0 @(Get-DumpHeadline 'DUMP x').Count
    # Searched in the run's code alone. This check holds each text too, in the right order, so over the whole file it
    # could not fail.
    $fetchAt = $runCode.IndexOf('if ($suiteStarted) { Save-CrashDumps }')
    Assert-SelfTestEqual 'the dumps are fetched before the guest rests - the restore wipes them' $true ($fetchAt -gt 0 -and $fetchAt -lt $runCode.IndexOf('Restore-Guest $restOn'))

    # No build on the guest leaves a compiler server running into the next run, whose swap renames the tree: the SDK's
    # check, which builds the suite at staging, and the run itself.
    $ordinaryAt = $runCode.IndexOf('$liveScript = @"')
    $ordinaryEnd = $runCode.IndexOf('"@', [Math]::Max(0, $ordinaryAt))
    $noCompilerServer = "`$env:UseSharedCompilation = 'false'"
    $sdkCheck = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-DotnetSdk.ps1'))
    $ordinaryScript = $(if ($ordinaryAt -gt 0 -and $ordinaryEnd -gt $ordinaryAt) { $runCode.Substring($ordinaryAt, $ordinaryEnd - $ordinaryAt) } else { '' })
    Assert-SelfTestEqual 'a guest''s builds start no compiler server: the SDK''s check and the run' @($true, $true) @(($sdkCheck.Contains("`$env:MSBUILDDISABLENODEREUSE = '1'") -and $sdkCheck.Contains($noCompilerServer)), $ordinaryScript.Contains($noCompilerServer))

    Write-Host '== a run without OutlookAI''s own add-in (-WithoutAddIn) =='
    $paramAst = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$null).ParamBlock.Parameters
    $addInSwitch = @($paramAst | Where-Object { $_.Name.VariablePath.UserPath -eq 'WithoutAddIn' })
    Assert-SelfTestEqual 'the add-in stays as the checkpoint holds it unless -WithoutAddIn is given' 'switch|True' "$($addInSwitch[0].StaticType.Name.ToLowerInvariant() -replace 'switchparameter','switch')|$($null -eq $addInSwitch[0].DefaultValue)"
    Assert-SelfTestEqual 'and never beside -WithAddIn, which installs one' $true $runCode.Contains('if ($WithoutAddIn -and $WithAddIn) { Stop-Refused')
    Assert-SelfTestEqual 'a guest whose start is not frozen turns no add-in off: refused before the run, and thrown once the guest of a -Kind run is taken' @($true, $true) @($runCode.Contains('if ($WithoutAddIn -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused'), $runCode.Contains('if ($WithoutAddIn -and ($facts.Exchange -or -not $startIsFrozen)) { throw'))
    Assert-SelfTestEqual 'the summary says when the add-in was off' $true ($runCode.Contains('if ($WithoutAddIn) { $lines.Add("add-in     OutlookAI''s own $addInState") }'))
    $off = Get-AddInOffScript 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI'
    $err = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($off, [ref]$null, [ref]$err)
    Assert-SelfTestEqual 'the add-in''s step parses, and writes LoadBehavior 0 under the installer''s key and reads it back' '0|True' "$(@($err).Count)|$($off.Contains('Set-ItemProperty -LiteralPath $k -Name LoadBehavior -Value 0 -Type DWord') -and $off.Contains("'ADDIN-OFF {0} (was {1})'"))"
    Assert-SelfTestEqual 'the key is the one Install-OutlookAIAddIn.ps1 registers' $true ([System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-OutlookAIAddIn.ps1')) -match '(?m)^\$AddinRegistrationKey\s*=\s*''Software\\Microsoft\\Office\\Outlook\\Addins\\OutlookAI''' -and $AddInRegistryKey -eq 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI')
    $markScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-mark-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        New-Item -ItemType Directory -Path $markScratch | Out-Null
        $markIt = { param([string] $path) try { [string](& ([scriptblock]::Create((Get-AddInMarkScript $path 'abc123')))) } catch { 'threw' } }
        $unmarkable = Join-Path $markScratch 'shut'
        [System.IO.File]::WriteAllText($unmarkable, 'an earlier commit')
        [System.IO.File]::SetAttributes($unmarkable, 'ReadOnly')
        Assert-SelfTestEqual 'the file that says whose the add-in is counts as written once it reads the commit, and never when the write failed' 'ADDIN-MARKED abc123|threw' "$(& $markIt (Join-Path $markScratch 'free'))|$(& $markIt $unmarkable)"
        [System.IO.File]::SetAttributes($unmarkable, 'Normal')
    }
    finally { Remove-Item -LiteralPath $markScratch -Recurse -Force -ErrorAction SilentlyContinue }
    Assert-SelfTestTrue 'and the run takes no other answer than that commit' $runCode.Contains('if ($o -notmatch "(?m)^ADDIN-MARKED $sha\s*`$") { throw')
    $setAside = [regex]::Match($runCode, "-match '(\^\(server[^']*)'").Groups[1].Value.Replace('`$', '$')
    Assert-SelfTestEqual 'what the Exchange VM clears away is what a run set aside there, and nothing beside it' 'server.pre-20270101T120000Z nuget-offline.pre-20270101T120000Z' ((@('server.pre-20270101T120000Z', 'nuget-offline.pre-20270101T120000Z', 'traces.pre-20270101T120000Z', 'server.pre-20270101T120000Z.kept', 'my-src.pre-20270101T120000Z') | Where-Object { $setAside -and $_ -match $setAside }) -join ' ')
    Assert-SelfTestTrue 'and the copies of Windows'' error reports that an earlier run left on the guest go before this run makes its own' ($runner.Contains('if (Test-Path -LiteralPath `$stage) { Remove-Item -LiteralPath `$stage -Recurse -Force }'))
    $offAt = $runCode.IndexOf("            if (`$WithoutAddIn) {`n")
    Assert-SelfTestEqual 'the add-in goes off in the frozen start''s prepare, before the Outlook it hands the suite starts' $true ($offAt -gt 0 -and $offAt -lt $runCode.IndexOf("Invoke-Guest 'start-outlook' `"& '`$GuestRoot\Start-OutlookUnelevated.ps1' -Profile '`$TierProfileName'"))

    Write-Host '== the guest''s clock around every guest call =='
    $sample = "noise`r`nGUEST-CLOCK-BEFORE 2026-10-03T19:46:53.1234567Z W. Europe Standard Time`r`nSDK-EXECUTE-EXIT 0`r`nGUEST-CLOCK-AFTER 2026-10-03T19:47:53.6234567Z W. Europe Standard Time  `r`n"
    $r = Read-GuestClock $sample
    Assert-SelfTestEqual 'both readings are read: the UTC time, as UTC, and the zone, spaces and all' @('2026-10-03T19:46:53.1234567Z', 'W. Europe Standard Time', '2026-10-03T19:47:53.6234567Z', 'W. Europe Standard Time', 'Utc') @($r.Before.Utc.ToString('o'), $r.Before.Zone, $r.After.Utc.ToString('o'), $r.After.Zone, [string]$r.After.Utc.Kind)
    Assert-SelfTestEqual 'an output without the lines has no readings, and one line alone gives no shift' @('True', 'True', 'True') @(($null -eq (Read-GuestClock 'SDK-EXECUTE-EXIT 0').Before), ($null -eq (Read-GuestClock 'x GUEST-CLOCK-BEFORE 2026-10-03T19:46:53Z UTC').Before), ($null -eq (Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:46:53Z UTC") -HostBefore ([DateTime]::UtcNow) -HostAfter ([DateTime]::UtcNow))))
    $hostBefore = [DateTime]::new(2026, 11, 18, 6, 0, 0, [DateTimeKind]::Utc)
    $steady = Get-GuestClockShift -Readings $r -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(61)
    Assert-SelfTestEqual 'a call the guest''s clock kept time over: 60.5 s against 61, the guest weeks behind, not moved' @('60.5', '61.0', '-0.5', 'False') @((Format-ClockSeconds $steady.GuestSeconds), (Format-ClockSeconds $steady.HostSeconds), (Format-ClockSeconds $steady.ApartSeconds -Signed), $steady.Moved)
    $jump = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z UTC`nGUEST-CLOCK-AFTER 2026-10-03T21:35:00Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddMinutes(35)
    Assert-SelfTestEqual 'two hours forward in a call of 35 minutes is a move of 7200 s' @('+7200.0', 'True') @((Format-ClockSeconds $jump.ApartSeconds -Signed), $jump.Moved)
    $back = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z UTC`nGUEST-CLOCK-AFTER 2026-10-03T19:00:30Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(120)
    Assert-SelfTestEqual 'and a clock that ran 90 s short of this host''s moved too, backwards' @('-90.0', 'True') @((Format-ClockSeconds $back.ApartSeconds -Signed), $back.Moved)
    $edge = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z UTC`nGUEST-CLOCK-AFTER 2026-10-03T19:02:00Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(60)
    Assert-SelfTestEqual 'exactly the tolerance apart is still kept time' @('+60.0', 'False') @((Format-ClockSeconds $edge.ApartSeconds -Signed), $edge.Moved)
    $zoned = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z W. Europe Standard Time`nGUEST-CLOCK-AFTER 2026-10-03T19:00:10Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(10)
    Assert-SelfTestEqual 'another zone after than before is a move, however well the clock kept time' 'True' $zoned.Moved
    Assert-SelfTestEqual 'the log line says when, which call, both readings and how far apart' "2026-11-18T06:00:00.000Z  sdk-execute  guest 2026-10-03T19:46:53.123Z 'W. Europe Standard Time' to 2026-10-03T19:47:53.623Z 'W. Europe Standard Time', -3924786.9 s ahead of this host at the start; the guest's clock ran 60.5 s, this host's 61.0 s, -0.5 s apart" (Format-GuestClockLine -Call 'sdk-execute' -HostBefore $hostBefore -Readings $r -Shift $steady)
    Assert-SelfTestEqual 'and that a call''s clock was not read' $true ((Format-GuestClockLine -Call 'x' -HostBefore $hostBefore -Readings (Read-GuestClock '') -Shift $null).EndsWith('the guest''s clock was not read: the call''s output holds no GUEST-CLOCK line, or only one'))
    $records = @([pscustomobject]@{ Call = 'swap'; Shift = $steady }, [pscustomobject]@{ Call = 'live'; Shift = $jump }, [pscustomobject]@{ Call = 'crash-events'; Shift = $null })
    Assert-SelfTestEqual 'summary.txt names every move' "clock      MOVED in 1 of 3 guest calls: during 'live' the guest's clock ran 9300.0 s and this host's 2100.0 s, +7200.0 s apart; its zone 'UTC' throughout (guest-clock.log)" (Format-GuestClockSummary $records)
    Assert-SelfTestEqual 'or says the clock kept time, over how many calls, in which zone' "clock      the guest's clock kept to this host's, within 60 s, over every guest call it was read around: 1 of 2, in 'W. Europe Standard Time' (guest-clock.log)" (Format-GuestClockSummary @($records[0], $records[2]))
    Assert-SelfTestEqual 'and a run with no guest call says so' 'clock      no guest call was made' (Format-GuestClockSummary @())
    $runAst = [System.Management.Automation.Language.Parser]::ParseInput($runCode, [ref] $null, [ref] $null)
    $runBody = @{}
    foreach ($fn in $runAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { $runBody[$fn.Name] = $fn.Body.Extent.Text }
    $guestCallBlock = [string]($runAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$GuestCall' }, $false) | ForEach-Object { $_.Right.Extent.Text } | Select-Object -First 1)
    # Whether each text stands in the code, after the one before it.
    $inOrder = { param([string] $code, [string[]] $texts) $at = -1; foreach ($text in $texts) { $at = $code.IndexOf($text, $at + 1); if ($at -lt 0) { return "not found in its place: $text" } }; return 'in order' }
    # Windows' own updates and the test account's period on the Exchange VM (section 4.23).
    $pauseAt = $runCode.IndexOf("Suspend-WindowsUpdates 'windows-updates-pause' }")
    Assert-SelfTestEqual 'the run pauses them right after its scripts are there, before the payload''s swap and its own restart' $true ($pauseAt -gt $runCode.IndexOf("`$o = Invoke-Guest 'scripts' ") -and $pauseAt -lt $runCode.IndexOf("Invoke-Guest 'swap'") -and $pauseAt -lt $runCode.IndexOf("Restart-RunGuest 'restart'"))
    Assert-SelfTestEqual 'it goes back before a green checkpoint is taken and before the guest is saved' 'in order' (& $inOrder $runCode @("Write-OfflinePeriod 'period-all' `$KeepsAllMail", "Start-OutlookUnelevated.ps1' -Profile '`$outlookProfile'", "Invoke-Guest 'live'", 'Restore-OfflinePeriod', 'Checkpoint-VM -Name $facts.Name', 'finally {', 'try { Restore-OfflinePeriod }', 'Save-VM -Name $facts.Name'))
    $clockRead = { param([string] $when) "`"GUEST-CLOCK-$when `$([DateTime]::UtcNow.ToString('o')) `$([TimeZoneInfo]::Local.Id)`"" }
    Assert-SelfTestEqual 'a guest call reads the guest''s clock first and last' 'in order' (& $inOrder $guestCallBlock @((& $clockRead 'BEFORE'), 'Set-ExecutionPolicy -Scope Process', (& $clockRead 'AFTER')))
    Assert-SelfTestEqual 'and this host''s with the session open, before and after' 'in order' (& $inOrder ([string]$runBody['Invoke-Guest']) @('$session = Get-GuestSession', '$hostBefore = [DateTime]::UtcNow', '$out = Invoke-Command -Session $session -ScriptBlock $GuestCall ', '$hostAfter = [DateTime]::UtcNow', 'Add-GuestClockRecord $Name $out $hostBefore $hostAfter'))
    Assert-SelfTestEqual 'one that runs beside others too, until it ended and not until it was waited for' 'in order|in order' ("{0}|{1}" -f (& $inOrder ([string]$runBody['Start-GuestCall']) @('$session = Open-TestbedSession', '$before = [DateTime]::UtcNow', 'Invoke-Command -Session $session -ScriptBlock $GuestCall ', '-AsJob')), (& $inOrder ([string]$runBody['Complete-GuestCall']) @('Wait-Job -Job $Call.Job', '$Call.Job.PSEndTime', 'Receive-Job -Job $Call.Job', 'Add-GuestClockRecord $Call.Name $out $Call.Before $after', 'Stop-GuestCall $Call', "if (`$state -ne 'Completed') { throw")))
    Assert-SelfTestEqual 'and the guest reads its zone afresh each time, as its session''s process keeps the first it read' 2 ([regex]::Matches($guestCallBlock, [regex]::Escape('[TimeZoneInfo]::ClearCachedData()'))).Count
    Assert-SelfTestEqual 'every guest call goes through these: the only other is the clock read before the suite' $true (([regex]::Matches($runCode, '(?m)^\s*\$o = Invoke-Guest ')).Count -ge 10 -and ([regex]::Matches($runCode, 'Invoke-Command -Session ')).Count -eq 3 -and ([regex]::Matches($runCode, 'Invoke-Command -Session \$session -ScriptBlock \$GuestCall ')).Count -eq 2)
    Assert-SelfTestEqual 'only the call beside others gives way to them on the guest' $true ($runBody['Start-GuestCall'].Contains('$TimeoutSeconds, $true, $true -AsJob') -and $runBody['Invoke-Guest'].Contains('([bool]$Session0), $false 2>&1') -and $guestCallBlock.Contains("if (`$belowNormal) { [System.Diagnostics.Process]::GetCurrentProcess().PriorityClass = 'BelowNormal' }"))
    Assert-SelfTestEqual 'the scripts are packed before a guest is taken; the suite''s build starts after the swap, which reads the add-in''s installer once, and the suite only once it is TEST-READY' 'in order' (& $inOrder $runCode @('New-FlatArchive $guestScripts', '# ---- LEASE:', '"INSTALLER-READ ', "Invoke-Guest 'swap'", '$builtBeside = Test-SuiteBuiltBeside $startIsFrozen $o', "if (`$builtBeside) { `$suiteBuild = Start-GuestCall 'sdk-execute' `$sdkCheck 1800 }", "else { Confirm-SuiteReady (Invoke-Guest 'sdk-execute' `$sdkCheck 1800 -Session0) }", "Confirm-FrozenClock 'frozen-clock'", "Start-OutlookUnelevated.ps1' -Profile '`$TierProfileName'", 'Confirm-SuiteReady (Complete-GuestCall $call)', '$suiteStarted = $true', "Invoke-Guest 'live'", 'Restore-Guest $restOn', 'Stop-GuestCall $suiteBuild'))
    $flatScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-flat-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        foreach ($name in 'a\one.ps1', 'b\two.cs') { New-Item -ItemType Directory -Force -Path (Split-Path -Parent (Join-Path $flatScratch $name)) | Out-Null; [System.IO.File]::WriteAllText((Join-Path $flatScratch $name), $name) }
        New-FlatArchive @((Join-Path $flatScratch 'a\one.ps1'), (Join-Path $flatScratch 'b\two.cs')) (Join-Path $flatScratch 'flat.zip')
        Expand-Archive -LiteralPath (Join-Path $flatScratch 'flat.zip') -DestinationPath (Join-Path $flatScratch 'out') -Force
        Assert-SelfTestEqual 'the archive holds each file at its root, whatever folder it came from' 'one.ps1=a\one.ps1|two.cs=b\two.cs' ((@(Get-ChildItem -LiteralPath (Join-Path $flatScratch 'out') -Recurse -File | Sort-Object Name | ForEach-Object { "$($_.FullName.Substring((Join-Path $flatScratch 'out').Length + 1))=$([System.IO.File]::ReadAllText($_.FullName))" })) -join '|')
    }
    finally { Remove-Item -LiteralPath $flatScratch -Recurse -Force -ErrorAction SilentlyContinue }
    $asTheRunKeepsThem = New-Object System.Collections.Generic.List[object]
    foreach ($record in $records) { $asTheRunKeepsThem.Add($record) }
    $listJson = New-GuestClockSummaryJson $asTheRunKeepsThem.ToArray()
    $listLine = Format-GuestClockSummary $asTheRunKeepsThem.ToArray()
    Assert-SelfTestEqual 'the report reads the records as the run keeps them: a list, given as an array, never @() of it' @('True', '3', 'True') @(($runCode.Contains('New-GuestClockSummaryJson $guestClockRecords.ToArray()') -and $runCode.Contains('Format-GuestClockSummary $guestClockRecords.ToArray()') -and -not $runCode.Contains('@($guestClockRecords)')), $listJson.calls, $listLine.StartsWith('clock      MOVED in 1 of 3'))
    Assert-SelfTestEqual 'summary.json carries the record, its moves an array at every length' $true ($runCode.Contains("`$summary['guestClock'] = New-GuestClockSummaryJson") -and ((New-GuestClockSummaryJson $records | ConvertTo-Json -Depth 5) -match '"moved":\s*\[') -and ((New-GuestClockSummaryJson @() | ConvertTo-Json -Depth 5) -match '"moved":\s*\[\s*\]'))

    Write-Host '== the constants, against the files they copy =='
    $filters = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveRunFilters.cs')
    Assert-SelfTestEqual 'LiveRunFilters.Guest leaves out exactly DelegateStore and CachedExchange' $true $filters.Contains('ExchangeOnlyCapabilities { get; } = new[] { DelegateStore, CachedExchange }')
    Assert-SelfTestEqual 'LiveRunFilters.GuestUnindexed adds SearchIndex' $true $filters.Contains('GuestUnindexed { get; } = Guest + "&Requires!=" + SearchIndex')
    Assert-SelfTestEqual 'Reset-HubPopulation.ps1 reads the settings where this stages them' $true ([System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Reset-HubPopulation.ps1'))).Contains("`$SettingsPath = '$GuestSettingsPath'")
    $taskText = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Register-InteractiveTask.ps1'))
    $taskParts = @{}
    foreach ($fn in [System.Management.Automation.Language.Parser]::ParseInput($taskText, [ref] $null, [ref] $null).FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { $taskParts[$fn.Name] = $fn.Extent.Text }
    foreach ($name in 'Write-InteractiveTaskJob', 'Enter-TaskTurn', 'Read-TaskExit') { . ([scriptblock]::Create([string]$taskParts[$name])) }
    $taskScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-task-selftest-' + [guid]::NewGuid().ToString('N'))
    $tookTurn = New-Object System.Threading.ManualResetEventSlim
    $letTurnGo = New-Object System.Threading.ManualResetEventSlim
    $caller = [PowerShell]::Create()
    try {
        New-Item -ItemType Directory -Path $taskScratch | Out-Null
        $job = Write-InteractiveTaskJob -JobDir $taskScratch -RunLevel 'Highest' -Script 'exit 7'
        # ps51-native-stderr-ok: a script of this repository, not a program
        & $job.Cmd | Out-Null
        Assert-SelfTestEqual 'a job''s exit code is there whole or not at all: written beside its place, and moved there' '7||True' "$(Read-TaskExit $job.Exit)|$(@(Get-ChildItem -LiteralPath $taskScratch -Filter '*.new').Name)|$((Get-Content -LiteralPath $job.Cmd -Raw).Contains("Move-Item -LiteralPath '$($job.Exit).new' -Destination '$($job.Exit)'"))"
        foreach ($text in '', 'x') {
            [System.IO.File]::WriteAllText($job.Exit, $text)
            Assert-SelfTestThrows "an exit code that reads '$text' is no answer" { Read-TaskExit $job.Exit } 'holds no exit code'
        }
        # Another call in the middle of its work, in a thread of its own.
        $taskName = Split-Path -Leaf $taskScratch
        [void]$caller.AddScript("param(`$took, `$letGo); $($taskParts['Enter-TaskTurn'])`n`$turn = Enter-TaskTurn '$taskName' 30; `$took.Set(); [void]`$letGo.Wait(60000); `$turn.ReleaseMutex(); `$turn.Dispose()").AddArgument($tookTurn).AddArgument($letTurnGo)
        $running = $caller.BeginInvoke()
        $callerHadIt = $tookTurn.Wait(30000)
        $whileItWorks = Enter-TaskTurn $taskName 0
        $letTurnGo.Set()
        $callerEnded = $running.AsyncWaitHandle.WaitOne(30000)
        $afterIt = Enter-TaskTurn $taskName 30
        Assert-SelfTestEqual 'a second call finds no turn while the first has the task, and has it once the first is done' 'True True True True' "$callerHadIt $($null -eq $whileItWorks) $callerEnded $($null -ne $afterIt)"
        if ($null -ne $afterIt) { $afterIt.ReleaseMutex(); $afterIt.Dispose() }
    }
    finally {
        $letTurnGo.Set()
        $caller.Dispose()
        Remove-Item -LiteralPath $taskScratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    Assert-SelfTestEqual 'Register-InteractiveTask.ps1 has the task from its look at it to the end of its wait' 'in order' (& $inOrder $taskText @('$turn = Enter-TaskTurn $TaskName 30', '$existing = Get-ScheduledTask -TaskName $TaskName', 'Register-ScheduledTask -TaskName $TaskName', 'Start-ScheduledTask -TaskName $TaskName', 'while ($waited.Elapsed.TotalSeconds -lt $TimeoutSeconds)', 'finally { $turn.ReleaseMutex()', '$code = Read-TaskExit $exitPath'))
    Assert-SelfTestTrue 'Register-InteractiveTask.ps1 says that a task reached its limit in the words this looks for' ([System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Register-InteractiveTask.ps1')).Contains('No exit.txt after $TimeoutSeconds s') -and $runCode.Contains("`$pastLimit = (`$o -match 'No exit\.txt after \d+ s')"))
    $stager = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\host\Publish-LiveTierPayload.ps1'))
    Assert-SelfTestTrue 'Publish-LiveTierPayload.ps1 checks the feed it sends: one that is used again is unpacked again before the check' ($stager.Contains('::ExtractToDirectory($nugetZip, $feedDir)') -and $stager.IndexOf('::ExtractToDirectory($nugetZip, $feedDir)') -lt $stager.IndexOf('== Feed check =='))
    Assert-SelfTestTrue 'Publish-LiveTierPayload.ps1 archives the commit it says, not its name once more, which can have moved' ([System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\host\Publish-LiveTierPayload.ps1')).Contains('archive --format=zip -o $sourceZip $resolved'))
    $sdk = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-DotnetSdk.ps1'))
    Assert-SelfTestEqual 'Install-DotnetSdk.ps1 builds the source this stages' $true $sdk.Contains("'$GuestRoot\src'")
    Assert-SelfTestEqual 'and takes the installer and the version prefix this names it' $true ($sdk.Contains('[string]   $InstallerPath ') -and $sdk.Contains('[string]   $ExpectedSdkVersionPrefix '))
    Assert-SelfTestEqual 'both calls name them' 2 ([regex]::Matches($runner, [regex]::Escape("& .\Install-DotnetSdk.ps1 `$sdkNamed -")).Count)
    $testbed = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\testbed.json')) | ConvertFrom-Json
    foreach ($name in @($Guests.Keys | Where-Object { -not $Guests[$_].Exchange })) {
        Assert-SelfTestEqual "$name rests on the frozen checkpoint testbed.json records" ([string]$testbed.frozenClocks.$name.checkpoint) $Guests[$name].Checkpoint
    }
    Assert-SelfTestEqual 'the Exchange VM is the one testbed.json exchangeVm names' @('OutlookAI-Exchange', 'OAI-EXCHANGE') @([string]$testbed.exchangeVm.vmName, [string]$testbed.exchangeVm.computerName)
    Assert-SelfTestEqual 'and rests on the newest checkpoint testbed.json records for it' ([string]@($testbed.exchangeVm.checkpoints)[-1]) $Guests['OutlookAI-Exchange'].Checkpoint
    Assert-SelfTestEqual 'LiveRunFilters.ExchangeTestAccount leaves out exactly what the Exchange VM lacks, and the session of its own' $true $filters.Contains('new[] { LocalSignatures, DelegateStore, GeneratedPopulation, IdentityAccount, ProbePopulation, PstStore, SharedMailbox }')
    Assert-SelfTestEqual 'and the filter here is that list, in that order' ('Category=Live' + ((@('LocalSignatures', 'DelegateStore', 'GeneratedPopulation', 'IdentityAccount', 'ProbePopulation', 'PstStore', 'SharedMailbox') | ForEach-Object { '&Requires!=' + $_ }) -join '')) $FilterExchange
    $marker = Get-TypeSource (Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveRunMarker.cs')
    Assert-SelfTestEqual 'the run reads the marker from the variable this sets' $true ($marker.Contains('"OUTLOOKAI_LIVE_RUN_MARKER"') -and $marker.Contains('"OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS"') -and $runner.Contains("`$env:OUTLOOKAI_LIVE_RUN_MARKER = '"))
    foreach ($name in $Guests.Keys) {
        $section = $testbed.liveTestSettings.$name
        $indexed = @(@($section.indexedStoreDisplayNames) | Where-Object { $_ }).Count -gt 0
        Assert-SelfTestEqual "$name is indexed exactly when testbed.json indexes its stores" $Guests[$name].Indexed $indexed
    }

    Write-Host '== Office''s licence on the Exchange VM: read before the suite, in the summary, and past the grace only the tests that write nothing =='
    $readAt = [DateTime]::SpecifyKind([DateTime]::new(2026, 12, 15, 12, 37, 0), [DateTimeKind]::Utc)
    $family = 'Office24ProPlus2024VL_KMS_Client_AE'
    $graceOut = "GUEST-CLOCK-BEFORE 2026-12-15T12:36:58.0000000Z UTC`r`nOFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=43200 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1`r`nGUEST-CLOCK-AFTER 2026-12-15T12:37:01.0000000Z UTC`r`n"
    $grace = Read-OfficeLicence $graceOut $readAt
    Assert-SelfTestEqual 'a grace with minutes left is a grace, to the minute it ends, with the re-arms left' @('grace', '2', '0x4004F00C', '43200', '2027-01-14T12:37:00.0000000Z', '1', $family, '') @($grace.State, $grace.Status, $grace.Reason, $grace.GraceMinutes, $grace.GraceEndsUtc.ToString('o'), $grace.ReArms, $grace.Family, $grace.Why)
    Assert-SelfTestEqual 'its summary line gives the days left, the day it ends and the re-arms left' "licence    in Office's grace: 30.0 day(s) left, to about 2027-01-14 12:37 UTC; 1 re-arm(s) left (LicenseStatus 2, reason 0x4004F00C)" (Format-OfficeLicenceLine $grace $false)
    $kept = Get-OfficeLicenceFilter $FilterExchange $grace
    Assert-SelfTestEqual 'and in the grace the filter stays as it is' @($FilterExchange, 'False') @($kept.Filter, $kept.Narrowed)
    $graceJson = New-OfficeLicenceJson $grace $false
    Assert-SelfTestEqual 'summary.json records the state, the days, the end, the re-arms, and that it did not narrow the run' @('grace', '30', '2027-01-14T12:37:00.0000000Z', '1', 'False') @($graceJson['state'], $graceJson['graceDays'], $graceJson['graceEndsUtc'], $graceJson['reArmsLeft'], $graceJson['narrowedTheRun'])
    $low = Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=3680 appReArms=2 skuReArms=2 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt
    Assert-SelfTestEqual 'the days are written the same in every culture' "licence    in Office's grace: 2.6 day(s) left, to about 2026-12-18 01:57 UTC; 2 re-arm(s) left (LicenseStatus 2, reason 0x4004F00C)" (Format-OfficeLicenceLine $low $false)
    $expiredOut = "OFFICE-LICENCE-ROW status=5 reason=0xC004F056 graceMinutes=0 appReArms=3 skuReArms=3 family=$family`r`nOFFICE-LICENCE-ROWS 1`r`n"
    $expired = Read-OfficeLicence $expiredOut $readAt
    Assert-SelfTestEqual 'notifications are past the grace' @('expired', '5', '0xC004F056', '0', '3') @($expired.State, $expired.Status, $expired.Reason, $expired.GraceMinutes, $expired.ReArms)
    $past = Get-OfficeLicenceFilter $FilterExchange $expired
    Assert-SelfTestEqual 'past it the Exchange VM''s filter keeps to the tests that write nothing' @("$FilterExchange&Writes=Nothing", 'True') @($past.Filter, $past.Narrowed)
    Assert-SelfTestEqual 'which is LiveRunFilters.ExchangeTestAccountWritesNothing, as LiveRunFilters.cs makes it' $true $filters.Contains('ExchangeTestAccountWritesNothing { get; } = ExchangeTestAccount + "&" + WritesTrait + "=" + WritesNothing')
    Assert-SelfTestEqual 'and the clause is the trait and value LiveRunFilters.cs names' $true ($filters.Contains('WritesTrait = "Writes"') -and $filters.Contains('WritesNothing = "Nothing"') -and $WritesNothingClause -ceq 'Writes=Nothing')
    $again = Get-OfficeLicenceFilter $past.Filter $expired
    Assert-SelfTestEqual 'a filter that already keeps to them is left as it is, and the licence did not narrow it' @("$FilterExchange&Writes=Nothing", 'False', 'True') @($again.Filter, $again.Narrowed, $again.Already)
    Assert-SelfTestEqual 'a named filter is kept to them too' 'Category=Live&Requires=Transport&Writes=Nothing' (Get-OfficeLicenceFilter 'Category=Live&Requires=Transport' $expired).Filter
    Assert-SelfTestEqual 'a filter with an OR goes in brackets first, as & binds before |' '(Category=Live&FullyQualifiedName~A|FullyQualifiedName~B)&Writes=Nothing' (Get-OfficeLicenceFilter 'Category=Live&FullyQualifiedName~A|FullyQualifiedName~B' $expired).Filter
    Assert-SelfTestEqual 'a Writes=Nothing beside an OR keeps nothing, so the whole goes in brackets and is kept to them' @('(Category=Live&(Writes=Nothing|FullyQualifiedName~A))&Writes=Nothing', 'True') @((Get-OfficeLicenceFilter 'Category=Live&(Writes=Nothing|FullyQualifiedName~A)' $expired).Filter, (Get-OfficeLicenceFilter 'Category=Live&(Writes=Nothing|FullyQualifiedName~A)' $expired).Narrowed)
    Assert-SelfTestEqual 'and one inside brackets with no OR counts as kept' @('False', 'True') @((Get-OfficeLicenceFilter 'Category=Live&(FullyQualifiedName~A&Writes=Nothing)' $expired).Narrowed, (Get-OfficeLicenceFilter 'Category=Live&(FullyQualifiedName~A&Writes=Nothing)' $expired).Already)
    Assert-SelfTestEqual 'Writes!=Nothing is not the clause' $true (Get-OfficeLicenceFilter 'Category=Live&Writes!=Nothing' $expired).Narrowed
    Assert-SelfTestEqual 'the summary line says it is past the grace, that the run kept to them, and what is next' "licence    PAST OFFICE'S GRACE (LicenseStatus 5, reason 0xC004F056, 0 minute(s) left): Outlook creates no item there, so this run kept to the tests that write nothing; 3 re-arm(s) left - re-arm it (Docs/live-tier-on-the-vm.md section 4.4a)" (Format-OfficeLicenceLine $expired $true)
    Assert-SelfTestEqual 'or that its filter already did' $true (Format-OfficeLicenceLine $expired $false).Contains('and this run''s filter already kept to the tests that write nothing')
    $none = Read-OfficeLicence "OFFICE-LICENCE-ROW status=5 reason=0xC004F056 graceMinutes=0 appReArms=0 skuReArms=0 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt
    Assert-SelfTestEqual 'and with no re-arm left, where it says what comes next' "licence    PAST OFFICE'S GRACE (LicenseStatus 5, reason 0xC004F056, 0 minute(s) left): Outlook creates no item there, so this run kept to the tests that write nothing; no re-arm left: Docs/live-tier-on-the-vm.md section 4.4a says what comes next" (Format-OfficeLicenceLine $none $true)
    Assert-SelfTestEqual 'summary.json says the licence narrowed the run' @('expired', '0', 'True') @((New-OfficeLicenceJson $expired $true)['state'], (New-OfficeLicenceJson $expired $true)['graceMinutes'], (New-OfficeLicenceJson $expired $true)['narrowedTheRun'])
    Assert-SelfTestEqual 'a grace at no minutes is past it' 'expired' (Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).State
    Assert-SelfTestEqual 'unlicensed is past it' 'expired' (Read-OfficeLicence "OFFICE-LICENCE-ROW status=0 reason=0xC004F014 graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).State
    $activated = Read-OfficeLicence "OFFICE-LICENCE-ROW status=1 reason=0x00000000 graceMinutes=259200 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt
    Assert-SelfTestEqual 'activated is activated, whatever its renewal countdown says' @('licensed', $null) @($activated.State, $activated.GraceEndsUtc)
    Assert-SelfTestEqual 'and leaves the filter' $false (Get-OfficeLicenceFilter $FilterExchange $activated).Narrowed
    Assert-SelfTestEqual 'its summary line says so' 'licence    Office is activated (LicenseStatus 1, reason 0x00000000)' (Format-OfficeLicenceLine $activated $false)
    $noRow = Read-OfficeLicence "OFFICE-LICENCE-ROWS 0`r`n" $readAt
    Assert-SelfTestEqual 'no row is NOT READ - neither past the grace nor fine' @('unread', 'the guest''s query returned no licence row') @($noRow.State, $noRow.Why)
    Assert-SelfTestEqual 'and leaves the filter as it is' @($FilterExchange, 'False') @((Get-OfficeLicenceFilter $FilterExchange $noRow).Filter, (Get-OfficeLicenceFilter $FilterExchange $noRow).Narrowed)
    Assert-SelfTestEqual 'the query''s error goes with it' @('unread', 'the guest''s query returned no licence row (Invalid class)') @((Read-OfficeLicence "OFFICE-LICENCE-ERROR Invalid class `r`nOFFICE-LICENCE-ROWS 0" $readAt).State, (Read-OfficeLicence "OFFICE-LICENCE-ERROR Invalid class `r`nOFFICE-LICENCE-ROWS 0" $readAt).Why)
    Assert-SelfTestEqual 'an output with no reading at all is NOT READ too' @('unread', 'the guest''s output holds no licence reading') @((Read-OfficeLicence 'GUEST-CALL-THREW: The pipe has been ended.' $readAt).State, (Read-OfficeLicence 'GUEST-CALL-THREW: The pipe has been ended.' $readAt).Why)
    Assert-SelfTestEqual 'a status this run does not know is NOT READ' @('unread', 'LicenseStatus 7 is none this run knows') @((Read-OfficeLicence "OFFICE-LICENCE-ROW status=7 reason=0x00000000 graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).State, (Read-OfficeLicence "OFFICE-LICENCE-ROW status=7 reason=0x00000000 graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).Why)
    Assert-SelfTestEqual 'a count the rows do not match is NOT READ' 'unread' (Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=600 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 2" $readAt).State
    Assert-SelfTestEqual 'its summary line says so, and that the filter was kept' "licence    NOT READ: the guest's query returned no licence row - the run kept its filter (guest\office-licence.log)" (Format-OfficeLicenceLine $noRow $false)
    $two = Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=600 appReArms=1 skuReArms=1 family=A`r`nOFFICE-LICENCE-ROW status=5 reason=0xC004F056 graceMinutes=0 appReArms=1 skuReArms=1 family=B`r`nOFFICE-LICENCE-ROWS 2" $readAt
    Assert-SelfTestEqual 'with two rows the worst decides' @('expired', 'B') @($two.State, $two.Family)
    $twoGraces = Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=900 appReArms=2 skuReArms=1 family=A`r`nOFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=600 appReArms=1 skuReArms=1 family=B`r`nOFFICE-LICENCE-ROWS 2" $readAt
    Assert-SelfTestEqual 'and of two graces the shorter, its re-arms the fewer of its two counts' @('grace', '600', 'B', '1') @($twoGraces.State, $twoGraces.GraceMinutes, $twoGraces.Family, $twoGraces.ReArms)
    Assert-SelfTestEqual 'a run that never read it says so' "licence    not read: the run stopped before it read Office's licence" (Format-OfficeLicenceLine $null $false)
    Assert-SelfTestEqual 'and so does summary.json' @('not read', 'False') @((New-OfficeLicenceJson $null $false)['state'], (New-OfficeLicenceJson $null $false)['narrowedTheRun'])
    $licenceScript = Get-OfficeLicenceScript $OfficeApplicationId
    $media = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\MEDIA.md'))
    Assert-SelfTestEqual 'the guest asks MEDIA.md''s query, filtered in the query by Office''s application id and a product key' $true ($licenceScript.Contains("SoftwareLicensingProduct -Filter `"ApplicationID = '$OfficeApplicationId' AND PartialProductKey IS NOT NULL`"") -and $media.Contains("ApplicationID = '$OfficeApplicationId'") -and $media.Contains('PartialProductKey IS NOT NULL'))
    Assert-SelfTestEqual 'and asks again while it finds no row, as the licensing service may still be starting' $true ($licenceScript.Contains('if ($rows.Count -gt 0) { break }') -and $licenceScript.Contains('Start-Sleep -Seconds 10'))
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($licenceScript, [ref] $null, [ref] $parseErrors)
    Assert-SelfTestEqual 'the guest''s half parses' 0 @($parseErrors).Count
    $rowLine = [regex]::Match($licenceScript, "'OFFICE-LICENCE-ROW [^']*'").Value
    Assert-SelfTestEqual 'and writes its row in the form this reads' "'OFFICE-LICENCE-ROW status={0} reason=0x{1:X8} graceMinutes={2} appReArms={3} skuReArms={4} family={5}'" $rowLine
    $formatted = 'OFFICE-LICENCE-ROW status={0} reason=0x{1:X8} graceMinutes={2} appReArms={3} skuReArms={4} family={5}' -f 2, [uint32]1074065420, 43200, 1, 1, $family
    Assert-SelfTestEqual 'which reads back as written' @('grace', '0x4004F00C', '43200') @((Read-OfficeLicence "$formatted`r`nOFFICE-LICENCE-ROWS 1" $readAt).State, (Read-OfficeLicence "$formatted`r`nOFFICE-LICENCE-ROWS 1" $readAt).Reason, (Read-OfficeLicence "$formatted`r`nOFFICE-LICENCE-ROWS 1" $readAt).GraceMinutes)
    $preflightAt = $runCode.IndexOf("-Mode Preflight -RepoRoot `$CredentialRepoRoot @preflightAccount *> (Join-Path `$runDir 'preflight.log')")
    $licenceAt = $runCode.IndexOf("`$o = Invoke-Guest 'office-licence' (Get-OfficeLicenceScript `$OfficeApplicationId) 300 -Session0")
    $planAt = $runCode.IndexOf("`$prepared = @(Get-ExchangeStartPlan (-not `$exchangeCarry) `$makeProfile ([bool]`$UpdateWindows))")
    Assert-SelfTestEqual 'the Exchange VM''s run reads it after the preflight and before the suite''s script is made' $true ($preflightAt -gt 0 -and $licenceAt -gt $preflightAt -and $planAt -gt $licenceAt -and $runCode.IndexOf("`$liveScript = @`"") -gt $planAt)
    Assert-SelfTestEqual 'a narrowing reaches the suite''s filter, the verdict and summary.json' $true $runCode.Contains("if (`$licenceFilter.Narrowed) { `$runFilter = `$licenceFilter.Filter; `$narrowed = `$true; `$licenceNarrowed = `$true }")
    Assert-SelfTestEqual 'and the summary''s first line, and its licence line on every Exchange VM run' $true ($runCode.Contains("if (`$licenceNarrowed) { `$head += `" - NARROWED BY OFFICE'S LICENCE") -and $runCode.Contains("if (`$facts.Exchange) { `$lines.Add((Format-OfficeLicenceLine `$officeLicence `$licenceNarrowed)) }") -and $runCode.Contains("if (`$facts.Exchange) { `$summary['officeLicence'] = New-OfficeLicenceJson `$officeLicence `$licenceNarrowed }"))
    Assert-SelfTestEqual 'a licence-narrowed run is not held to the sweep a whole run must prove' 'PASS' (Get-LiveVerdict '' '' ([pscustomobject]@{ Counts = @{ total = 3; passed = 3; failed = 0; skipped = 0; other = 0 }; Failed = @(); Skipped = @() }) ([pscustomobject]@{ ProvedNothing = @(); SweepRan = $false; ArtifactsLeft = $null; Tripwire = $null }) 0 0 $true).Verdict

    return (Complete-SelfTest)
}
