# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

<#
.SYNOPSIS
    Plans, probes, builds and counts the corpus the command line names, on a test guest.

.DESCRIPTION
    Run it on the guest, in session 1: everything but the plan drives Outlook over COM, which does
    not work in session 0.

        .\Register-InteractiveTask.ps1 -TimeoutSeconds 28800 -Script "& .\Build-Corpus.ps1 ... -Execute"

    Testbed/README.md section 1, step 8, has the whole command for each guest.

    In order: the expectation sheet (corpus-plan), three preconditions, the placement and date
    probes, the build, and a census of what landed. Written for Windows PowerShell 5.1: no ternary,
    no '??'.

    THREE PRECONDITIONS are checked before anything drives Outlook. None repairs itself, and this
    script repairs none: it refuses, says which one failed and prints the commands that repair it.
    Changing the default profile would change the machine for the next step, because the live tests
    need the tier profile as the default; and Outlook has to be warm, not merely started.

      1. The default Outlook profile has no mail account. The corpus tool logs on with the default
         profile, not with whatever Outlook is running, and no option points it elsewhere. Its own
         store guard refuses a profile with an account, without an override, because a build
         creates unsent items in bulk, and on a profile that can send those could go out.
      2. Outlook is running, and warm. With nothing running the tool's COM activation starts a cold
         Outlook on its own STA thread, which can take longer than the tool waits for an answer, and
         the run ends in a TimeoutException.
      3. ImportPRF is not set in Outlook's Setup key. The profile scripts build profiles by pointing
         it at a .prf with OverwriteProfile=Yes, and a profile imported again is rebuilt from that
         file: a store attached or filled since is no longer part of it. Outlook removes the value
         itself when it imports, so this seldom refuses. A value that cannot be read refuses too,
         and -SkipPreflight does not skip this one, because nothing later checks it.

    The preflight reads the registry and the process list, and makes no COM call: a check that could
    hang, or start Outlook itself, would be the fault it looks for. It counts the mail accounts
    under the profile's account-manager key (9375CFF0413111d3B88A00104B2A6676), where Outlook lists
    every MAPI service of a profile it has opened, its data files and address book included.
    Test-IsMailAccountEntry leaves those out and counts everything else, so an unknown entry
    refuses. The tool's own count, over COM, decides; it prints it as "profile accounts: N".

    THE CORPUS HAS NO DEFAULT. Its id, seed, anchor and count decide every item of it, so each guest
    has its own four in Testbed/testbed.json (corpusIdConvention.assigned), and this script refuses
    when one of them, the store or the manifest is not given. Tools/Checks/check-testbed-references.ps1
    fails when the README's command lines differ from testbed.json. A corpus with other values gets
    another id.

    ONE CORPUS ID PER GUEST, AND A MANIFEST NAMED AFTER IT, corpus-<corpusId>.jsonl: change
    -CorpusId and -Manifest together. Testbed/host/Copy-FromGuest.ps1 copies the manifests of all
    guests into one folder, so of two guests with the same id the second would replace the first's
    manifest, and without its manifest a corpus cannot be torn down. Testbed/README.md section 3 has
    the names.

    WHAT TO CHECK IN THE OUTPUT. The run stops when one of these is wrong:
      * the store line and the profile line both say accepted, with "profile accounts: 0"
      * the placement probe named a verified rung
      * the date probe named a verified rung
    Placement is settled before dates, because a date probed on an item filed in the wrong folder
    cannot tell "the date does not select it" from "it is not there".

    TIME. 20,000 items take about 13 minutes with DraftsThenMoveWithSentFlag, which writes every
    item twice, besides the probes and the census. The build creates the ordinals the manifest
    lacks, so an interrupted run is finished by running it again, and running a finished one again
    creates nothing.

    AFTERWARDS:
      1. Copy the manifest off the guest (Testbed/host/Copy-FromGuest.ps1, on the host). It is the
         only thing that can tear the corpus down: teardown deletes by EntryID allowlist and subject
         tag, and the mailbox-safety rules allow no other way.
      2. The Outbox has to be empty. As many items in it as the plan has unread ones mean that
         MSGFLAG_SUBMIT was not cleared on them (ComCorpusMailbox.ApplyMessageFlags).

    STAGE BESIDE IT ScriptHelpers.ps1 and OutlookMapiInterop.ps1, which it loads (Testbed/README.md
    section 1, step 4a). The second has the guest guard, Assert-TestbedGuest, which runs before
    anything touches the machine; only -SelfTest runs ahead of it.

    -SelfTest runs every preflight decision and the refusal text on made-up facts. It reads no
    registry, lists no processes, runs no tool and needs no Outlook.

.PARAMETER Store
    Display name of the store to build in: 'Corpus A' on the indexed guest, 'Outlook Data File' on
    the unindexed one.

.PARAMETER CorpusId
    The corpus's id, which stands in every item's subject and in the manifest's name.

.PARAMETER Seed
    The number every random choice of the generator starts from.

.PARAMETER Anchor
    The day the items' dates count back from, as yyyy-MM-dd.

.PARAMETER Count
    How many items.

.PARAMETER Manifest
    Where the list of the items made goes: C:\OutlookAI-Q5\corpus-<CorpusId>.jsonl.

.PARAMETER WarmupSeconds
    How long OUTLOOK.EXE must have been up before this script points the tool at it. 180 s works;
    75 s was not always enough.

.PARAMETER SkipPreflight
    Run without checking preconditions 1 and 2, for a machine they read wrongly; say so in the run's
    record. The tool's own store guard, which protects the mailbox, still refuses a profile that can
    send, and precondition 3 is still checked.

.PARAMETER SelfTest
    Run the preflight decision tests and exit. Touches nothing.

.PARAMETER Execute
    Probe and build. Without it: the plan and a dry-run build, and no probe, because both create
    items.

.PARAMETER ExpectedUser
    The account the guest guard accepts. The default is the guard; see OutlookMapiInterop.ps1.

.EXAMPLE
    .\Build-Corpus.ps1 -Store 'Outlook Data File' -CorpusId vm-unindexed -Seed 7777 -Anchor 2026-09-16 -Count 20000 -Manifest C:\OutlookAI-Q5\corpus-vm-unindexed.jsonl -Execute
#>
[CmdletBinding()]
param(
    [string] $ToolsExe = 'C:\OutlookAI-Q5\tools\OutlookAI.RemediationTools.exe',

    # --- Which corpus, and where: no default (check-testbed-references.ps1, check 3). ------------
    [string] $Store,
    [string] $CorpusId,
    [long]   $Seed,
    [string] $Anchor,
    [int]    $Count,
    [string] $Manifest,
    # ----------------------------------------------------------------------------------------

    [string] $LogPath = 'C:\OutlookAI-Q5\corpus-build.log',
    [int]    $ProgressEvery = 250,
    [int]    $WarmupSeconds = 180,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch] $SkipProbe,
    [switch] $SkipPreflight,
    [switch] $SelfTest,
    [switch] $Execute
)

$ErrorActionPreference = 'Stop'

# The account-manager key inside a profile, an Outlook GUID that is the same in every Outlook version this
# product supports (OutlookProfileRegistry.AccountsSubKeyName).
$script:AccountsSubKeyName = '9375CFF0413111d3B88A00104B2A6676'

# =============================================================================================
# Preflight decisions only. No registry, no processes, no tool, no Outlook, no output.
# =============================================================================================

<#
    Precondition 3: returns the refusal text, or $null. A function of its own because -SkipPreflight
    does not skip it, so the script calls it on that path too.

    Outlook acts on ImportPRF at a start where First-Run is absent, and a profile it imports again
    is rebuilt from the file, without the stores attached since - the corpus is one.

    An unreadable value refuses, unlike for the other two preconditions: those predict whether the
    build succeeds, which the tool's own guards decide, while nothing later looks at ImportPRF.

    First-Run changes the wording, not the verdict: with it present Outlook ignores ImportPRF until
    something removes First-Run, and without it the next start acts on it. The remedy is the same.
#>
function Test-CorpusImportPrfGuard {
    param([psobject] $Facts)

    if ($null -eq $Facts.ImportPrfValue) {
        return "ImportPRF could not be read from $($Facts.SetupKeyPath), so nothing proves that no Outlook start is waiting to rebuild the profile this corpus goes into. Refused on, unlike an unreadable account count or uptime: nothing downstream re-checks ImportPRF."
    }

    if ($Facts.ImportPrfValue.Length -eq 0) { return $null }

    $state = "First-Run is ABSENT, so the very next Outlook start acts on it"
    if ($Facts.FirstRunPresent -eq $true) {
        $state = "First-Run is present, so Outlook ignores it for now - latent, not gone: whatever next removes First-Run arms it"
    }
    return "ImportPRF is set under $($Facts.SetupKeyPath): '$($Facts.ImportPrfValue)'. $state. The profile scripts' .prf files carry OverwriteProfile=Yes, and a re-import REBUILDS the profile - a store attached or filled since stops being part of it, and this build is about to fill one with twenty thousand items. Remove it first: .\New-TierProfile.ps1 -Verify does so once its import has run, and .\New-OutlookProfile.ps1 -ClearImportPrf -Execute removes it unconditionally."
}

<#
    All three preconditions, judged on facts gathered elsewhere. Returns Ok, Problems (every reason
    to refuse, so one run names them all) and Notes (what is worth saying and no reason to refuse).

    For preconditions 1 and 2 a problem is a fact that proves the build will fail. A fact that could
    not be read is a note: the tool's own guards protect the mailbox, and a registry read that fails
    must not stop a good build. Precondition 3 is the exception (Test-CorpusImportPrfGuard).
#>
function Test-CorpusPrecondition {
    param([psobject] $Facts)

    $problems = @()
    $notes = @()

    # --- precondition 1: the default profile has no mail account -------------------------------
    if ([string]::IsNullOrWhiteSpace($Facts.DefaultProfile)) {
        $problems += "There is no DefaultProfile value under $($Facts.HivePath). The corpus tool LOGS ON with the default profile, so with nothing named there it gets whatever MAPI decides - which is not something to find out during a 20,000-item build."
    }
    elseif ($Facts.ProfileNames -notcontains $Facts.DefaultProfile) {
        $names = '<none>'
        if ($null -ne $Facts.ProfileNames -and @($Facts.ProfileNames).Count -gt 0) { $names = (@($Facts.ProfileNames) -join ', ') }
        $problems += "DefaultProfile names '$($Facts.DefaultProfile)', and no profile by that name exists. This machine has: $names. Outlook has nothing to log on to."
    }
    elseif ($null -eq $Facts.AccountEntryCount) {
        $notes += "The account count for '$($Facts.DefaultProfile)' could not be read from $($Facts.AccountsKeyPath). NOT refused on: the tool's own COM count is the one that decides, and it prints it as 'profile accounts: N' when it vets the store. Read that line before you trust this run."
    }
    elseif ($Facts.AccountEntryCount -gt 0) {
        $plural = 'accounts'
        if ($Facts.AccountEntryCount -eq 1) { $plural = 'account' }
        $named = ''
        if ($null -ne $Facts.AccountEntryNames -and @($Facts.AccountEntryNames).Count -gt 0) {
            $named = " (" + ((@($Facts.AccountEntryNames) | ForEach-Object { "'$_'" }) -join ', ') + ")"
        }
        $problems += "The default profile is '$($Facts.DefaultProfile)', and it has $($Facts.AccountEntryCount) mail $plural$named under $($Facts.AccountsKeyPath) - data files and address books listed there are not counted. The corpus tool refuses ANY profile holding a mail account, with no override: a build creates unsent items in bulk, and one that Outlook files in the Outbox goes out from a profile that can send. Make the ACCOUNT-LESS profile the default."
    }

    # --- precondition 2: Outlook is running, and warm ------------------------------------------
    if ($Facts.OutlookProcessCount -lt 1) {
        $problems += "OUTLOOK.EXE is not running. The corpus tool COM-activates Outlook.Application, so with nothing running it starts a COLD Outlook inside its own STA thread - which blocks past the three-minute bound and returns 'FATAL: TimeoutException: Corpus STA operation timed out'."
    }
    else {
        if ($Facts.OutlookProcessCount -gt 1) {
            $notes += "$($Facts.OutlookProcessCount) OUTLOOK.EXE processes are running. COM will hand the tool one of them and nothing here says which. Not refused on, but if this build behaves oddly, that is the first thing to look at."
        }

        if ($null -eq $Facts.OutlookUptimeSeconds) {
            $notes += 'How long OUTLOOK.EXE has been up could not be read, so its warmth is unproven. NOT refused on - the cost of being wrong is one timed-out attempt, not a damaged mailbox.'
        }
        elseif ($Facts.OutlookUptimeSeconds -lt $Facts.WarmupSeconds) {
            $remaining = [int][math]::Ceiling($Facts.WarmupSeconds - $Facts.OutlookUptimeSeconds)
            $problems += "OUTLOOK.EXE has only been up $([int]$Facts.OutlookUptimeSeconds)s; this run wants $($Facts.WarmupSeconds)s. Wait about ${remaining}s more and run this again. 180s was used successfully and 75s was NOT always enough, which is why the bar is where it is; -WarmupSeconds moves it if you have a measurement that says otherwise."
        }

        if ($false -eq $Facts.OutlookResponding) {
            $notes += 'OUTLOOK.EXE is running but not responding to window messages. That is what a modal dialog looks like from outside - a profile prompt, for instance, which no COM call can answer. Not refused on, because a busy Outlook looks the same for a moment.'
        }

        if (-not [string]::IsNullOrWhiteSpace($Facts.OutlookCommandLine)) {
            $notes += "Running as: $($Facts.OutlookCommandLine)"
        }
    }

    # --- precondition 3: nothing is waiting to rebuild the profile -----------------------------
    $importProblem = Test-CorpusImportPrfGuard -Facts $Facts
    if ($null -ne $importProblem) { $problems += $importProblem }

    return [pscustomobject]@{
        Ok       = ($problems.Count -eq 0)
        Problems = $problems
        Notes    = $notes
    }
}

<#
    The refusal, in full, with the remedy. Apart from the judging above, so the self-test can check
    the text.
#>
function Format-CorpusPreflightRefusal {
    param([string[]] $Problems)

    $text = @"
REFUSING TO BUILD. The corpus preconditions are not met on this machine.


"@

    $index = 1
    foreach ($problem in $Problems) {
        $text += "  $index. $problem`r`n`r`n"
        $index++
    }

    $text += @"
THE KNOWN-GOOD RECIPE, in this order. Steps 1 to 4 are none of them optional; step 0 applies only
when ImportPRF is one of the reasons above.

  0. Remove ImportPRF. Once the import it belongs to has run - Outlook started once since the
     profile script's -Execute - that script's own -Verify removes it:
         .\New-TierProfile.ps1 -Verify
     and this removes it unconditionally, whichever script wrote it:
         .\New-OutlookProfile.ps1 -ClearImportPrf -Execute

  1. Make the account-less profile the default:
         .\Set-DefaultOutlookProfile.ps1 -Name <the account-less profile> -Execute
     It refuses a profile that does not exist, and it refuses while Outlook is running - which is
     why it comes before the restart rather than after it.

  2. RESTART THE GUEST. That is the proven way to get a clean Outlook on the new default profile.
     NEVER taskkill OUTLOOK.EXE: mailbox-safety rule 7 forbids it outright, and a forced kill can
     leave the profile mid-write.

  3. Start Outlook and let it SETTLE. 180 seconds was used successfully; 75 seconds was not always
     enough. The tool COM-activates Outlook.Application, so a cold one starts inside its STA
     thread and blocks past the three-minute bound.

  4. Run this script again. It re-checks all three preconditions, and the tool then confirms the
     account count over COM and prints it as "profile accounts: 0" when it vets the store. That
     printed line is the authoritative one; this preflight is only the cheap early version of it.

Nothing in Outlook, the store, the manifest or the registry has been created, written or deleted -
only this run's own log, which every run starts afresh. -SkipPreflight skips preconditions 1 and 2
and NOT the ImportPRF check, so it weakens no safety guard: the tool's own store guard still
refuses a profile that can send, and the ImportPRF check still refuses a corpus that a re-import
could detach.
"@

    return $text
}

# =============================================================================================
# The self-test. No registry, no processes, no tool, no Outlook.
# =============================================================================================

function New-PreflightFact {
    param(
        [string] $HivePath = 'HKCU:\Software\Microsoft\Office\16.0\Outlook',
        [string] $DefaultProfile = 'CorpusProfile',
        [string[]] $ProfileNames = @('Outlook', 'CorpusProfile', 'TierProfile'),
        $AccountEntryCount = 0,
        [string[]] $AccountEntryNames = @(),
        [string] $AccountsKeyPath = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles\CorpusProfile\9375CFF0413111d3B88A00104B2A6676',
        [int] $OutlookProcessCount = 1,
        $OutlookUptimeSeconds = 900,
        $OutlookResponding = $true,
        [string] $OutlookCommandLine = '',
        [int] $WarmupSeconds = 180,
        # '' = absent, $null = could not be read. Untyped, because a [string] parameter turns $null into ''.
        $ImportPrfValue = '',
        $FirstRunPresent = $true,
        [string] $SetupKeyPath = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Setup'
    )

    return [pscustomobject]@{
        HivePath             = $HivePath
        DefaultProfile       = $DefaultProfile
        ProfileNames         = $ProfileNames
        AccountEntryCount    = $AccountEntryCount
        AccountEntryNames    = $AccountEntryNames
        AccountsKeyPath      = $AccountsKeyPath
        OutlookProcessCount  = $OutlookProcessCount
        OutlookUptimeSeconds = $OutlookUptimeSeconds
        OutlookResponding    = $OutlookResponding
        OutlookCommandLine   = $OutlookCommandLine
        WarmupSeconds        = $WarmupSeconds
        ImportPrfValue       = $ImportPrfValue
        FirstRunPresent      = $FirstRunPresent
        SetupKeyPath         = $SetupKeyPath
    }
}

function Invoke-SelfTest {
    Start-SelfTest

    Write-Host 'Build-Corpus preflight self-test. No registry, no processes, no tool, no Outlook.'
    Write-Host ''
    Write-Host '== both preconditions met =='

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact)
    Assert-SelfTestEqual 'a good machine passes' $true $verdict.Ok
    Assert-SelfTestEqual 'with nothing to report' 0 $verdict.Problems.Count
    Assert-SelfTestEqual 'and nothing to note' 0 $verdict.Notes.Count

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookUptimeSeconds 180)
    Assert-SelfTestEqual 'uptime exactly at the bar is warm enough' $true $verdict.Ok

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -DefaultProfile 'corpusprofile')
    Assert-SelfTestEqual 'a default differing only in case is not a refusal' $true $verdict.Ok

    Write-Host ''
    Write-Host '== precondition 1: the default profile =='

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -DefaultProfile '')
    Assert-SelfTestEqual 'no DefaultProfile value REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'and says the tool logs on with it' $true ($verdict.Problems[0] -like '*LOGS ON with the default profile*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -DefaultProfile 'Vanished')
    Assert-SelfTestEqual 'a default naming no profile REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'and lists the profiles that do exist' $true ($verdict.Problems[0] -like '*Outlook, CorpusProfile, TierProfile*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -ProfileNames @())
    Assert-SelfTestEqual 'a machine with no profiles at all REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'and says so rather than listing nothing' $true ($verdict.Problems[0] -like '*This machine has: <none>*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -ProfileNames $null)
    Assert-SelfTestEqual 'an unreadable Profiles key is that same refusal, not a crash' $false $verdict.Ok

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -AccountEntryCount 1)
    Assert-SelfTestEqual 'one account on the default profile REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'and says "1 mail account", singular' $true ($verdict.Problems[0] -like '*1 mail account under*')
    Assert-SelfTestEqual 'and says why there is no override' $true ($verdict.Problems[0] -like '*goes out from a profile that can send*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -AccountEntryCount 1 -AccountEntryNames @('OutlookAI tier sink'))
    Assert-SelfTestEqual 'and names the account when it can' $true ($verdict.Problems[0].Contains("1 mail account ('OutlookAI tier sink') under"))

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -AccountEntryCount 3)
    Assert-SelfTestEqual 'three accounts pluralise' $true ($verdict.Problems[0] -like '*3 mail accounts under*')

    Write-Host ''
    Write-Host '== which account-manager entries are MAIL accounts =='

    $wrapper = '{ED475414-B0D6-11D2-8C3B-00104B2A6676}'
    Assert-SelfTestEqual "CorpusProfile's 'Outlook Data File' (MSUPST MS wrapper) is NOT an account" $false (Test-IsMailAccountEntry -Clsid $wrapper -ServiceName 'MSUPST MS')
    Assert-SelfTestEqual "CorpusProfile's 'Outlook Address Book' (CONTAB wrapper) is NOT an account" $false (Test-IsMailAccountEntry -Clsid $wrapper -ServiceName 'CONTAB')
    Assert-SelfTestEqual "the tier profile's POP3 account ({ED475411-...}) IS one" $true (Test-IsMailAccountEntry -Clsid '{ED475411-B0D6-11D2-8C3B-00104B2A6676}' -ServiceName '')
    Assert-SelfTestEqual 'an ANSI PST wrapper is not one either' $false (Test-IsMailAccountEntry -Clsid $wrapper -ServiceName 'MSPST MS')
    Assert-SelfTestEqual 'an Exchange mailbox (a wrapper around MSEMS) IS one' $true (Test-IsMailAccountEntry -Clsid $wrapper -ServiceName 'MSEMS')
    Assert-SelfTestEqual 'a wrapper around a service nobody named IS one - fail closed' $true (Test-IsMailAccountEntry -Clsid $wrapper -ServiceName 'SOMETHINGNEW')
    Assert-SelfTestEqual 'an entry with no readable clsid IS one - fail closed' $true (Test-IsMailAccountEntry -Clsid '' -ServiceName 'MSUPST MS')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -AccountEntryCount $null)
    Assert-SelfTestEqual 'an unreadable account count does NOT refuse' $true $verdict.Ok
    Assert-SelfTestEqual 'but it is noted' 1 $verdict.Notes.Count
    Assert-SelfTestEqual 'and points at the COM count instead' $true ($verdict.Notes[0] -like "*profile accounts: N*")

    Write-Host ''
    Write-Host '== precondition 2: Outlook running and warm =='

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookProcessCount 0)
    Assert-SelfTestEqual 'Outlook not running REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'and names the failure it prevents' $true ($verdict.Problems[0] -like '*Corpus STA operation timed out*')
    Assert-SelfTestEqual 'and nothing is said about warmth when it is not running' 0 $verdict.Notes.Count

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookUptimeSeconds 40)
    Assert-SelfTestEqual 'a cold Outlook REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'and says how much longer to wait' $true ($verdict.Problems[0] -like '*Wait about 140s more*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookUptimeSeconds 40 -WarmupSeconds 30)
    Assert-SelfTestEqual '-WarmupSeconds lowers the bar' $true $verdict.Ok

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookUptimeSeconds $null)
    Assert-SelfTestEqual 'an unreadable uptime does NOT refuse' $true $verdict.Ok
    Assert-SelfTestEqual 'but it is noted' $true ($verdict.Notes[0] -like '*warmth is unproven*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookProcessCount 2)
    Assert-SelfTestEqual 'two Outlooks do NOT refuse' $true $verdict.Ok
    Assert-SelfTestEqual 'but are noted' $true ($verdict.Notes[0] -like '*2 OUTLOOK.EXE processes*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookResponding $false)
    Assert-SelfTestEqual 'a non-responding Outlook does NOT refuse' $true $verdict.Ok
    Assert-SelfTestEqual 'but is noted as what a modal dialog looks like' $true ($verdict.Notes[0] -like '*modal dialog*')

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -OutlookCommandLine '"C:\OUTLOOK.EXE" /PIM CorpusProfile')
    Assert-SelfTestEqual 'the command line is reported' $true ($verdict.Notes[0] -like '*/PIM CorpusProfile*')

    Write-Host ''
    Write-Host '== precondition 3: nothing is waiting to rebuild the profile (ImportPRF) =='

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -ImportPrfValue '')
    Assert-SelfTestEqual 'ImportPRF absent passes' $true $verdict.Ok

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -ImportPrfValue 'C:\OutlookAI-Profiles\CorpusProfile.prf' -FirstRunPresent $false)
    Assert-SelfTestEqual 'ImportPRF set REFUSES' $false $verdict.Ok
    Assert-SelfTestEqual 'as exactly one reason' 1 $verdict.Problems.Count
    Assert-SelfTestEqual 'and names the value it found' $true ($verdict.Problems[0].Contains("'C:\OutlookAI-Profiles\CorpusProfile.prf'"))
    Assert-SelfTestEqual 'and says the next start acts on it when First-Run is absent' $true ($verdict.Problems[0].Contains('the very next Outlook start acts on it'))
    Assert-SelfTestEqual 'and says what a re-import does to a store' $true ($verdict.Problems[0].Contains('REBUILDS the profile'))
    Assert-SelfTestEqual 'and gives the unconditional remedy' $true ($verdict.Problems[0].Contains('-ClearImportPrf -Execute'))

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -ImportPrfValue 'C:\OutlookAI-Profiles\CorpusProfile.prf' -FirstRunPresent $true)
    Assert-SelfTestEqual 'with First-Run present it STILL refuses - latent is not gone' $false $verdict.Ok
    Assert-SelfTestEqual 'and says it is latent' $true ($verdict.Problems[0].Contains('latent, not gone'))

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -ImportPrfValue $null)
    Assert-SelfTestEqual 'an UNREADABLE ImportPRF refuses - fail-closed, unlike the other two' $false $verdict.Ok
    Assert-SelfTestEqual 'and says why this one is different' $true ($verdict.Problems[0].Contains('nothing downstream re-checks ImportPRF'))

    $guard = Test-CorpusImportPrfGuard -Facts (New-PreflightFact -ImportPrfValue 'C:\x.prf' -OutlookProcessCount 0 -AccountEntryCount 5)
    Assert-SelfTestEqual 'the guard alone - the -SkipPreflight path - refuses on its own' $true ($null -ne $guard)
    $guard = Test-CorpusImportPrfGuard -Facts (New-PreflightFact -ImportPrfValue '' -OutlookProcessCount 0 -AccountEntryCount 5)
    Assert-SelfTestEqual 'and does NOT judge preconditions 1 and 2, which -SkipPreflight skips' $null $guard

    Write-Host ''
    Write-Host '== all failing at once, and the refusal text =='

    $verdict = Test-CorpusPrecondition -Facts (New-PreflightFact -AccountEntryCount 1 -OutlookProcessCount 0)
    Assert-SelfTestEqual 'both preconditions failing gives BOTH reasons' 2 $verdict.Problems.Count

    $verdict3 = Test-CorpusPrecondition -Facts (New-PreflightFact -AccountEntryCount 1 -OutlookProcessCount 0 -ImportPrfValue 'C:\x.prf')
    Assert-SelfTestEqual 'all three failing gives THREE reasons' 3 $verdict3.Problems.Count

    $refusal = Format-CorpusPreflightRefusal -Problems $verdict.Problems
    Assert-SelfTestEqual 'the refusal opens by refusing' $true ($refusal -like 'REFUSING TO BUILD.*')
    Assert-SelfTestEqual 'it numbers the reasons' $true ($refusal -like '*  1. *' -and $refusal -like '*  2. *')
    Assert-SelfTestEqual 'it names the profile script' $true ($refusal -like '*Set-DefaultOutlookProfile.ps1 -Name*')
    Assert-SelfTestEqual 'it says restart the guest' $true ($refusal -like '*RESTART THE GUEST*')
    Assert-SelfTestEqual 'it forbids taskkill' $true ($refusal -like '*NEVER taskkill OUTLOOK.EXE*')
    Assert-SelfTestEqual 'it gives the settle time and the one that failed' $true ($refusal -like '*180 seconds was used successfully; 75 seconds was not always*')
    Assert-SelfTestEqual 'it says what was NOT written, and the one thing that was' $true ($refusal.Contains('Nothing in Outlook, the store, the manifest or the registry has been created, written or deleted') -and $refusal.Contains("only this run's own log"))
    Assert-SelfTestEqual 'it names the escape hatch' $true ($refusal -like '*-SkipPreflight*')
    Assert-SelfTestEqual 'and says the escape hatch does not skip the ImportPRF check' $true ($refusal.Contains('NOT the ImportPRF check'))
    Assert-SelfTestEqual 'it carries the ImportPRF step' $true ($refusal.Contains('-ClearImportPrf -Execute'))

    Write-Host ''
    Write-Host 'NOT COVERED HERE. These need a guest:'
    Write-Host '  * the guest guard (Assert-TestbedGuest), which runs only once this self-test has exited'
    Write-Host '  * reading the hive, DefaultProfile, the Profiles subkeys and the account subkeys'
    Write-Host '  * reading ImportPRF and First-Run/FirstRun out of the Setup key'
    Write-Host '  * reading OUTLOOK.EXE out of the process list, with its start time and command line'
    Write-Host '  * every corpus verb - plan, probe, build, census - and the tool itself'

    return (Complete-SelfTest)
}

# The helpers the scripts share, staged beside this script: the Outlook profile helpers, the self-test's
# assertions and Invoke-NativeCommand.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

$missing = @('Store', 'CorpusId', 'Seed', 'Anchor', 'Count', 'Manifest' | Where-Object { -not $PSBoundParameters.ContainsKey($_) })
if ($missing.Count -gt 0) {
    throw "REFUSING: not given: -$($missing -join ', -'). A corpus is what these values say it is, so none has a default. Testbed/README.md section 1, step 8, has the command line of each guest's corpus."
}

# =============================================================================================
# Everything below touches the machine.
# =============================================================================================

# The guard comes first: before the tools check, the log, the expectation sheet, the preflight and the dry run,
# which vets the store over COM.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser

if (-not (Test-Path -LiteralPath $ToolsExe)) {
    throw @"
Tools not found at $ToolsExe
The guest has no .NET SDK, so nothing can be built here. Publish on the host and copy in:
    pwsh -File Testbed/host/Publish-GuestPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <the guest> -Path .work\testbed-payload\Tools.zip -Destination C:\OutlookAI-Q5\Tools.zip
then on the guest: Expand-Archive C:\OutlookAI-Q5\Tools.zip -DestinationPath C:\OutlookAI-Q5\tools -Force
-VMName is mandatory: several testbed VMs coexist and nothing guesses which.
"@
}

$identity = @('--corpus-id', $CorpusId, '--seed', "$Seed", '--anchor', $Anchor, '--count', "$Count")
$target = @('--store', $Store, '--allow-store', $Store)

function Invoke-Corpus {
    param([string] $Verb, [string[]] $Arguments, [switch] $Fatal)

    $line = "$Verb $($Arguments -join ' ')"
    Write-Host ''
    Write-Host "=== $line"
    Add-Content -LiteralPath $LogPath -Value "`r`n=== $line"

    # Captured and echoed, not streamed, so a child that outlives the call cannot hold the pipe open. Through
    # Invoke-NativeCommand, because Windows PowerShell 5.1 would end the script on the tool's first stderr line,
    # before its exit code and message are read.
    $output = Invoke-NativeCommand { & $ToolsExe $Verb @Arguments 2>&1 }
    $code = $LASTEXITCODE
    $text = ($output | Out-String)
    Write-Host $text
    Add-Content -LiteralPath $LogPath -Value $text
    Add-Content -LiteralPath $LogPath -Value "exit $code"

    if ($code -ne 0 -and $Fatal) { throw "$Verb failed with exit $code. Log: $LogPath" }
    return $code
}

<#
    Gathers what Test-CorpusPrecondition judges. Read-only, without a COM call. What cannot be read
    comes back as $null, so the judging can tell "no accounts" from "no accounts I could count".
#>
function Get-CorpusPreflightFact {
    param([int] $WarmupSecondsWanted)

    $hivePath = Get-OutlookKeyPath
    $profileNames = @()
    $accountsKeyPath = ''
    $accountEntryCount = $null
    $accountEntryNames = @()

    $defaultProfile = (Get-ItemProperty -Path $hivePath -Name 'DefaultProfile' -ErrorAction SilentlyContinue).DefaultProfile

    # ImportPRF and First-Run. An absent Setup key is an answer: nothing is set. Only an exception leaves
    # $importPrfValue at $null, which precondition 3 refuses.
    $setupKeyPath = Join-Path $hivePath 'Setup'
    try {
        $importPrfValue = ''
        $firstRunPresent = $false
        if (Test-Path -LiteralPath $setupKeyPath) {
            $setupKey = Get-Item -LiteralPath $setupKeyPath -ErrorAction Stop
            $raw = $setupKey.GetValue('ImportPRF', $null)
            if ($null -ne $raw) { $importPrfValue = [string] $raw }
            $firstRunPresent = ($null -ne $setupKey.GetValue('First-Run', $null)) -or ($null -ne $setupKey.GetValue('FirstRun', $null))
        }
    }
    catch {
        $importPrfValue = $null
        $firstRunPresent = $null
    }

    $profilesKeyPath = Join-Path $hivePath 'Profiles'
    if (Test-Path -LiteralPath $profilesKeyPath) {
        $profileNames = @(Get-ChildItem -LiteralPath $profilesKeyPath -ErrorAction SilentlyContinue |
                ForEach-Object { $_.PSChildName })
    }

    if (-not [string]::IsNullOrWhiteSpace($defaultProfile)) {
        $accountsKeyPath = Join-Path (Join-Path $profilesKeyPath $defaultProfile) $script:AccountsSubKeyName
        try {
            if (Test-Path -LiteralPath $accountsKeyPath) {
                # Mail accounts, not entries: Test-IsMailAccountEntry (ScriptHelpers.ps1) says how the two
                # differ.
                $accountEntryCount = 0
                foreach ($entry in @(Get-ChildItem -LiteralPath $accountsKeyPath -ErrorAction Stop)) {
                    $clsid = [string] $entry.GetValue('clsid', '')
                    $serviceName = [string] $entry.GetValue('Service Name', '')
                    if (Test-IsMailAccountEntry -Clsid $clsid -ServiceName $serviceName) {
                        $accountEntryCount++
                        $accountEntryNames += [string] $entry.GetValue('Account Name', $entry.PSChildName)
                    }
                }
            }
            else {
                # An absent key is an answer too: a profile that never had an account does not have it.
                $accountEntryCount = 0
            }
        }
        catch {
            $accountEntryCount = $null
        }
    }

    $processes = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)
    $uptime = $null
    $responding = $null
    $commandLine = ''

    if ($processes.Count -gt 0) {
        $oldest = $processes[0]
        foreach ($process in $processes) {
            try {
                if ($process.StartTime -lt $oldest.StartTime) { $oldest = $process }
            }
            catch {
                # A start time this session cannot read says nothing about which process is the oldest.
            }
        }

        try { $uptime = ((Get-Date) - $oldest.StartTime).TotalSeconds } catch { $uptime = $null }
        try { $responding = $oldest.Responding } catch { $responding = $null }
        try {
            $commandLine = (Get-CimInstance -ClassName Win32_Process -Filter "ProcessId = $($oldest.Id)" -ErrorAction Stop).CommandLine
        }
        catch {
            $commandLine = ''
        }
    }

    return [pscustomobject]@{
        HivePath             = $hivePath
        DefaultProfile       = $defaultProfile
        ProfileNames         = $profileNames
        AccountEntryCount    = $accountEntryCount
        AccountEntryNames    = $accountEntryNames
        AccountsKeyPath      = $accountsKeyPath
        OutlookProcessCount  = $processes.Count
        OutlookUptimeSeconds = $uptime
        OutlookResponding    = $responding
        OutlookCommandLine   = $commandLine
        WarmupSeconds        = $WarmupSecondsWanted
        ImportPrfValue       = $importPrfValue
        FirstRunPresent      = $firstRunPresent
        SetupKeyPath         = $setupKeyPath
    }
}

Remove-Item -LiteralPath $LogPath -Force -ErrorAction SilentlyContinue

# --- 0. The expectation sheet: what the plan will make. corpus-plan touches nothing, so it runs
# before the preflight, and a machine that fails the preflight still prints the sheet. Keep it: every
# measurement on the corpus is compared with one of its numbers. On the host, run the tool's
# corpus-plan itself: this script's guard refuses the host.
Invoke-Corpus -Verb 'corpus-plan' -Arguments $identity -Fatal | Out-Null

# --- 0b. The three preconditions. Everything after this drives Outlook over COM, the dry run too:
# corpus-build vets the store with or without --execute.
$facts = Get-CorpusPreflightFact -WarmupSecondsWanted $WarmupSeconds
$importText = '(unreadable)'
if ($null -ne $facts.ImportPrfValue) {
    $importText = '<not set>'
    if ($facts.ImportPrfValue.Length -gt 0) { $importText = "'$($facts.ImportPrfValue)'" }
    $importText += "   First-Run/FirstRun present: $($facts.FirstRunPresent)"
}

if ($SkipPreflight) {
    # Precondition 3 still counts: Test-CorpusImportPrfGuard says why.
    Write-LogLine ''
    Write-LogLine '=== preflight SKIPPED (-SkipPreflight) for the default profile and warmth. The tool''s own'
    Write-LogLine '    store guard still applies, and the ImportPRF check below is NOT skipped.'
    Write-LogLine "  ImportPRF       : $importText"
    $guard = Test-CorpusImportPrfGuard -Facts $facts
    if ($null -ne $guard) {
        $refusal = Format-CorpusPreflightRefusal -Problems @($guard)
        Add-Content -LiteralPath $LogPath -Value $refusal -ErrorAction SilentlyContinue
        throw $refusal
    }
    Write-LogLine '  OK - nothing is waiting to rebuild the profile.'
}
else {
    Write-LogLine ''
    Write-LogLine '=== preflight: default profile, a warm Outlook, and nothing waiting to rebuild the profile'

    $uptimeText = '(unreadable)'
    if ($null -ne $facts.OutlookUptimeSeconds) { $uptimeText = "$([int]$facts.OutlookUptimeSeconds)s" }
    $accountsText = '(unreadable)'
    if ($null -ne $facts.AccountEntryCount) { $accountsText = "$($facts.AccountEntryCount)" }

    Write-LogLine "  hive            : $($facts.HivePath)"
    Write-LogLine "  DefaultProfile  : $($facts.DefaultProfile)"
    Write-LogLine "  mail accounts   : $accountsText   (registry, data-file and address-book entries excluded; the tool's COM count is the authoritative one)"
    Write-LogLine "  OUTLOOK.EXE     : $($facts.OutlookProcessCount) running, up $uptimeText, wanted $($facts.WarmupSeconds)s"
    Write-LogLine "  ImportPRF       : $importText"

    $verdict = Test-CorpusPrecondition -Facts $facts
    foreach ($note in $verdict.Notes) { Write-LogLine "  note: $note" }

    if (-not $verdict.Ok) {
        $refusal = Format-CorpusPreflightRefusal -Problems $verdict.Problems
        Add-Content -LiteralPath $LogPath -Value $refusal -ErrorAction SilentlyContinue
        throw $refusal
    }

    Write-LogLine '  OK - the default profile has no accounts, Outlook is up and warm, and ImportPRF is not set.'
}

if (-not $Execute) {
    Write-Host ''
    Write-Host 'Dry run. The probes are NOT run - both create items - and nothing is written.'
    Invoke-Corpus -Verb 'corpus-build' -Arguments ($target + $identity + @('--manifest', $Manifest)) | Out-Null
    Write-Host ''
    Write-Host 'Re-run with -Execute to probe and build. Read the plan above first: if the 7-day and'
    Write-Host '60-day window counts are close together, change the date bands BEFORE building, not after.'
    return
}

# --- 1. Placement, then dates. Creates and deletes a handful of throwaway items.
if (-not $SkipProbe) {
    $probe = Invoke-Corpus -Verb 'corpus-probe' -Arguments ($target + $identity + @('--execute'))
    if ($probe -ne 0) {
        throw @"
The probe did not verify a rung (exit $probe). STOP HERE.
  * placement NOT ACHIEVABLE -> the items would stay in Drafts, which the check for new mail does
    not read, so the live tests would find an empty store that looks like a quiet mailbox.
  * dates NOT ACHIEVABLE -> items without a date fall outside every window, however wide, so no
    test that asks for a period would find one.
Testbed/README.md section 3, 'When a probe fails', says what to look at.
"@
    }
}

# --- 2. The build. It creates only the ordinals the manifest lacks.
Invoke-Corpus -Verb 'corpus-build' `
    -Arguments ($target + $identity + @('--manifest', $Manifest, '--progress-every', "$ProgressEvery", '--execute')) `
    -Fatal | Out-Null

# --- 3. What landed. Read-only. The build runs the same census on itself; here it stands on its own.
Invoke-Corpus -Verb 'corpus-census' -Arguments ($target + $identity + @('--manifest', $Manifest)) | Out-Null

Write-Host ''
Write-Host "Log: $LogPath"
Write-Host "Manifest: $Manifest"
Write-Host 'NOW COPY THE MANIFEST OFF THE GUEST. Without it the corpus cannot be torn down:'
Write-Host '    pwsh -File Testbed/host/Copy-FromGuest.ps1 -VMName <this guest>'
Write-Host '    (-VMName is mandatory - several testbed VMs coexist and nothing guesses which.)'
Write-Host 'Then take a checkpoint, and let Windows Search settle before any index measurement.'
