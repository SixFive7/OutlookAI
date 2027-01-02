# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Checks the corpus profile after Outlook has made it, and takes out an ImportPRF that was left behind.

.DESCRIPTION
    THIS SCRIPT MAKES NO PROFILE. The corpus profile is made by Outlook itself (Testbed/README.md, step 4e):

        OUTLOOK.EXE /PIM CorpusProfile                                  # makes it, without an account
        .\New-OutlookProfile.ps1 -Name CorpusProfile -Verify -WithOutlook
        <restart the guest: the next script refuses while Outlook runs>
        .\Set-DefaultOutlookProfile.ps1 -Name CorpusProfile -Execute    # /PIM does not make it the default

    A further store under a name of its own is Add-OutlookPstStore.ps1's work, in the profile Outlook runs.

    WHY NOT FROM A .prf FILE. Outlook imports a profile without an account from one, makes its data files, and then
    stops on its "Email Account Setup" dialog, at that start and at every later one, with First-Run there or not. COM
    then answers "You are not connected". Measured on Office LTSC 2024, 16.0.17932. With an account in the file the
    import works, and New-TierProfile.ps1 does that.

    WHY THE PROFILE MAY HOLD NO ACCOUNT. corpus-build refuses a profile that has one, without a switch to get past it:
    a build makes unsent items in bulk, and a profile with an account could send them (CorpusSafety.EvaluateProfile
    over ComCorpusMailbox.ReadProfileFacts). An answer it cannot read refuses too.

    Run it on a guest, in session 1, through Register-InteractiveTask.ps1. Windows PowerShell 5.1: no ternary, no `??`.

.PARAMETER Name
    The profile to check.

.PARAMETER Verify
    Read the profile back from the registry: it is there, Outlook has opened it, it holds no mail account, and no
    ImportPRF is set that would rebuild a profile at a later start. Writes nothing. Exit code 1 when a check fails.

.PARAMETER WithOutlook
    With -Verify: also ask Outlook for its stores and its number of accounts, which is what the tools will see. It
    reads the profile Outlook is running, and starts Outlook on the default one when none runs. Skipped, with the
    reason, while Outlook has never finished opening the profile.

.PARAMETER ClearImportPrf
    Take out the ImportPRF value, whoever wrote it. Needs -Execute. Outlook takes it out itself within 5 s of the start
    that imports the file, and New-TierProfile.ps1 -Verify takes out one that stayed, so this is for the case where
    Build-Corpus.ps1 or Reset-HubPopulation.ps1 refuses because one is still there.

.PARAMETER SelfTest
    Run the decision tests and exit. Reads no registry, writes nothing, starts nothing.

.PARAMETER Execute
    With -ClearImportPrf: write. Without it, it only says what it would take out.

.EXAMPLE
    .\New-OutlookProfile.ps1 -SelfTest
    .\New-OutlookProfile.ps1 -Name CorpusProfile -Verify -WithOutlook
    .\New-OutlookProfile.ps1 -ClearImportPrf -Execute
#>
[CmdletBinding(DefaultParameterSetName = 'Verify')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Verify')] [string] $Name,
    [Parameter(Mandatory = $true, ParameterSetName = 'Verify')] [switch] $Verify,
    [Parameter(ParameterSetName = 'Verify')] [switch] $WithOutlook,

    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest,
    [Parameter(Mandatory = $true, ParameterSetName = 'ClearImportPrf')] [switch] $ClearImportPrf,
    [Parameter(ParameterSetName = 'ClearImportPrf')] [switch] $Execute,

    [string[]] $ExpectedUser = @('vmadmin')
)

$ErrorActionPreference = 'Stop'

# The account-manager subkey under a profile: the key Build-Corpus.ps1 counts and
# SignatureCatalog.ReadProfileAccountValueSets reads.
$script:AccountManagerSubKeyName = '9375CFF0413111d3B88A00104B2A6676'

# =============================================================================================
# THE DECISION. No registry, no files, no processes, no COM, no output, so -SelfTest can walk every
# branch of it on any machine.
# =============================================================================================

<#
    What -Verify says of a profile, from what was read back.

    Returns Checks - each { Level = 'pass'|'fail'|'warn'; What; Detail } - plus the two counts.

    $AccountCount is how many MAIL accounts the profile holds, and $null when that could not be read, which is not zero:
    an unreadable count is a warning, and the count Outlook gives over COM decides.

    $ManagerEntryCount is every entry of the account-manager key, the data files and address books Outlook also lists
    there included; $null when it could not be read. Zero is a profile Outlook has never finished opening: a profile
    fresh from a .prf without an account holds the key empty, and the corpus profile made with /PIM holds two entries.
#>
function Test-ProfileOutcome {
    param(
        [Parameter(Mandatory = $true)] [string] $ProfileName,
        [string[]] $ProfileNames,
        $AccountCount,
        $ManagerEntryCount,
        [string] $ImportPrfValue
    )

    $names = @()
    if ($null -ne $ProfileNames) { $names = @($ProfileNames) }
    $checks = @()

    if ($names -contains $ProfileName) {
        $checks += [pscustomobject]@{ Level = 'pass'; What = 'the profile exists'; Detail = $ProfileName }

        if ($null -eq $ManagerEntryCount) {
            $checks += [pscustomobject]@{ Level = 'warn'; What = 'Outlook has opened this profile'; Detail = "The account-manager key ($script:AccountManagerSubKeyName) could not be read, so this says nothing either way." }
        }
        elseif ([int] $ManagerEntryCount -gt 0) {
            $checks += [pscustomobject]@{ Level = 'pass'; What = 'Outlook has opened this profile'; Detail = "$ManagerEntryCount entr$(if ([int] $ManagerEntryCount -eq 1) { 'y' } else { 'ies' }) under $script:AccountManagerSubKeyName - Outlook writes them when it first opens a profile" }
        }
        else {
            $checks += [pscustomobject]@{
                Level  = 'fail'
                What   = 'Outlook has opened this profile'
                Detail = "Its account-manager key ($script:AccountManagerSubKeyName) is EMPTY: Outlook has never finished opening it. A profile without an account that came from a .prf file stays so, because Outlook stops on its 'Email Account Setup' dialog at every start, and COM then answers 'You are not connected'. Make the profile under a new name with OUTLOOK.EXE /PIM <name>."
            }
        }
    }
    else {
        $presentText = '<none>'
        if ($names.Count -gt 0) { $presentText = ($names -join ', ') }
        $checks += [pscustomobject]@{
            Level  = 'fail'
            What   = 'the profile exists'
            Detail = "No profile named '$ProfileName'. Profiles present: $presentText. OUTLOOK.EXE /PIM $ProfileName makes it, without an account."
        }
    }

    if ($null -eq $AccountCount) {
        $checks += [pscustomobject]@{
            Level  = 'warn'
            What   = 'the profile has no mail accounts'
            Detail = "Could not read the account-manager key ($script:AccountManagerSubKeyName) under this profile, so this says nothing either way. The count that decides is the one Outlook gives: -WithOutlook reads it, and corpus-build prints it as 'profile accounts: N'."
        }
    }
    elseif ([int] $AccountCount -eq 0) {
        $checks += [pscustomobject]@{ Level = 'pass'; What = 'the profile has no mail accounts'; Detail = "0 mail accounts under $script:AccountManagerSubKeyName (the data files and address books Outlook also lists there are not accounts)" }
    }
    else {
        $checks += [pscustomobject]@{
            Level  = 'fail'
            What   = 'the profile has no mail accounts'
            Detail = "$AccountCount mail account(s) under $script:AccountManagerSubKeyName. corpus-build refuses this profile, and no switch gets past that. Make another with OUTLOOK.EXE /PIM <name>, which has none."
        }
    }

    if ([string]::IsNullOrEmpty($ImportPrfValue)) {
        $checks += [pscustomobject]@{ Level = 'pass'; What = 'ImportPRF is not set'; Detail = 'no Outlook start can rebuild a profile' }
    }
    else {
        $checks += [pscustomobject]@{
            Level  = 'warn'
            What   = 'ImportPRF is not set'
            Detail = "It is '$ImportPrfValue'. A later Outlook start can rebuild the profile that file names, and make it the default. Build-Corpus.ps1 refuses while it is set. Check that profile with New-TierProfile.ps1 -Verify, or take the value out: .\New-OutlookProfile.ps1 -ClearImportPrf -Execute"
        }
    }

    $failures = @($checks | Where-Object { $_.Level -eq 'fail' })
    $warnings = @($checks | Where-Object { $_.Level -eq 'warn' })
    return [pscustomobject]@{
        Checks       = $checks
        FailureCount = $failures.Count
        WarningCount = $warnings.Count
    }
}

# =============================================================================================
# SELF-TEST. Reads no registry, writes no file, starts no process, needs no guest.
# =============================================================================================

function Invoke-SelfTest {
    Start-SelfTest

    function Get-CheckLevel {
        param($Outcome, [string] $What)
        foreach ($check in $Outcome.Checks) { if ($check.What -eq $What) { return $check.Level } }
        return '<no such check>'
    }

    function Get-CheckDetail {
        param($Outcome, [string] $What)
        foreach ($check in $Outcome.Checks) { if ($check.What -eq $What) { return $check.Detail } }
        return '<no such check>'
    }

    Write-Host 'New-OutlookProfile self-test. Nothing is read, nothing is written, nothing is started.'
    Write-Host ''
    Write-Host '== what -Verify says of a profile =='

    $good = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames @('Outlook', 'CorpusProfile') -AccountCount 0 -ManagerEntryCount 2 -ImportPrfValue ''
    Assert-SelfTestEqual 'the corpus profile as /PIM makes it has no failures' 0 $good.FailureCount
    Assert-SelfTestEqual 'and no warnings either' 0 $good.WarningCount
    Assert-SelfTestEqual 'it exists' 'pass' (Get-CheckLevel $good 'the profile exists')
    Assert-SelfTestEqual "two entries, its data file and its address book, are a profile Outlook has opened" 'pass' (Get-CheckLevel $good 'Outlook has opened this profile')
    Assert-SelfTestEqual 'and no account' 'pass' (Get-CheckLevel $good 'the profile has no mail accounts')
    Assert-SelfTestEqual 'and nothing that rebuilds it' 'pass' (Get-CheckLevel $good 'ImportPRF is not set')

    $missing = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames @('Outlook') -AccountCount $null -ManagerEntryCount $null -ImportPrfValue ''
    Assert-SelfTestEqual 'a missing profile FAILS' 'fail' (Get-CheckLevel $missing 'the profile exists')
    Assert-SelfTestEqual 'and names what is there instead' $true ((Get-CheckDetail $missing 'the profile exists').Contains('Profiles present: Outlook'))
    Assert-SelfTestEqual 'and how to make it' $true ((Get-CheckDetail $missing 'the profile exists').Contains('/PIM CorpusProfile'))
    Assert-SelfTestEqual 'whether Outlook opened it is then not asked' '<no such check>' (Get-CheckLevel $missing 'Outlook has opened this profile')

    $fresh = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames @('CorpusProfile') -AccountCount 0 -ManagerEntryCount 0 -ImportPrfValue ''
    Assert-SelfTestEqual 'an EMPTY account-manager key, as a fresh .prf import holds it, FAILS' 'fail' (Get-CheckLevel $fresh 'Outlook has opened this profile')
    Assert-SelfTestEqual 'and names the dialog it stops on' $true ((Get-CheckDetail $fresh 'Outlook has opened this profile').Contains('Email Account Setup'))
    Assert-SelfTestEqual 'and the way to make one that opens' $true ((Get-CheckDetail $fresh 'Outlook has opened this profile').Contains('/PIM'))

    $account = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames @('CorpusProfile') -AccountCount 1 -ManagerEntryCount 3 -ImportPrfValue ''
    Assert-SelfTestEqual 'an account on the corpus profile FAILS' 'fail' (Get-CheckLevel $account 'the profile has no mail accounts')
    Assert-SelfTestEqual 'and names the way to one without' $true ((Get-CheckDetail $account 'the profile has no mail accounts').Contains('/PIM'))

    $unread = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames @('CorpusProfile') -AccountCount $null -ManagerEntryCount $null -ImportPrfValue ''
    Assert-SelfTestEqual 'a count that could not be read WARNS' 'warn' (Get-CheckLevel $unread 'the profile has no mail accounts')
    Assert-SelfTestEqual 'and so does the key itself' 'warn' (Get-CheckLevel $unread 'Outlook has opened this profile')
    Assert-SelfTestEqual 'and neither is a failure' 0 $unread.FailureCount

    $pending = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames @('CorpusProfile') -AccountCount 0 -ManagerEntryCount 2 -ImportPrfValue 'C:\OutlookAI-Tier\tier-profile.prf'
    Assert-SelfTestEqual 'an ImportPRF that is still set WARNS' 'warn' (Get-CheckLevel $pending 'ImportPRF is not set')
    Assert-SelfTestEqual 'and names the file' $true ((Get-CheckDetail $pending 'ImportPRF is not set').Contains('tier-profile.prf'))
    Assert-SelfTestEqual 'and the command that takes it out' $true ((Get-CheckDetail $pending 'ImportPRF is not set').Contains('-ClearImportPrf -Execute'))
    Assert-SelfTestEqual "and is not this profile's failure" 0 $pending.FailureCount

    $nulls = Test-ProfileOutcome -ProfileName 'CorpusProfile' -ProfileNames $null -AccountCount 0 -ManagerEntryCount 0 -ImportPrfValue $null
    Assert-SelfTestEqual 'no profile at all does not throw' 'fail' (Get-CheckLevel $nulls 'the profile exists')
    Assert-SelfTestEqual 'and an absent ImportPRF reads as not set' 'pass' (Get-CheckLevel $nulls 'ImportPRF is not set')

    Write-Host ''
    Write-Host 'NOT COVERED HERE, because it needs a guest: reading the registry, taking ImportPRF out, the'
    Write-Host 'guest guard, and every read over COM in -WithOutlook.'
    return (Complete-SelfTest)
}

# The helpers the scripts share: the self-test's, and the ones that find Outlook's key, its profiles and
# a profile's mail accounts.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# EVERYTHING BELOW TOUCHES THE MACHINE. Guest only.
# =============================================================================================

# Dot-sourced for Assert-TestbedGuest and Invoke-WithOutlookSession.
. "$PSScriptRoot\OutlookMapiInterop.ps1"

# Before anything else, the reading paths included: on a person's own PC this would be a real profile with real
# mailboxes.
Assert-TestbedGuest -ExpectedUser $ExpectedUser

<#
    How many MAIL accounts a profile's account-manager key holds: Test-IsMailAccountEntry says which entries are, since
    Outlook lists a profile's data files and address books there too. $null when the profile or the key could not be
    read, which Test-ProfileOutcome does not take for zero.
#>
function Get-ProfileAccountCount {
    param([string] $ProfilesKeyPath, [string] $ProfileName)

    $managerPath = "$ProfilesKeyPath\$ProfileName\$script:AccountManagerSubKeyName"
    if (-not (Test-Path -LiteralPath "$ProfilesKeyPath\$ProfileName")) { return $null }

    # The profile is there and the key is not: that is zero accounts.
    if (-not (Test-Path -LiteralPath $managerPath)) { return 0 }

    $children = $null
    try { $children = @(Get-ChildItem -LiteralPath $managerPath -ErrorAction Stop) }
    catch { return $null }
    $mail = 0
    foreach ($child in $children) {
        if (Test-IsMailAccountEntry -Clsid ([string] $child.GetValue('clsid', '')) -ServiceName ([string] $child.GetValue('Service Name', ''))) { $mail++ }
    }
    return $mail
}

$outlookKeyPath = Get-OutlookKeyPath
$profilesKeyPath = "$outlookKeyPath\Profiles"
$setupKeyPath = "$outlookKeyPath\Setup"

Write-Host "outlook hive : $outlookKeyPath"

$currentImportPrf = (Get-ItemProperty -Path $setupKeyPath -Name 'ImportPRF' -ErrorAction SilentlyContinue).ImportPRF
$existingProfiles = Get-OutlookProfileName -ProfilesKeyPath $profilesKeyPath

# ---------------------------------------------------------------------------------------------
# TAKE OUT THE IMPORT. One value, named before it is taken out, and read back.
# ---------------------------------------------------------------------------------------------
if ($ClearImportPrf) {
    Write-Host ''
    if ([string]::IsNullOrEmpty($currentImportPrf)) {
        Write-Host "ImportPRF is not set under $setupKeyPath. Nothing to clear."
        return
    }

    Write-Host "would remove : $setupKeyPath\ImportPRF   (currently '$currentImportPrf')"
    if (-not $Execute) {
        Write-Host 'Dry run. Nothing written. Re-run with -Execute.'
        return
    }

    Remove-ItemProperty -LiteralPath $setupKeyPath -Name 'ImportPRF' -Force
    $readBack = (Get-ItemProperty -Path $setupKeyPath -Name 'ImportPRF' -ErrorAction SilentlyContinue).ImportPRF
    if (-not [string]::IsNullOrEmpty($readBack)) {
        throw "ImportPRF was removed and still reads '$readBack'. Do not start Outlook until that is resolved: a start that acts on it rebuilds the profile that file names."
    }
    Write-Host 'ImportPRF removed. The next Outlook start will not import anything.'
    return
}

# ---------------------------------------------------------------------------------------------
# VERIFY. The registry; -WithOutlook adds the only reading that answers what the tools will see.
# ---------------------------------------------------------------------------------------------
Write-Host ''
Write-Host "VERIFY - is '$Name' a profile a corpus can be built in?"
Write-Host ''

$managerEntries = $null
$managerPath = "$profilesKeyPath\$Name\$script:AccountManagerSubKeyName"
if (Test-Path -LiteralPath "$profilesKeyPath\$Name") {
    if (Test-Path -LiteralPath $managerPath) {
        try { $managerEntries = @(Get-ChildItem -LiteralPath $managerPath -ErrorAction Stop).Count } catch { $managerEntries = $null }
    }
    else { $managerEntries = 0 }
}

$outcome = Test-ProfileOutcome -ProfileName $Name -ProfileNames $existingProfiles `
    -AccountCount (Get-ProfileAccountCount -ProfilesKeyPath $profilesKeyPath -ProfileName $Name) `
    -ManagerEntryCount $managerEntries -ImportPrfValue $currentImportPrf

foreach ($check in $outcome.Checks) {
    $marker = 'OK  '
    if ($check.Level -eq 'fail') { $marker = 'FAIL' }
    elseif ($check.Level -eq 'warn') { $marker = 'WARN' }
    Write-Host ("  {0} {1} - {2}" -f $marker, $check.What, $check.Detail)
}

if ($WithOutlook -and $null -ne $managerEntries -and $managerEntries -eq 0) {
    Write-Host ''
    Write-Host 'SKIPPED -WithOutlook: Outlook has never finished opening this profile (see the FAIL above), and'
    Write-Host 'reading it over COM then fails with "You are not connected".'
}
elseif ($WithOutlook) {
    Write-Host ''
    Write-Host 'Reading it back over COM. This attaches to Outlook - starting one if none is up - and reads'
    Write-Host 'the profile it is RUNNING: the default, unless a /PIM start opened another. It never'
    Write-Host 'calls NameSpace.Logon, which can raise the profile picker even when a default is set,'
    Write-Host 'and a dialog on an unattended guest is a hang.'

    Invoke-WithOutlookSession -Body {
        param($ns)

        $sessionProfile = $ns.CurrentProfileName
        Write-Host "  CurrentProfileName : $sessionProfile"
        if ($sessionProfile -ne $Name) {
            Write-Host "  SKIPPED: Outlook is on '$sessionProfile', not '$Name'. Close Outlook, make '$Name' the default"
            Write-Host "           (.\Set-DefaultOutlookProfile.ps1 -Name $Name -Execute) and run this again."
            return
        }

        foreach ($storeItem in $ns.Stores) {
            $filePath = $null
            try { $filePath = $storeItem.FilePath } catch { $filePath = $null }
            Write-Host ("  store              : '{0}'  <-  {1}" -f $storeItem.DisplayName, $filePath)
        }

        $accountCount = $ns.Accounts.Count
        Write-Host "  Accounts.Count     : $accountCount"
        if ($accountCount -ne 0) {
            Write-Host ''
            Write-Host "  FAIL Accounts.Count is $accountCount. corpus-build refuses this profile, and no switch gets past that."
            Write-Host '       Find out what the account is before doing anything else.'
        }
        else {
            Write-Host '  OK   Accounts.Count is 0 - corpus-build will accept this profile.'
        }
    }
}

Write-Host ''
Write-Host "$($outcome.FailureCount) failure(s), $($outcome.WarningCount) warning(s) from the registry checks."
if ($outcome.FailureCount -gt 0) { exit 1 }
