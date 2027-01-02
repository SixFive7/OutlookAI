# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

<#
.SYNOPSIS
    Says which Outlook profile opens by default, and makes another one the default, without a question at Outlook's start.

.DESCRIPTION
    Runs on a test guest with Outlook closed, under Windows PowerShell 5.1. It needs OutlookMapiInterop.ps1 and
    ScriptHelpers.ps1 beside it, and refuses any other machine.

    A guest has more than one profile: the live tests use one with an account, and the corpus is built in one without.
    Going from one to the other takes this script and a restart of Outlook.

    It writes two values under HKCU\Software\Microsoft\Office\16.0\Outlook and reads both back:

      DefaultProfile     the profile's name.
      PickLogonProfile   0, so that Outlook does not ask which profile to open. An Outlook that asks cannot be used through
                         COM: every call waits for somebody to answer. Microsoft does not document this value. When it did
                         not work, Outlook would ask, and that shows.

    The name has to be that of a profile that exists, which is a subkey of ...\Outlook\Profiles. The write itself succeeds
    with any name, and Outlook would then open at its next start with no profile to use.

    It refuses while Outlook runs, because Outlook writes its own view of the profile back when it closes. It never ends
    Outlook itself. A second run with the same name changes nothing.

.PARAMETER Name
    The profile to make the default. It has to exist, unless -CreateEmpty makes it.

.PARAMETER CreateEmpty
    First make the profile, as an empty subkey of the Profiles key. Refuses when one of that name is there. An empty profile
    has no account, so Outlook's next start opens its own account setup, as on a machine without a profile. For the Exchange
    test machine's second profile, where Testbed/host/Invoke-ExchangeSignIn.ps1 -Mode NewProfile answers that setup
    (Docs/live-tier-on-the-vm.md section 4.21).

.PARAMETER ListOnly
    Report the profiles, which one is default and what the prompt setting is. Changes nothing.

.PARAMETER SelfTest
    Check the decisions, and exit. Reads no registry and runs on any machine.

.PARAMETER LeavePromptAlone
    Do not write PickLogonProfile.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.PARAMETER Execute
    Write. Without it nothing changes.

.EXAMPLE
    .\Set-DefaultOutlookProfile.ps1 -ListOnly
    .\Set-DefaultOutlookProfile.ps1 -SelfTest
    .\Set-DefaultOutlookProfile.ps1 -Name CorpusProfile -Execute
#>
[CmdletBinding(DefaultParameterSetName = 'Set')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Set')] [string] $Name,
    [Parameter(Mandatory = $true, ParameterSetName = 'List')] [switch] $ListOnly,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest,
    [Parameter(ParameterSetName = 'Set')] [switch] $CreateEmpty,
    [Parameter(ParameterSetName = 'Set')] [switch] $LeavePromptAlone,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch] $Execute
)

$ErrorActionPreference = 'Stop'

# ---- Pure decisions, which -SelfTest checks.

<#
    PickLogonProfile in words. $null means that the value is not there, and then Outlook does not ask.
#>
function Format-PromptSetting {
    param($Value)

    if ($null -eq $Value) { return 'absent (Outlook default: always use the default profile)' }
    if ($Value -eq 0) { return '0 - always use this profile' }
    if ($Value -eq 1) { return '1 - PROMPT FOR A PROFILE (COM cannot be driven)' }
    return "$Value - unrecognised"
}

<#
    The list of profiles, as printed. Pure. It warns when DefaultProfile names a profile that is not there, which happens after
    a profile was deleted in Control Panel.
#>
function Format-ProfileListing {
    param([string[]] $ProfileNames, [string] $CurrentDefault, [string] $ProfilesKeyPath)

    $names = @()
    if ($null -ne $ProfileNames) { $names = @($ProfileNames) }

    $lines = @("profiles ($($names.Count)), read from ${ProfilesKeyPath}:")
    if ($names.Count -eq 0) { $lines += '  <none>' }

    foreach ($profileName in $names) {
        $marker = ''
        # Without regard to case, as the registry itself: Outlook finds a profile whose name differs only in that.
        if ($profileName -eq $CurrentDefault) { $marker = '   <- DefaultProfile names this one' }
        $lines += ("  {0}{1}" -f $profileName, $marker)
    }

    if (-not [string]::IsNullOrEmpty($CurrentDefault) -and ($names -notcontains $CurrentDefault)) {
        $lines += ''
        $lines += "WARNING: DefaultProfile is '$CurrentDefault' and no profile by that name exists. Outlook has"
        $lines += '         nothing to log on to. That is exactly the state this script refuses to create.'
    }

    return , $lines
}

<#
    What to do with the default profile. Pure.

    Decision is one of:
      InvalidName    the name is empty or only white space
      NoProfiles     this machine has no Outlook profile
      NoSuchProfile  no profile has that name
      AlreadyDefault the registry names it already, character for character
      Change         write it

    ResolvedName is the profile's own spelling, which is what gets written: the registry finds a key in any case.
#>
function Resolve-DefaultProfileChange {
    param(
        [string] $RequestedName,
        [string[]] $ProfileNames,
        [string] $CurrentDefault,
        [string] $ProfilesKeyPath
    )

    $names = @()
    if ($null -ne $ProfileNames) { $names = @($ProfileNames) }

    $currentText = '<not set>'
    if (-not [string]::IsNullOrEmpty($CurrentDefault)) { $currentText = "'$CurrentDefault'" }

    if ([string]::IsNullOrWhiteSpace($RequestedName)) {
        return [pscustomobject]@{
            Decision     = 'InvalidName'
            ResolvedName = $null
            Message      = 'REFUSING: -Name was empty or whitespace. A profile name is a registry key name; there is no such key and there never will be.'
        }
    }

    if ($names.Count -eq 0) {
        return [pscustomobject]@{
            Decision     = 'NoProfiles'
            ResolvedName = $null
            Message      = @"
REFUSING: this machine has no Outlook profile at all.

Read from $ProfilesKeyPath
That key has no subkeys - and a subkey of it IS a profile, so there is nothing here to make
default. DefaultProfile would be written, Outlook would find no such profile at its next logon,
and the failure would surface later as something that looks unrelated.

Create a profile first, then run this again.
"@
        }
    }

    $exact = $null
    $folded = $null
    foreach ($candidate in $names) {
        if ($candidate -ceq $RequestedName) { $exact = $candidate }
        elseif ($candidate -eq $RequestedName) { $folded = $candidate }
    }

    $resolved = $exact
    if ($null -eq $resolved) { $resolved = $folded }

    if ($null -eq $resolved) {
        return [pscustomobject]@{
            Decision     = 'NoSuchProfile'
            ResolvedName = $null
            Message      = @"
REFUSING: no Outlook profile named '$RequestedName' exists on this machine.

Read from $ProfilesKeyPath, this machine has: $($names -join ', ')
The current DefaultProfile value is $currentText.

The write itself would have succeeded - which is exactly why this check exists. A DefaultProfile
naming a profile nobody created leaves Outlook with nothing to log on to at its next start, and
the damage then shows up much later looking like a different fault entirely: a tool that binds the
wrong store, or a profile prompt with nobody there to answer it.

Create it first (Testbed/README.md section 5 lists the profile scripts), or pass one of the names
above. Casing does not matter - the name written is always the profile's own spelling.
"@
        }
    }

    if ($CurrentDefault -ceq $resolved) {
        return [pscustomobject]@{
            Decision     = 'AlreadyDefault'
            ResolvedName = $resolved
            Message      = "'$resolved' is already the DefaultProfile value, byte for byte - no change needed."
        }
    }

    $note = ''
    if ($null -eq $exact) {
        $note = " (you asked for '$RequestedName'; the profile's own spelling is '$resolved', and that is what gets written)"
    }
    elseif ($CurrentDefault -eq $resolved) {
        $note = " (the current value differs from the profile's own spelling only in case; it is being rewritten to match)"
    }

    return [pscustomobject]@{
        Decision     = 'Change'
        ResolvedName = $resolved
        Message      = "DefaultProfile $currentText -> '$resolved'$note"
    }
}

# Whether -CreateEmpty may make a profile of this name: 'Create', or 'InvalidName' or 'AlreadyThere' with the refusal. Only
# letters, digits, spaces, hyphens, underscores and dots: a backslash would make two registry keys of it. Pure.
function Resolve-EmptyProfile {
    param([string] $RequestedName, [string[]] $ProfileNames)
    if ($RequestedName -cnotmatch '\A[A-Za-z0-9][A-Za-z0-9 ._-]{0,62}\z') {
        return [pscustomobject]@{ Decision = 'InvalidName'; Message = "REFUSING: '$RequestedName' is not a name -CreateEmpty makes a profile under - letters, digits, spaces, hyphens, underscores and dots." }
    }
    if (@($ProfileNames | Where-Object { $_ -eq $RequestedName }).Count -gt 0) {
        return [pscustomobject]@{ Decision = 'AlreadyThere'; Message = "REFUSING: a profile named '$RequestedName' is already there, and -CreateEmpty makes a new one only. Leave -CreateEmpty out to make it the default." }
    }
    return [pscustomobject]@{ Decision = 'Create'; Message = "an empty profile '$RequestedName', whose account Outlook asks for at its next start" }
}

# ---- Self-test.

function Invoke-SelfTest {
    Start-SelfTest

    Write-Host 'Set-DefaultOutlookProfile self-test. Nothing is read and nothing is written.'
    Write-Host ''
    Write-Host '== the prompt setting, as printed =='

    Assert-SelfTestEqual 'absent reads as Outlook default' 'absent (Outlook default: always use the default profile)' (Format-PromptSetting $null)
    Assert-SelfTestEqual '0 reads as no prompt' '0 - always use this profile' (Format-PromptSetting 0)
    Assert-SelfTestEqual '1 reads as the COM-breaking one' '1 - PROMPT FOR A PROFILE (COM cannot be driven)' (Format-PromptSetting 1)
    Assert-SelfTestEqual 'anything else is reported, never guessed' '7 - unrecognised' (Format-PromptSetting 7)

    Write-Host ''
    Write-Host '== the profile listing, as printed =='

    $profiles = @('Outlook', 'CorpusProfile', 'TierProfile')
    $profilesKey = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'

    $listing = Format-ProfileListing -ProfileNames $profiles -CurrentDefault 'CorpusProfile' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'header, three profiles, no warning' 4 $listing.Count
    Assert-SelfTestEqual 'the header counts them and names the key' "profiles (3), read from ${profilesKey}:" $listing[0]
    Assert-SelfTestEqual 'the default one is marked' '  CorpusProfile   <- DefaultProfile names this one' $listing[2]
    Assert-SelfTestEqual 'the others are not' '  TierProfile' $listing[3]

    $listing = Format-ProfileListing -ProfileNames $profiles -CurrentDefault 'corpusprofile' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a case-different default still marks its profile' '  CorpusProfile   <- DefaultProfile names this one' $listing[2]
    Assert-SelfTestEqual 'and raises no missing-profile warning' 4 $listing.Count

    $listing = Format-ProfileListing -ProfileNames $profiles -CurrentDefault 'Vanished' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a default naming nothing WARNS' $true (($listing -join "`n") -like "*WARNING: DefaultProfile is 'Vanished'*")
    Assert-SelfTestEqual 'and says what that state is' $true (($listing -join "`n") -like '*nothing to log on to*')

    $listing = Format-ProfileListing -ProfileNames @() -CurrentDefault '' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'no profiles prints <none>' '  <none>' $listing[1]
    Assert-SelfTestEqual 'and an unset default raises no warning' 2 $listing.Count

    $listing = Format-ProfileListing -ProfileNames $null -CurrentDefault $null -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'nulls print the empty listing, and do not throw' 2 $listing.Count

    Write-Host ''
    Write-Host '== the default-profile decision =='

    $decision = Resolve-DefaultProfileChange -RequestedName 'CorpusProfile' -ProfileNames $profiles -CurrentDefault 'Outlook' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'an existing profile is a Change' 'Change' $decision.Decision
    Assert-SelfTestEqual 'and resolves to itself' 'CorpusProfile' $decision.ResolvedName

    $decision = Resolve-DefaultProfileChange -RequestedName 'CorpusProfile' -ProfileNames $profiles -CurrentDefault 'CorpusProfile' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'the profile that is already default is a no-op' 'AlreadyDefault' $decision.Decision

    $decision = Resolve-DefaultProfileChange -RequestedName 'corpusprofile' -ProfileNames $profiles -CurrentDefault 'Outlook' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a case-different name still finds the profile' 'Change' $decision.Decision
    Assert-SelfTestEqual "and is written in the profile's own spelling" 'CorpusProfile' $decision.ResolvedName
    Assert-SelfTestEqual 'and says so out loud' $true ($decision.Message -like "*the profile's own spelling is 'CorpusProfile'*")

    $decision = Resolve-DefaultProfileChange -RequestedName 'CorpusProfile' -ProfileNames $profiles -CurrentDefault 'corpusprofile' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a value differing only in case is rewritten, not called equal' 'Change' $decision.Decision
    Assert-SelfTestEqual 'and says why' $true ($decision.Message -like '*only in case*')

    $decision = Resolve-DefaultProfileChange -RequestedName 'NoSuchThing' -ProfileNames $profiles -CurrentDefault 'Outlook' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a profile that does not exist REFUSES' 'NoSuchProfile' $decision.Decision
    Assert-SelfTestEqual 'and lists what is there' $true ($decision.Message -like '*Outlook, CorpusProfile, TierProfile*')
    Assert-SelfTestEqual 'and names the key it read them from' $true ($decision.Message -like "*$profilesKey*")

    $decision = Resolve-DefaultProfileChange -RequestedName 'Anything' -ProfileNames @() -CurrentDefault '' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a machine with no profiles REFUSES' 'NoProfiles' $decision.Decision

    $decision = Resolve-DefaultProfileChange -RequestedName 'Anything' -ProfileNames $null -CurrentDefault $null -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a null profile list is that same refusal, not a crash' 'NoProfiles' $decision.Decision

    $decision = Resolve-DefaultProfileChange -RequestedName '   ' -ProfileNames $profiles -CurrentDefault 'Outlook' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a whitespace name REFUSES' 'InvalidName' $decision.Decision

    $decision = Resolve-DefaultProfileChange -RequestedName 'CorpusProfile ' -ProfileNames $profiles -CurrentDefault 'Outlook' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'a trailing space is not silently trimmed into a match' 'NoSuchProfile' $decision.Decision

    $decision = Resolve-DefaultProfileChange -RequestedName 'CorpusProfile' -ProfileNames $profiles -CurrentDefault '' -ProfilesKeyPath $profilesKey
    Assert-SelfTestEqual 'no DefaultProfile value yet is still a Change' 'Change' $decision.Decision
    Assert-SelfTestEqual 'and the empty value is reported honestly' $true ($decision.Message -like '*<not set>*')

    Write-Host ''
    Write-Host '== making an empty profile =='
    Assert-SelfTestEqual 'a new name is made' 'Create' (Resolve-EmptyProfile 'OutlookAI-Shared' $profiles).Decision
    Assert-SelfTestEqual 'also on a machine with no profile at all' 'Create' (Resolve-EmptyProfile 'OutlookAI-Shared' $null).Decision
    Assert-SelfTestEqual 'one that is there is refused, in any casing' @('AlreadyThere', 'AlreadyThere') @((Resolve-EmptyProfile 'Outlook' $profiles).Decision, (Resolve-EmptyProfile 'OUTLOOK' $profiles).Decision)
    foreach ($bad in @('', ' x', 'a\b', 'a/b', "a`n", ('a' * 64))) {
        Assert-SelfTestEqual "'$bad' is no name for one" 'InvalidName' (Resolve-EmptyProfile $bad $profiles).Decision
    }

    Write-Host ''
    Write-Host 'NOT COVERED HERE. These need a guest, and nothing on this machine can stand in for them:'
    Write-Host '  * reading the Office version keys and the shape of each Outlook subkey out of HKCU'
    Write-Host '  * reading DefaultProfile, PickLogonProfile and the Profiles subkeys'
    Write-Host '  * the two guards (Assert-TestbedGuest, Assert-OutlookNotRunning)'
    Write-Host '  * the DefaultProfile and PickLogonProfile writes, and their read-backs'
    Write-Host '  * whether Outlook honours the value at its next logon'

    return (Complete-SelfTest)
}

# Before the self-test, which uses it too.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- Everything below touches the machine.

# For Assert-TestbedGuest and $OutlookRewritesProfileWhy.
. "$PSScriptRoot\OutlookMapiInterop.ps1"

# Before anything else, -ListOnly included: on another machine that would read a real profile.
Assert-TestbedGuest -ExpectedUser $ExpectedUser

$outlookKeyPath = Get-OutlookKeyPath
$profilesKeyPath = "$outlookKeyPath\Profiles"

Write-Host "outlook hive : $outlookKeyPath"

$currentDefault = (Get-ItemProperty -Path $outlookKeyPath -Name 'DefaultProfile' -ErrorAction SilentlyContinue).DefaultProfile
$currentPrompt = (Get-ItemProperty -Path $outlookKeyPath -Name 'PickLogonProfile' -ErrorAction SilentlyContinue).PickLogonProfile

Write-Host "DefaultProfile   : $currentDefault"
Write-Host "PickLogonProfile : $(Format-PromptSetting $currentPrompt)"
Write-Host ''

# The key in which Outlook before 2013 kept its profiles. Only reported, so that nobody takes it for the one that counts.
$legacyProfilesKey = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles'
if (Test-Path -LiteralPath $legacyProfilesKey) {
    $legacyDefault = (Get-ItemProperty -Path $legacyProfilesKey -Name 'DefaultProfile' -ErrorAction SilentlyContinue).DefaultProfile
    Write-Host "note: the pre-2013 profile hive also exists here, with DefaultProfile = '$legacyDefault'. It is"
    Write-Host '      NOT written by this script, and Outlook 2013 and later do not read it.'
    Write-Host ''
}

$profileNames = Get-OutlookProfileName -ProfilesKeyPath $profilesKeyPath
foreach ($line in (Format-ProfileListing -ProfileNames $profileNames -CurrentDefault $currentDefault -ProfilesKeyPath $profilesKeyPath)) {
    Write-Host $line
}

if ($ListOnly) {
    Write-Host ''
    Write-Host 'Read-only. Nothing changed.'
    return
}

if ($CreateEmpty) {
    $empty = Resolve-EmptyProfile -RequestedName $Name -ProfileNames $profileNames
    if ($empty.Decision -ne 'Create') { throw $empty.Message }
    Write-Host ''
    if (-not $Execute) {
        Write-Host "would make $($empty.Message), and make it the default. Dry run. Nothing written. Re-run with -Execute."
        return
    }
    Assert-OutlookNotRunning $OutlookRewritesProfileWhy
    if (-not (Test-Path -LiteralPath $profilesKeyPath)) { New-Item -Path $profilesKeyPath | Out-Null }
    New-Item -Path "$profilesKeyPath\$Name" | Out-Null
    $profileNames = Get-OutlookProfileName -ProfilesKeyPath $profilesKeyPath
    Write-Host "made $($empty.Message)."
}

$decision = Resolve-DefaultProfileChange -RequestedName $Name -ProfileNames $profileNames `
    -CurrentDefault $currentDefault -ProfilesKeyPath $profilesKeyPath

# A refusal comes in a dry run too.
if ($decision.Decision -eq 'InvalidName' -or $decision.Decision -eq 'NoProfiles' -or $decision.Decision -eq 'NoSuchProfile') {
    throw $decision.Message
}

Write-Host ''
Write-Host "would set default to : $($decision.ResolvedName)   [$($decision.Decision)]"
Write-Host "  $($decision.Message)"
if (-not $LeavePromptAlone) { Write-Host 'would set PickLogonProfile to 0 (always use this profile)' }
Write-Host ''

if (-not $Execute) {
    Write-Host 'Dry run. Nothing written. Re-run with -Execute.'
    return
}

Assert-OutlookNotRunning $OutlookRewritesProfileWhy

if ($decision.Decision -eq 'AlreadyDefault') {
    Write-Host $decision.Message
}
else {
    Set-ItemProperty -Path $outlookKeyPath -Name 'DefaultProfile' -Value $decision.ResolvedName -Type String

    # Read back with regard to case: Set-ItemProperty says nothing when the value is not what it should be.
    $readBack = (Get-ItemProperty -Path $outlookKeyPath -Name 'DefaultProfile' -ErrorAction SilentlyContinue).DefaultProfile
    if ($readBack -cne $decision.ResolvedName) {
        throw "DefaultProfile was set to '$($decision.ResolvedName)' and reads back as '$readBack'. Do not continue - something else is writing this key."
    }
    Write-Host "DefaultProfile = '$readBack' (written to $outlookKeyPath, and read back)."
}

# The profile can have gone between the list above and the write.
$profilesAfter = Get-OutlookProfileName -ProfilesKeyPath $profilesKeyPath
if ($profilesAfter -notcontains $decision.ResolvedName) {
    throw "DefaultProfile now names '$($decision.ResolvedName)' and $profilesKeyPath no longer has a subkey by that name. Do not start Outlook until that is resolved."
}

if (-not $LeavePromptAlone) {
    Set-ItemProperty -Path $outlookKeyPath -Name 'PickLogonProfile' -Value 0 -Type DWord
    $readBack = (Get-ItemProperty -Path $outlookKeyPath -Name 'PickLogonProfile' -ErrorAction SilentlyContinue).PickLogonProfile
    if ($readBack -ne 0) {
        throw "PickLogonProfile was set to 0 and reads back as '$readBack'. Outlook will prompt for a profile, and a prompting profile cannot be driven over COM."
    }
    Write-Host 'PickLogonProfile = 0 - Outlook will always use the default profile, no prompt.'
}

Write-Host ''
Write-Host 'Done. Outlook picks this up at its next start; a running Outlook would not have seen it,'
Write-Host 'which is why this script refuses to run while one is up.'
Write-Host ''
Write-Host 'The registry is all this script can prove. Whether Outlook AGREES is proven by starting it'
Write-Host 'and reading the profile back over COM - which is what Build-Corpus.ps1 preflights, and what'
Write-Host 'the corpus tool prints as "profile accounts: N" when it vets a store.'
