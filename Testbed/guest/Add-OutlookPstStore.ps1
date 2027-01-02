# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Attaches a PST to the default Outlook profile of a test guest, under exactly the display name asked for.

.DESCRIPTION
    Two calls:

      1. NameSpace.AddStoreEx(<path>, olStoreUnicode) attaches the PST, and creates the file when it is not
         there. It cannot name the store.
      2. The store's root folder is renamed, and Store.DisplayName follows. DisplayName itself is read-only.
         An @ in the name survives (seen on Office LTSC 2024, 16.0.17932). Tests use a store's display name
         as an address, so the name has to be exact.

    What is attached already is found by Store.FilePath, without regard to case. So a file that is attached
    under the right name is left alone, one under another name is only renamed, and no file is attached twice.
    The script refuses a name that another store has, and refuses before it writes anything, also in a dry run.

    What to know before running it:

      * It needs a running Outlook and starts one when none is up. It never quits it: Outlook must not be
        ended by force, and Build-Corpus.ps1 refuses unless Outlook is up.
      * It works on the default profile, and refuses when that is not -ProfileName. NameSpace.Logon can open
        the profile picker even when a default is set, and a dialog on an unattended guest hangs the run. Set
        the default first with Set-DefaultOutlookProfile.ps1.
      * AddStoreEx has been seen to spin and not come back, without a known cause. Nothing here can time it
        out, because a COM call owns its thread. The script prints a line before the call, so that a
        transcript shows where it stopped. If that happens: wait, never end OUTLOOK.EXE by force, and when it
        does not return, go back to the checkpoint.
      * Run it in session 1 (Register-InteractiveTask.ps1); Outlook does not start in session 0.
      * It refuses to run for another user than -ExpectedUser, so it never touches a real profile.

    It creates, changes, moves and deletes no item.

.PARAMETER ProfileName
    The profile the store goes into. It must be the default profile; the script refuses otherwise. (Not
    -Profile: $Profile is a PowerShell automatic variable, which a parameter of that name would hide.)

.PARAMETER DisplayName
    What Outlook must show, to the letter and the case. The script fails when Outlook reports anything else.

.PARAMETER Path
    Where the .pst is, or goes. AddStoreEx creates the file; the folder must exist.

.PARAMETER Format
    The format of a new .pst: Unicode (olStoreUnicode) or Ansi (olStoreANSI, the Outlook 97-2002 format, at
    most 2 GB). It decides nothing for a file that exists. Every store of this testbed is Unicode.

.PARAMETER ListOnly
    Lists the default profile's stores and its number of accounts, and changes nothing. It starts Outlook
    when none is up.

.PARAMETER ExpectedUser
    The only users this runs for.

.PARAMETER SelfTest
    Tests the decisions on made-up input and exits: no COM, no registry, no process. Runs anywhere.

.PARAMETER Execute
    Attach and rename. Without it the script only says what it would do.

.EXAMPLE
    .\Add-OutlookPstStore.ps1 -ListOnly

.EXAMPLE
    .\Add-OutlookPstStore.ps1 -ProfileName CorpusProfile -DisplayName 'test@vm.invalid' -Path C:\OutlookAI-Q5\pst\hub.pst -Execute
#>
[CmdletBinding(DefaultParameterSetName = 'Add')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Add')] [string] $ProfileName,
    [Parameter(Mandatory = $true, ParameterSetName = 'Add')] [string] $DisplayName,
    [Parameter(Mandatory = $true, ParameterSetName = 'Add')] [string] $Path,
    [Parameter(ParameterSetName = 'Add')] [ValidateSet('Unicode', 'Ansi')] [string] $Format = 'Unicode',
    [Parameter(Mandatory = $true, ParameterSetName = 'List')] [switch] $ListOnly,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch] $Execute
)

$ErrorActionPreference = 'Stop'

# olStoreUnicode. A corpus store can pass the 2 GB that an ANSI file is limited to.
$script:OlStoreUnicode = 2

# olStoreANSI, for -Format Ansi alone.
$script:OlStoreAnsi = 3

# How long the rename gets to settle before the store is read again, as in Rename-OutlookStore.ps1.
$script:RenameSettleSeconds = 2

# ---- Pure decisions: no COM, no registry, no files, no output. -SelfTest drives every one of them. ----

# The OlStoreType for -Format: Unicode, unless Ansi was asked for by name.
function Get-AddStoreExType {
    param([string] $Format)

    if ($Format -ceq 'Ansi') { return $script:OlStoreAnsi }
    return $script:OlStoreUnicode
}

<#
    Whether a string is usable as a store display name. Returns the refusal text, or $null.

    The name becomes the name of the store's root folder, so the rules are those of a folder name. Outlook
    would accept some of these and hand back another name, and every test would then miss the store.
#>
function Test-StoreDisplayName {
    param([string] $DisplayName)

    if ([string]::IsNullOrWhiteSpace($DisplayName)) {
        return 'REFUSING: the display name is empty. It is what the tests look the store up by; there is no useful default for it.'
    }

    if ($DisplayName -ne $DisplayName.Trim()) {
        # Outlook trims a folder name, so the check at the end would fail after the store had been attached.
        return "REFUSING: the display name '$DisplayName' has leading or trailing whitespace. Outlook trims a folder name, so the store would come back named '$($DisplayName.Trim())' and every exact-match lookup would miss it. Pass the trimmed name if that is what you meant."
    }

    if ($DisplayName -match '[\\/]') {
        return "REFUSING: '$DisplayName' contains a slash. '/' is the one character Outlook is consistently reported to reject in a folder name, and a store's display name IS its root folder's name."
    }

    return $null
}

<#
    What to do, decided against the stores that Outlook reports.

    $ExistingStores: objects with DisplayName and FilePath. Outlook gives no FilePath for some kinds of
    store; $null never matches, so only a store that is known by its file is ever touched.

    Decision is one of:
      InvalidName    the display name cannot be used             <- refuses before anything runs
      AlreadyCorrect the file is attached under that exact name  <- nothing to do
      RenameOnly     the file is attached under another name     <- rename, no second attach
      NameTaken      a different store already has that name     <- refuses
      AddThenRename  the file is not attached                    <- attach, then rename

    NameTaken refuses because the live tests look stores up by name: `expectedStoreDisplayNames` counts them
    by name and `bystanderStoreDisplayNames` refuses writes by name. With two stores of one name, one of them
    is seen by no test, and nothing says so.
#>
function Resolve-StoreAddition {
    param(
        [Parameter(Mandatory = $true)] [string] $RequestedPath,
        [string] $RequestedDisplayName,
        [object[]] $ExistingStores
    )

    $nameProblem = Test-StoreDisplayName -DisplayName $RequestedDisplayName
    if ($null -ne $nameProblem) {
        return [pscustomobject]@{ Decision = 'InvalidName'; Message = $nameProblem }
    }

    $stores = @()
    if ($null -ne $ExistingStores) { $stores = @($ExistingStores) }

    $byPath = $null
    foreach ($store in $stores) {
        if ($null -ne $store.FilePath -and $store.FilePath -ieq $RequestedPath) { $byPath = $store }
    }

    # Only a store that is not the one being worked on can take the name away.
    $collision = $null
    foreach ($store in $stores) {
        if ($store.DisplayName -ceq $RequestedDisplayName) {
            $isTarget = ($null -ne $byPath -and $null -ne $store.FilePath -and $store.FilePath -ieq $RequestedPath)
            if (-not $isTarget) { $collision = $store }
        }
    }

    if ($null -ne $collision) {
        $where = '<no file path>'
        if ($null -ne $collision.FilePath) { $where = $collision.FilePath }
        return [pscustomobject]@{
            Decision = 'NameTaken'
            Message  = "REFUSING: a different store is already called '$RequestedDisplayName' - it is $where. Two stores sharing a display name is a profile the live suite cannot resolve: expectedStoreDisplayNames censuses by name and bystanderStoreDisplayNames refuses writes by name, so one of the two would simply be invisible to every lookup. Rename or detach that one first."
        }
    }

    if ($null -eq $byPath) {
        return [pscustomobject]@{
            Decision = 'AddThenRename'
            Message  = "$RequestedPath is not in this profile. AddStoreEx attaches it (creating the file if it is not there), then its root folder is renamed to '$RequestedDisplayName'."
        }
    }

    if ($byPath.DisplayName -ceq $RequestedDisplayName) {
        return [pscustomobject]@{
            Decision = 'AlreadyCorrect'
            Message  = "$RequestedPath is already in this profile as '$RequestedDisplayName', byte for byte - nothing to do."
        }
    }

    return [pscustomobject]@{
        Decision = 'RenameOnly'
        Message  = "$RequestedPath is already in this profile, as '$($byPath.DisplayName)'. Only the rename to '$RequestedDisplayName' is needed - the store is NOT attached a second time."
    }
}

# The store listing, as printed.
function Format-StoreListing {
    param([object[]] $Stores, [string] $ProfileName, $AccountCount)

    $list = @()
    if ($null -ne $Stores) { $list = @($Stores) }

    $lines = @("profile '$ProfileName' holds $($list.Count) store(s):")
    if ($list.Count -eq 0) { $lines += '  <none>' }

    foreach ($store in $list) {
        $where = '<no file path - not a PST>'
        if ($null -ne $store.FilePath) { $where = $store.FilePath }
        $lines += ("  '{0}'  <-  {1}" -f $store.DisplayName, $where)
    }

    $seen = @()
    $duplicates = @()
    foreach ($store in $list) {
        if ($seen -contains $store.DisplayName) {
            if ($duplicates -notcontains $store.DisplayName) { $duplicates += $store.DisplayName }
        }
        $seen += $store.DisplayName
    }
    if ($duplicates.Count -gt 0) {
        $lines += ''
        $lines += "WARNING: $($duplicates.Count) display name(s) appear more than once: $($duplicates -join ', ')."
        $lines += '         The live suite looks stores up BY NAME, so one of each pair is invisible to it.'
    }

    if ($null -ne $AccountCount) {
        $lines += ''
        $lines += "Accounts.Count : $AccountCount"
        if ([int] $AccountCount -ne 0) {
            $lines += '         NOT the account-less shape. corpus-build refuses any profile with an account,'
            $lines += '         with no override - so this profile cannot be the corpus one.'
        }
    }

    return , $lines
}

# ---- Self-test ----

function Invoke-SelfTest {
    Start-SelfTest

    function New-StoreRow {
        param([string] $DisplayName, $FilePath)
        return [pscustomobject]@{ DisplayName = $DisplayName; FilePath = $FilePath }
    }

    Write-Host 'Add-OutlookPstStore self-test. No COM call is made, nothing is read and nothing is written.'
    Write-Host ''
    Write-Host '== what may be a store display name =='

    Assert-SelfTestEqual 'an ordinary name is fine' $null (Test-StoreDisplayName -DisplayName 'Corpus A')
    Assert-SelfTestEqual 'an @ is fine - measured twice on this build' $null (Test-StoreDisplayName -DisplayName 'test@vm.invalid')
    Assert-SelfTestEqual 'a dotted address is fine' $null (Test-StoreDisplayName -DisplayName 'identity@vm.invalid')
    Assert-SelfTestEqual 'an empty name refuses' $true ((Test-StoreDisplayName -DisplayName '') -like '*is empty*')
    Assert-SelfTestEqual 'a whitespace-only name refuses' $true ((Test-StoreDisplayName -DisplayName '   ') -like '*is empty*')
    Assert-SelfTestEqual 'a null name refuses rather than throwing' $true ((Test-StoreDisplayName -DisplayName $null) -like '*is empty*')
    Assert-SelfTestEqual 'a trailing space refuses' $true ((Test-StoreDisplayName -DisplayName 'Corpus A ') -like '*trailing whitespace*')
    Assert-SelfTestEqual 'and says what it would have become' $true ((Test-StoreDisplayName -DisplayName 'Corpus A ') -like "*named 'Corpus A'*")
    Assert-SelfTestEqual 'a leading space refuses too' $true ((Test-StoreDisplayName -DisplayName ' Corpus A') -like '*trailing whitespace*')
    Assert-SelfTestEqual 'a forward slash refuses' $true ((Test-StoreDisplayName -DisplayName 'Corpus/A') -like '*contains a slash*')
    Assert-SelfTestEqual 'a backslash refuses' $true ((Test-StoreDisplayName -DisplayName 'Corpus\A') -like '*contains a slash*')

    Write-Host ''
    Write-Host '== the add-or-rename decision =='

    $profileStores = @(
        (New-StoreRow 'Corpus A' 'C:\pst\corpus-a.pst'),
        (New-StoreRow 'Outlook Data File' 'C:\pst\hub.pst'),
        (New-StoreRow 'Public Folders' $null))

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\new.pst' -RequestedDisplayName 'Bystander' -ExistingStores $profileStores
    Assert-SelfTestEqual 'a new file is attached and then renamed' 'AddThenRename' $decision.Decision
    Assert-SelfTestEqual 'and the message says both halves happen' $true ($decision.Message -like '*AddStoreEx attaches it*')

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\corpus-a.pst' -RequestedDisplayName 'Corpus A' -ExistingStores $profileStores
    Assert-SelfTestEqual 'the same file under the same name is a no-op' 'AlreadyCorrect' $decision.Decision

    $decision = Resolve-StoreAddition -RequestedPath 'C:\PST\CORPUS-A.PST' -RequestedDisplayName 'Corpus A' -ExistingStores $profileStores
    Assert-SelfTestEqual 'the path match is case-insensitive, as Outlook normalises it' 'AlreadyCorrect' $decision.Decision

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\hub.pst' -RequestedDisplayName 'test@vm.invalid' -ExistingStores $profileStores
    Assert-SelfTestEqual 'an attached store under the wrong name is renamed only' 'RenameOnly' $decision.Decision
    Assert-SelfTestEqual 'and it says it is not attached twice' $true ($decision.Message -like '*NOT attached a second time*')
    Assert-SelfTestEqual 'and names what it is called now' $true ($decision.Message -like "*as 'Outlook Data File'*")

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\corpus-a.pst' -RequestedDisplayName 'corpus a' -ExistingStores $profileStores
    Assert-SelfTestEqual 'a name differing only in case is a rename, not a match' 'RenameOnly' $decision.Decision

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\new.pst' -RequestedDisplayName 'Corpus A' -ExistingStores $profileStores
    Assert-SelfTestEqual 'a name another store already has REFUSES' 'NameTaken' $decision.Decision
    Assert-SelfTestEqual 'and says which store holds it' $true ($decision.Message -like '*C:\pst\corpus-a.pst*')
    Assert-SelfTestEqual 'and why a duplicate is not merely untidy' $true ($decision.Message -like '*invisible to every lookup*')

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\hub.pst' -RequestedDisplayName 'Corpus A' -ExistingStores $profileStores
    Assert-SelfTestEqual 'renaming ONTO another store''s name also refuses' 'NameTaken' $decision.Decision

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\new.pst' -RequestedDisplayName 'Public Folders' -ExistingStores $profileStores
    Assert-SelfTestEqual 'a name held by a store with no file path still refuses' 'NameTaken' $decision.Decision
    Assert-SelfTestEqual 'and says it could not name the file' $true ($decision.Message -like '*<no file path>*')

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\new.pst' -RequestedDisplayName ' ' -ExistingStores $profileStores
    Assert-SelfTestEqual 'a bad name refuses before anything else is considered' 'InvalidName' $decision.Decision

    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\new.pst' -RequestedDisplayName 'Bystander' -ExistingStores @()
    Assert-SelfTestEqual 'an empty profile just attaches' 'AddThenRename' $decision.Decision
    $decision = Resolve-StoreAddition -RequestedPath 'C:\pst\new.pst' -RequestedDisplayName 'Bystander' -ExistingStores $null
    Assert-SelfTestEqual 'a null store table is the same, and does not throw' 'AddThenRename' $decision.Decision

    Write-Host ''
    Write-Host '== the listing, as printed =='

    $listing = Format-StoreListing -Stores $profileStores -ProfileName 'CorpusProfile' -AccountCount 0
    Assert-SelfTestEqual 'the header counts them and names the profile' "profile 'CorpusProfile' holds 3 store(s):" $listing[0]
    Assert-SelfTestEqual 'a store is printed with its file' "  'Corpus A'  <-  C:\pst\corpus-a.pst" $listing[1]
    Assert-SelfTestEqual 'a store with no file says so rather than printing blank' "  'Public Folders'  <-  <no file path - not a PST>" $listing[3]
    Assert-SelfTestEqual 'zero accounts is reported' $true (($listing -join "`n") -like '*Accounts.Count : 0*')
    Assert-SelfTestEqual 'and raises no corpus warning' $false (($listing -join "`n") -like '*corpus-build refuses*')

    $listing = Format-StoreListing -Stores $profileStores -ProfileName 'TierProfile' -AccountCount 1
    Assert-SelfTestEqual 'an account on the profile is called out' $true (($listing -join "`n") -like '*corpus-build refuses*')

    $listing = Format-StoreListing -Stores $profileStores -ProfileName 'CorpusProfile' -AccountCount $null
    Assert-SelfTestEqual 'an unread account count prints nothing about accounts' $false (($listing -join "`n") -like '*Accounts.Count*')

    $duplicated = @((New-StoreRow 'Corpus A' 'C:\pst\a.pst'), (New-StoreRow 'Corpus A' 'C:\pst\b.pst'))
    $listing = Format-StoreListing -Stores $duplicated -ProfileName 'CorpusProfile' -AccountCount 0
    Assert-SelfTestEqual 'two stores with one name WARNS' $true (($listing -join "`n") -like '*appear more than once: Corpus A*')
    Assert-SelfTestEqual 'and says what it costs' $true (($listing -join "`n") -like '*invisible to it*')

    $listing = Format-StoreListing -Stores @() -ProfileName 'Empty' -AccountCount 0
    Assert-SelfTestEqual 'no stores prints <none>' '  <none>' $listing[1]
    $listing = Format-StoreListing -Stores $null -ProfileName 'Empty' -AccountCount $null
    Assert-SelfTestEqual 'a null store list does not throw' '  <none>' $listing[1]

    Assert-SelfTestEqual '-Format Unicode is AddStoreEx type 2 (olStoreUnicode)' 2 (Get-AddStoreExType -Format 'Unicode')
    Assert-SelfTestEqual '-Format Ansi is AddStoreEx type 3 (olStoreANSI)' 3 (Get-AddStoreExType -Format 'Ansi')
    Assert-SelfTestEqual 'no -Format is Unicode' 2 (Get-AddStoreExType -Format '')
    Assert-SelfTestEqual 'only the exact word Ansi asks for ANSI' 2 (Get-AddStoreExType -Format 'ansi ')

    Write-Host ''
    Write-Host 'NOT COVERED HERE. These need a guest with Outlook, and nothing here can stand in for them:'
    Write-Host '  * binding Outlook at all, and which profile GetDefaultFolder lands on'
    Write-Host '  * NameSpace.AddStoreEx - including whether it spins, which it has done once'
    Write-Host '  * whether Store.DisplayName follows the root-folder rename (measured 2026-09-15,'
    Write-Host '    by Rename-OutlookStore.ps1, and NOT re-measured by this self-test)'
    Write-Host '  * the FilePath Outlook reports back, and how it normalises the one it was given'
    Write-Host '  * the guard (Assert-TestbedGuest) and the PST directory check (Resolve-PstPath)'

    return (Complete-SelfTest)
}

. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- From here the script touches the machine: a guest only, in session 1 only ----

# For Assert-TestbedGuest, Resolve-PstPath and Invoke-WithOutlookSession.
. "$PSScriptRoot\OutlookMapiInterop.ps1"

Assert-TestbedGuest -ExpectedUser $ExpectedUser

# Every store Outlook reports, as { DisplayName; FilePath }. Not every kind of store answers for its file.
function Get-StoreRow {
    param([Parameter(Mandatory = $true)] $NameSpaceObject)

    $rows = @()
    for ($index = 1; $index -le $NameSpaceObject.Stores.Count; $index++) {
        $store = $NameSpaceObject.Stores.Item($index)
        $filePath = $null
        try { $filePath = $store.FilePath } catch { $filePath = $null }
        $rows += [pscustomobject]@{ DisplayName = $store.DisplayName; FilePath = $filePath }
    }
    return , $rows
}

# The Store object whose FilePath matches, fetched from the collection again every time: a reference from
# before a rename can report the name that was just written without it having reached the store.
function Get-StoreByPath {
    param([Parameter(Mandatory = $true)] $NameSpaceObject, [Parameter(Mandatory = $true)] [string] $FilePath)

    for ($index = 1; $index -le $NameSpaceObject.Stores.Count; $index++) {
        $store = $NameSpaceObject.Stores.Item($index)
        $candidate = $null
        try { $candidate = $store.FilePath } catch { $candidate = $null }
        if ($null -ne $candidate -and $candidate -ieq $FilePath) { return $store }
    }
    return $null
}

# ---- List: read-only, and it still needs Outlook ----
if ($ListOnly) {
    Write-Host 'Reading the DEFAULT profile over COM. This binds Outlook, starting one if none is up,'
    Write-Host 'and never quits it. Nothing is written.'
    Write-Host ''

    Invoke-WithOutlookSession -Body {
        param($ns)

        $accountCount = $null
        try { $accountCount = $ns.Accounts.Count } catch { $accountCount = $null }

        foreach ($line in (Format-StoreListing -Stores (Get-StoreRow -NameSpaceObject $ns) -ProfileName $ns.CurrentProfileName -AccountCount $accountCount)) {
            Write-Host $line
        }
    }

    Write-Host ''
    Write-Host 'Read-only. Nothing changed.'
    return
}

# ---- Add ----
$nameProblem = Test-StoreDisplayName -DisplayName $DisplayName
if ($null -ne $nameProblem) { throw $nameProblem }

# One spelling of the path for every comparison below. It also checks that the folder exists: AddStoreEx
# creates the .pst, not the folder.
$resolved = Resolve-PstPath -Path $Path

Write-Host "profile      : $ProfileName   (must be the DEFAULT profile - see below)"
Write-Host "display name : $DisplayName"
Write-Host "pst          : $resolved"
Write-Host ''

$script:AppliedDecision = $null
$script:AppliedMessage = $null
$script:FinalName = $null

Invoke-WithOutlookSession -Body {
    param($ns)

    $sessionProfile = $ns.CurrentProfileName
    Write-Host "Outlook is on profile '$sessionProfile'."
    if ($sessionProfile -ne $ProfileName) {
        throw @"
REFUSING: Outlook is logged on to '$sessionProfile' and you asked for '$ProfileName'.

This script drives the object model, and the object model gives you the profile Outlook opened -
which is the DEFAULT one. There is no flag that points it elsewhere: NameSpace.Logon is documented
to be able to raise the profile picker even when a default is set, and a dialog on an unattended
guest is a hang rather than a prompt, so this project does not use it.

Make '$ProfileName' the default, close Outlook, and run this again:

    .\Set-DefaultOutlookProfile.ps1 -Name $ProfileName -Execute
"@
    }

    $before = Get-StoreRow -NameSpaceObject $ns
    foreach ($line in (Format-StoreListing -Stores $before -ProfileName $sessionProfile -AccountCount $null)) {
        Write-Host $line
    }
    Write-Host ''

    $decision = Resolve-StoreAddition -RequestedPath $resolved -RequestedDisplayName $DisplayName -ExistingStores $before
    Write-Host "decision : $($decision.Decision)"
    Write-Host "  $($decision.Message)"
    $script:AppliedDecision = $decision.Decision
    $script:AppliedMessage = $decision.Message

    # Refuse before the -Execute gate, so that a dry run says it too.
    if ($decision.Decision -eq 'InvalidName' -or $decision.Decision -eq 'NameTaken') {
        throw $decision.Message
    }

    if (-not $Execute) {
        Write-Host ''
        Write-Host 'Dry run. Nothing attached, nothing renamed. Re-run with -Execute.'
        return
    }

    if ($decision.Decision -eq 'AlreadyCorrect') {
        $script:FinalName = $DisplayName
        return
    }

    if ($decision.Decision -eq 'AddThenRename') {
        Write-Host ''
        $storeType = Get-AddStoreExType -Format $Format
        Write-Host "  calling NameSpace.AddStoreEx('$resolved', $storeType) ..."
        Write-Host '  IF THIS LINE IS THE LAST THING IN THE TRANSCRIPT, AddStoreEx IS SPINNING. It has done'
        Write-Host '  that once on this project, unexplained (Docs/autonomous-session-log.md). Nothing here'
        Write-Host '  can time out a COM call on its own thread. Wait. DO NOT taskkill OUTLOOK.EXE -'
        Write-Host '  mailbox-safety rule 7 forbids it outright. If it never returns, revert the checkpoint.'
        $ns.AddStoreEx($resolved, $storeType)
        Write-Host '  AddStoreEx returned.'
    }

    $store = Get-StoreByPath -NameSpaceObject $ns -FilePath $resolved
    if ($null -eq $store) {
        $lines = @()
        foreach ($row in (Get-StoreRow -NameSpaceObject $ns)) { $lines += ("  '{0}'  <-  {1}" -f $row.DisplayName, $row.FilePath) }
        throw "AddStoreEx returned and no store in this profile has FilePath '$resolved'. What Outlook does report:`n$($lines -join "`n")"
    }

    $root = $store.GetRootFolder()
    Write-Host ("  before : Store.DisplayName='{0}'  root.Name='{1}'" -f $store.DisplayName, $root.Name)

    $root.Name = $DisplayName
    Start-Sleep -Seconds $script:RenameSettleSeconds

    # Fetched again, and not read from $store: see Get-StoreByPath.
    $after = Get-StoreByPath -NameSpaceObject $ns -FilePath $resolved
    if ($null -eq $after) { throw "The store vanished from the profile after the rename." }

    $script:FinalName = $after.DisplayName
    Write-Host ("  after  : Store.DisplayName='{0}'  root.Name='{1}'" -f $after.DisplayName, $after.GetRootFolder().Name)

    if ($after.DisplayName -cne $DisplayName) {
        throw @"
Store.DisplayName reads '$($after.DisplayName)', not '$DisplayName'.

The root folder was renamed and the store did not follow. That is the outcome four research passes
could not rule out and one guest run (Rename-OutlookStore.ps1, 2026-09-15, build 16.0.17932) then
did - so if you are seeing it, something about this store or this build is different from that one,
and it matters: every test that looks a store up by display name will miss this one, on a machine
that otherwise looks correctly built. Do not build anything further on this profile until it is
understood.
"@
    }
}

Write-Host ''
if (-not $Execute) {
    return
}

if ($script:AppliedDecision -eq 'AlreadyCorrect') {
    Write-Host $script:AppliedMessage
}
else {
    Write-Host "Done. Outlook reports this store as '$script:FinalName' at $resolved."
}

Write-Host ''
Write-Host 'Remember the two DECLARATIONS this store may need in the live-test settings file:'
Write-Host '  expectedStoreDisplayNames   - censuses it. Every store needs this.'
Write-Host '  bystanderStoreDisplayNames  - refuses every write to it. Corpus and bystander stores'
Write-Host '                                need it; the HUB and the IDENTITY store must NOT have it.'
Write-Host 'Testbed/README.md section 3b says why.'
Write-Host ''
Write-Host 'Outlook was left running, deliberately: mailbox-safety rule 7 prefers it headless to any'
Write-Host 'kill, and Build-Corpus.ps1 refuses to run unless Outlook is already up and warm.'
