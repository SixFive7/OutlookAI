# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Gives the tier profile of an Outlook test guest its second POP3 account, the identity account, with a
    delivery store of its own.

.DESCRIPTION
    Two live tests need an account whose address is also the name of its own store: identity@vm.invalid.
    Without it they have nothing to assert on.

    How the store is made. A .prf file can add the account but gives it no store: Outlook makes at most one
    store per profile, and binds every account that a .prf adds to the profile's default store. A PST that
    AddStoreEx creates has no Inbox, and Outlook answers the request for one with the PST's hidden root
    folder, so mail delivered there shows nowhere. So Outlook makes the store here, as the default store of a
    throwaway profile without an account (OUTLOOK.EXE /PIM <name>): such a store has every default folder but
    Junk Email. It is then renamed and attached to the tier profile, where it keeps its Inbox.

    How the account is bound to it. The binding is two values in the account's registry key, which Outlook
    wrote itself and which hold the EntryID of the store and of its Inbox. Microsoft does not document them,
    and the object model cannot set them: Account.DeliveryStore is read-only. So -Phase Bind writes only bytes
    that Outlook gave, only into values that Outlook made, and reads them back. Seen on Office LTSC 2024
    (16.0.17932), and the binding holds over a restart of Outlook and of the guest. Whether a repair of Office
    or an edit of the account in Outlook's own window rewrites it has not been tried.

    The steps, in this order. This script never starts, quits or kills Outlook: start it in session 1 through
    Register-InteractiveTask.ps1, and close it from the host with Testbed/host/Restart-Guest.ps1.

      -Phase Mint -Execute          Outlook closed. Refuses a pending ImportPRF, a mint profile that exists
                                    already (/PIM would open it and mint nothing) and a missing ForcePSTPath.
                                    Records the PSTs that are in ForcePSTPath.
      <start OUTLOOK.EXE /PIM IdentityMint, about 90 s>
      -Phase CaptureMint -Execute   Outlook running on the mint profile. Finds the one store it holds,
                                    requires a visible Inbox and no item in any folder, and records its path.
      Rename-OutlookStore.ps1 -StoreFilePath <minted> -DisplayName identity@vm.invalid -Execute
      <quit: Restart-Guest.ps1 -Execute>
      -Phase Import -Execute        Outlook closed. Writes the .prf, points ImportPRF at it and deletes
                                    First-Run and FirstRun. Skip it when the account exists.
      <start Outlook on the tier profile; it imports the account>
      Add-OutlookPstStore.ps1 -ProfileName OutlookAI-Tier -DisplayName identity@vm.invalid
                              -Path <minted> -Execute                     Outlook running
      -Phase CaptureStore -Execute  Outlook running. Reads the store's StoreID and its Inbox's EntryID and
                                    writes them to -IdsPath.
      <quit: Restart-Guest.ps1 -Execute -CancelLogonPrompt>
      -Phase Bind -Execute          Outlook closed. Writes those bytes into the account's two values.
      New-TierProfile.ps1 -StoreSinkPassword -Execute                     Outlook closed
      <start Outlook>
      -Phase Verify -TrySmtpAddress Outlook running. For every account: its store, its Drafts, and that no two
                                    accounts share a store; for the identity account its delivery folder too.

    What to know before the first step:
      * Run Set-OutlookProgrammaticAccess.ps1 -Execute first. Without it Outlook asks whether a program may
        read e-mail addresses, the COM reads of CaptureMint and CaptureStore wait behind that question, and
        they have no deadline.
      * On the indexed guest start every Outlook not elevated (-RunLevel Limited), also the one with /PIM: an
        elevated Outlook never feeds the index. Start-OutlookUnelevated.ps1 opens only a profile that exists,
        so the /PIM start is a job of its own.
      * When an ImportPRF is already pending, complete it first: start Outlook once on the tier profile, quit
        it (-CancelLogonPrompt), then run Mint.
      * The Outlook that imports the account asks for its POP3 password, because the .prf holds none. Cancel
        that window; New-TierProfile.ps1 -StoreSinkPassword stores the password for every account of the sink.
      * The mint profile stays behind. Nothing opens it again, and no script here can delete a profile.
      * Add-OutlookPstStore.ps1 refuses a name that is taken, and no script here takes a store out of a
        profile. A guest whose tier profile has another store named identity@vm.invalid starts again from a
        checkpoint before the identity account.
      * The signature of this account is Set-AccountSignature.ps1's work.

    What it changes: values under HKCU\...\Office\<version>\Outlook, for the account whose address is
    -EmailAddress in the profile -ProfileName only, and the .prf, the capture and the mint record under
    -WorkDir. It creates, changes and deletes no item.

    It refuses to run for another user than -ExpectedUser (Assert-TestbedGuest, in OutlookMapiInterop.ps1,
    which has to stand beside it), so it never touches a real profile.

.PARAMETER Phase
    The step to run. Without -Execute every phase but Verify prints what it would do and changes nothing.

.PARAMETER ProfileName
    The profile that gets the account. It has to be the default profile: Outlook imports into the profile
    that it opens.

.PARAMETER EmailAddress
    The address of the account. Case counts: the tests compare it that way.

.PARAMETER StoreDisplayName
    The name the store must have. The tests use it as the address, so it is the same.

.PARAMETER PstPath
    The identity store's file. Leave it out: the phases after CaptureMint take it from the mint record,
    because Outlook chooses the name of a file that it mints.

.PARAMETER MintProfileName
    The throwaway profile that OUTLOOK.EXE /PIM creates to mint the store in. It must not exist yet.

.PARAMETER MintRecordPath
    Where Mint records the PSTs that were in ForcePSTPath, and CaptureMint the one that was minted.

.PARAMETER IdsPath
    Where CaptureStore writes the two EntryIDs that Bind reads.

.PARAMETER ExpectedUser
    The only users this runs for.

.PARAMETER Execute
    Write. Verify writes nothing and needs no -Execute.

.PARAMETER SelfTest
    Tests the decisions on made-up input: no registry, no COM, no file written. Runs anywhere.

.PARAMETER TrySmtpAddress
    With -Phase Verify: also read Account.SmtpAddress, last, in a job of its own with a deadline, because
    that read can stand behind Outlook's question.

.EXAMPLE
    .\Add-IdentityAccount.ps1 -SelfTest

.EXAMPLE
    .\Add-IdentityAccount.ps1 -Phase Mint -Execute

    The first step. Each phase prints the next one.
#>
[CmdletBinding()]
param(
    [ValidateSet('Mint', 'CaptureMint', 'Import', 'CaptureStore', 'Bind', 'Verify')] [string] $Phase,
    [string] $ProfileName      = 'OutlookAI-Tier',
    [string] $EmailAddress     = 'identity@vm.invalid',
    [string] $StoreDisplayName = 'identity@vm.invalid',
    [string] $AccountName      = 'OutlookAI identity sink',
    [string] $DisplayName      = 'OutlookAI Identity',
    [string] $Pop3User         = 'identity',
    [string] $SinkHost         = '127.0.0.1',
    [int]    $Pop3Port         = 110,
    [int]    $SmtpPort         = 25,
    [string] $WorkDir          = 'C:\OutlookAI-Tier',
    [string] $PstPath,
    [string] $MintProfileName  = 'IdentityMint',
    [string] $MintRecordPath   = 'C:\OutlookAI-Tier\identity-mint.json',
    [string] $IdsPath          = 'C:\OutlookAI-Tier\identity-store-ids.json',
    [string] $TemplatePath,
    [string] $OfficeVersion    = '16.0',
    [string[]] $ExpectedUser   = @('vmadmin'),
    [switch] $Execute,
    [switch] $SelfTest,
    [switch] $TrySmtpAddress
)

$ErrorActionPreference = 'Stop'
if (-not $TemplatePath) { $TemplatePath = Join-Path $PSScriptRoot 'identity-account.prf' }

$OutlookKey   = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook"
$SetupKey     = "$OutlookKey\Setup"
$ProfilesKey  = "$OutlookKey\Profiles"
$AcctMgrName  = '9375CFF0413111d3B88A00104B2A6676'
$Pop3Clsid    = '{ED475411-B0D6-11D2-8C3B-00104B2A6676}'   # CLSID_OlkPOP3Account
$StoreValue   = 'Delivery Store EntryID'                    # the name Outlook 16.0.17932 gives the value
$FolderValue  = 'Delivery Folder EntryID'                   # the same
$RenderedPrf  = Join-Path $WorkDir 'identity-account.prf'

# PR_VALID_FOLDER_MASK and its Inbox bit (MAPIDefS.h FOLDER_IPM_INBOX_VALID): they prove that a store has an
# Inbox before it is opened, as OutlookAI.Core's SpecialFolders does it.
$ValidFolderMaskSchema = 'http://schemas.microsoft.com/mapi/proptag/0x35DF0003'
$FolderIpmInboxValid   = 0x02
# PR_IPM_DRAFTS_ENTRYID names the Drafts folder. It stands on the Inbox, or on the store object.
$DraftsEntryIdSchema   = 'http://schemas.microsoft.com/mapi/proptag/0x36D70102'

# The PST's fixed folders that are no Inbox, by node id (MS-PST section 2.7.3: the root folder, and the
# three folders every PST's root holds). Mail delivered into one of them shows nowhere in Outlook.
$NonInboxPstNids = @{
    0x122  = 'the PST''s non-IPM ROOT folder'
    0x8022 = 'Top of Outlook data file (the IPM subtree root)'
    0x8042 = 'the search root'
    0x8062 = 'the spam search folder'
}

. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# ---- Pure decisions: no registry, no COM, no files. -SelfTest drives every one of them. ----

function Get-RenderedIdentityPrf {
    param([string] $TemplateText, [hashtable] $Tokens)
    $text = $TemplateText
    foreach ($k in $Tokens.Keys) { $text = $text.Replace($k, [string]$Tokens[$k]) }
    $left = [regex]::Matches($text, '\{\{[A-Z0-9_]+\}\}')
    if ($left.Count -gt 0) {
        throw ('The template still holds unsubstituted tokens: ' + ((@($left | ForEach-Object { $_.Value }) | Sort-Object -Unique) -join ', '))
    }
    # ASCII and CRLF, without a BOM: the form Outlook is known to import.
    $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
    if ($text -match '[^\x00-\x7F]') { throw 'The rendered .prf holds non-ASCII text.' }
    return $text
}

function ConvertFrom-HexString {
    param([string] $Hex)
    if (-not $Hex -or ($Hex.Length % 2) -ne 0 -or $Hex -notmatch '^[0-9A-Fa-f]+$') { throw "Not an even-length hex string: '$Hex'" }
    $bytes = New-Object byte[] ($Hex.Length / 2)
    for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [Convert]::ToByte($Hex.Substring($i * 2, 2), 16) }
    return ,$bytes
}

function ConvertTo-HexString {
    param([byte[]] $Bytes)
    if ($null -eq $Bytes) { return '' }
    return (($Bytes | ForEach-Object { $_.ToString('X2') }) -join '')
}

# A PST store's EntryID carries its file path as UTF-16, at an even or an odd offset. Bytes that name another
# file would bind the account to the wrong store, and nothing would say so.
function Test-StoreEntryIdNamesPath {
    param([byte[]] $EntryId, [string] $Path)
    if ($null -eq $EntryId -or $EntryId.Length -lt 24) { return $false }
    $want = $Path.ToLowerInvariant()
    foreach ($offset in @(0, 1)) {
        $text = [Text.Encoding]::Unicode.GetString($EntryId, $offset, $EntryId.Length - $offset)
        if ($text.ToLowerInvariant().Contains($want)) { return $true }
    }
    return $false
}

# Rows: objects with KeyName, Clsid, Email. Exactly one POP3 row with this Email, or a refusal.
function Select-IdentityAccountRow {
    param([object[]] $Rows, [string] $Email)
    $hits = @($Rows | Where-Object { $_.Email -is [string] -and $_.Email -ceq $Email })
    if ($hits.Count -eq 0) { return [pscustomobject]@{ Row = $null; Refusal = "No account in the profile has Email '$Email'. Run -Phase Import and start Outlook once first." } }
    if ($hits.Count -gt 1) { return [pscustomobject]@{ Row = $null; Refusal = "$($hits.Count) accounts have Email '$Email' ($(($hits | ForEach-Object { $_.KeyName }) -join ', ')). Refusing to guess which one to bind." } }
    if ($hits[0].Clsid -ne $Pop3Clsid) { return [pscustomobject]@{ Row = $null; Refusal = "The account with Email '$Email' is not a POP3 account (clsid $($hits[0].Clsid))." } }
    return [pscustomobject]@{ Row = $hits[0]; Refusal = $null }
}

# A PST folder's EntryID is 24 bytes: 4 flag bytes, the store's 16-byte provider UID, and the folder's
# 4-byte node id, little-endian (MS-PST). $null for an EntryID of another shape, an Exchange folder's for
# one: the check of the node id then has no opinion.
function Get-PstFolderNid {
    param([byte[]] $EntryId)
    if ($null -eq $EntryId -or $EntryId.Length -ne 24) { return $null }
    return [long][BitConverter]::ToUInt32($EntryId, 20)
}

# Whether a person can see a folder: it has a name, and it stands below the store's root folder
# (Store.GetRootFolder(), the top of the tree Outlook draws). Ancestors nearest first; a $null or
# non-string entry ends the chain, because that parent was no folder or would not say. The same rule as
# the corpus tool's CorpusFolderVisibility.IsVisible.
function Test-FolderIsVisible {
    param([string] $Name, [object[]] $AncestorEntryIds, [string] $RootEntryId)
    if ([string]::IsNullOrWhiteSpace($Name) -or [string]::IsNullOrEmpty($RootEntryId)) { return $false }
    foreach ($id in @($AncestorEntryIds)) {
        if ($null -eq $id -or -not ($id -is [string]) -or $id.Length -eq 0) { return $false }
        if ([string]::Equals($id, $RootEntryId, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

# Why a folder may not be an account's delivery folder, or $null when it may: the one rule behind
# CaptureStore, Bind and Verify. $Visible is Test-FolderIsVisible's answer; anything but $true refuses.
function Get-DeliveryFolderRefusal {
    param([string] $EntryIdHex, [string] $Name, $Visible)
    if ([string]::IsNullOrWhiteSpace($EntryIdHex)) {
        return 'the store has no Inbox to deliver into - its PR_VALID_FOLDER_MASK carries no FOLDER_IPM_INBOX_VALID bit, as on every PST attached with AddStoreEx'
    }
    $bytes = $null
    try { $bytes = ConvertFrom-HexString $EntryIdHex } catch { return "its EntryID '$EntryIdHex' is not hex" }
    $nid = Get-PstFolderNid $bytes
    if ($null -ne $nid -and $NonInboxPstNids.ContainsKey([int]$nid)) {
        return ("its EntryID names {0} (node id 0x{1:X}), not an Inbox - mail delivered there lands where Outlook's folder tree does not show it" -f $NonInboxPstNids[[int]$nid], $nid)
    }
    if ([string]::IsNullOrWhiteSpace($Name)) { return 'it has no display name - no folder anyone can pick out' }
    if ($Visible -ne $true) { return 'it is not a descendant of the store''s root folder, so Outlook''s folder tree does not show it' }
    return $null
}

# The same of the delivery folder that Outlook reported to Verify, from the lines of Verify's job:
# 'DFOLDER|<name>|<EntryID of the store's root>|<EntryIDs of the folders above it>' or 'DFOLDER-ERR|<why>'. When neither
# came, the job ended before it, and that refuses too.
function Get-ReportedFolderRefusal {
    param([string[]] $Lines, [string] $EntryIdHex)
    if (-not $EntryIdHex) { return "the account has no '$FolderValue' at all" }
    $line = @($Lines | Where-Object { $_ -like 'DFOLDER|*' -or $_ -like 'DFOLDER-ERR|*' }) | Select-Object -First 1
    if (-not $line) { return "Outlook did not say which folder its '$FolderValue' names: the read ended before that" }
    $f = $line.Split('|')
    if ($f[0] -eq 'DFOLDER-ERR') { return "its '$FolderValue' would not open: $($f[1])" }
    $visible = Test-FolderIsVisible -Name $f[1] -AncestorEntryIds @($f[3].Split(',')) -RootEntryId $f[2]
    return (Get-DeliveryFolderRefusal -EntryIdHex $EntryIdHex -Name $f[1] -Visible $visible)
}

# Accounts: objects with Name, DeliveryPath (null when DeliveryStore is NULL), DeliveryStoreId, DraftsOk
# (Drafts is designated and it opened) and DraftsAbsent (not designated: new_draft makes it on first use, so
# that is no failure). The identity account must have its own store at -PstPath, shared with no other
# account, and a delivery folder that nothing refuses.
function Get-IdentityVerdict {
    param([object[]] $Accounts, [string] $IdentityName, [string] $Path, [string] $DeliveryFolderRefusal)
    $problems = @()
    $mine = @($Accounts | Where-Object { $_.Name -eq $IdentityName })
    if ($mine.Count -ne 1) { return @("expected exactly one account named '$IdentityName', found $($mine.Count)") }
    $me = $mine[0]
    if (-not $me.DeliveryPath) { $problems += 'its DeliveryStore is NULL - NewDraft would fail with AccountHasNoDeliveryStore' }
    elseif ($me.DeliveryPath -ine $Path) { $problems += "its DeliveryStore is '$($me.DeliveryPath)', not '$Path'" }
    if (-not $me.DraftsOk -and $me.DraftsAbsent -ne $true) { $problems += 'its delivery store designates a Drafts folder that did not open' }
    if (-not [string]::IsNullOrEmpty($DeliveryFolderRefusal)) { $problems += "its delivery FOLDER is refused: $DeliveryFolderRefusal" }
    foreach ($other in @($Accounts | Where-Object { $_.Name -ne $IdentityName })) {
        if ($me.DeliveryStoreId -and $other.DeliveryStoreId -eq $me.DeliveryStoreId) { $problems += "it SHARES its delivery store with '$($other.Name)'" }
        if (-not $other.DeliveryPath) { $problems += "'$($other.Name)' has no delivery store" }
    }
    return $problems
}

# ---- The mint ----

# Why -Phase Mint may not prepare a mint, or $null when it may. The /PIM start that follows must mint: it
# would also process a pending ImportPRF, and what comes of that is not known; it opens a profile that
# exists already; and Outlook mints the file into ForcePSTPath, which must be set and exist.
function Get-MintPreflightRefusal {
    param([string] $ImportPrf, [bool] $MintProfileExists, [string] $MintProfileName, [string] $ForcePstPath, [bool] $ForcePstPathExists)
    if (-not [string]::IsNullOrWhiteSpace($ImportPrf)) {
        return ("an ImportPRF is pending ('$ImportPrf'), and the /PIM start would process it as well - which has not been measured. " +
            'Complete it first: start Outlook once on the default profile, then quit it gracefully (Testbed/host/Restart-Guest.ps1 -Execute -CancelLogonPrompt).')
    }
    if ($MintProfileExists) {
        return ("a profile named '$MintProfileName' already exists, and OUTLOOK.EXE /PIM opens an existing profile instead of minting one. " +
            'A profile has no free delete route; pick another -MintProfileName - or, if this route minted that profile''s store already, start it with /PIM and go on to -Phase CaptureMint.')
    }
    if ([string]::IsNullOrWhiteSpace($ForcePstPath)) {
        return 'ForcePSTPath is not set, so Outlook would mint the store under Documents\Outlook Files. New-TierProfile.ps1 -Execute writes it.'
    }
    if (-not $ForcePstPathExists) { return "ForcePSTPath '$ForcePstPath' is not a directory that exists." }
    return $null
}

# Stores: objects with FilePath and IsDefault, every store of the running mint profile. The minted store is
# the one store that a /PIM profile holds, its default, and a new file in ForcePSTPath. Anything else
# refuses.
function Select-MintedStore {
    param([object[]] $Stores, [string[]] $PstsBefore, [string] $ForcePstPath)
    $all = @($Stores | Where-Object { $null -ne $_ })
    if ($all.Count -ne 1) {
        return [pscustomobject]@{ Row = $null; Refusal = "the mint profile holds $($all.Count) store(s), and a profile /PIM just made holds exactly the one it minted - something else is attached, so refusing to guess which" }
    }
    $s = $all[0]
    if ($s.IsDefault -ne $true) { return [pscustomobject]@{ Row = $null; Refusal = "its one store, '$($s.FilePath)', is not the profile's default store" } }
    if ([string]::IsNullOrWhiteSpace($s.FilePath)) { return [pscustomobject]@{ Row = $null; Refusal = 'its one store has no file path - it is not a PST' } }
    $dir = [IO.Path]::GetDirectoryName($s.FilePath)
    if ([string]::IsNullOrWhiteSpace($ForcePstPath) -or -not [string]::Equals($dir.TrimEnd('\'), $ForcePstPath.TrimEnd('\'), [StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ Row = $null; Refusal = "its store '$($s.FilePath)' is not in ForcePSTPath '$ForcePstPath', where Outlook mints" }
    }
    $name = [IO.Path]::GetFileName($s.FilePath)
    foreach ($b in @($PstsBefore)) {
        if ($null -ne $b -and [string]::Equals([string]$b, $name, [StringComparison]::OrdinalIgnoreCase)) {
            return [pscustomobject]@{ Row = $null; Refusal = "'$name' was in ForcePSTPath before the /PIM start - it is not a store that start minted" }
        }
    }
    return [pscustomobject]@{ Row = $s; Refusal = $null }
}

# Folders: objects with Path and Items (an [int], or $null when the count would not read). A script attaches
# only a store without items to a second profile: with items in it, it might be somebody's mailbox. A count
# that would not read, or a walk that stopped at its limit, proves nothing.
function Get-MintItemsRefusal {
    param([object[]] $Folders, [bool] $Truncated)
    $all = @($Folders | Where-Object { $null -ne $_ })
    if ($all.Count -eq 0) { return 'no folder of it was counted at all' }
    $unread = @($all | Where-Object { $null -eq $_.Items })
    if ($unread.Count -gt 0) { return ("the item count of {0} folder(s) would not read ({1}), so nothing proves the store is empty" -f $unread.Count, (($unread | ForEach-Object { $_.Path }) -join ', ')) }
    $held = @($all | Where-Object { $_.Items -gt 0 })
    if ($held.Count -gt 0) {
        return ("it already holds items ({0}), and a store with items is never attached to a second profile by script" -f (($held | ForEach-Object { '{0}={1}' -f $_.Path, $_.Items }) -join ', '))
    }
    if ($Truncated) { return 'the folder walk stopped at its limit before it had counted every folder' }
    return $null
}

# Where the identity store is: -PstPath when given, else the minted file that CaptureMint recorded.
function Resolve-IdentityPstPath {
    param([string] $BoundPath, $MintRecord)
    if (-not [string]::IsNullOrWhiteSpace($BoundPath)) { return [pscustomobject]@{ Path = $BoundPath; Source = '-PstPath'; Refusal = $null } }
    if ($null -ne $MintRecord -and $null -ne $MintRecord.PSObject.Properties['MintedPath'] -and -not [string]::IsNullOrWhiteSpace([string]$MintRecord.MintedPath)) {
        return [pscustomobject]@{ Path = [string]$MintRecord.MintedPath; Source = 'the mint record'; Refusal = $null }
    }
    return [pscustomobject]@{ Path = $null; Source = $null; Refusal = 'No identity store to work on: mint it first (-Phase Mint -Execute, start OUTLOOK.EXE /PIM, -Phase CaptureMint -Execute), which records its path - or pass -PstPath.' }
}

function Invoke-SelfTest {
    Start-SelfTest
    $tokens = @{ '{{PROFILE_NAME}}' = 'OutlookAI-Tier'; '{{ACCOUNT_NAME}}' = 'OutlookAI identity sink'; '{{POP3_HOST}}' = '127.0.0.1'; '{{SMTP_HOST}}' = '127.0.0.1'
                 '{{POP3_USER}}' = 'identity'; '{{EMAIL_ADDRESS}}' = 'identity@vm.invalid'; '{{DISPLAY_NAME}}' = 'OutlookAI Identity'; '{{POP3_PORT}}' = '110'; '{{SMTP_PORT}}' = '25' }
    $template = [IO.File]::ReadAllText($TemplatePath)
    $prf = Get-RenderedIdentityPrf -TemplateText $template -Tokens $tokens
    # String.Contains and never -like: a .prf header stands in brackets, and -like reads those as a
    # character class.
    Assert-SelfTestTrue 'rendered .prf appends to the tier profile' ($prf.Contains("ProfileName=OutlookAI-Tier`r`n") -and $prf.Contains("OverwriteProfile=Append`r`n"))
    Assert-SelfTestTrue 'rendered .prf names no DefaultStore' (-not $prf.Contains('DefaultStore='))
    Assert-SelfTestTrue 'rendered .prf lists no service (no PST, no second address book)' ([regex]::Matches($prf, '(?m)^Service\d+=').Count -eq 0)
    Assert-SelfTestTrue 'rendered .prf carries exactly one internet account, POP3' ($prf.Contains("Account1=I_Mail`r`n") -and -not $prf.Contains('Account2='))
    Assert-SelfTestTrue 'rendered .prf carries the identity address and is not the default account' ($prf.Contains("EmailAddress=identity@vm.invalid`r`n") -and $prf.Contains("DefaultAccount=FALSE`r`n"))
    Assert-SelfTestTrue 'rendered .prf is CRLF throughout' (-not ($prf -replace "`r`n", '').Contains("`n"))
    $threw = $false; try { $null = Get-RenderedIdentityPrf -TemplateText 'X={{MISSING_TOKEN}}' -Tokens @{} } catch { $threw = $true }
    Assert-SelfTestTrue 'an unsubstituted token refuses' $threw

    $hex = '0000000038A1BB1005E5101AA1BB08002B2A56C200006D737073742E646C6C00000000004E495441F9BFB80100AA0037D96E00000000'
    $pathBytes = [Text.Encoding]::Unicode.GetBytes('C:\OutlookAI-Tier\identity.pst')
    $eid = [byte[]]((ConvertFrom-HexString $hex) + $pathBytes + [byte[]](0, 0))
    Assert-SelfTestTrue 'hex round-trips' ((ConvertTo-HexString (ConvertFrom-HexString 'A0ff01')) -eq 'A0FF01')
    $threw = $false; try { $null = ConvertFrom-HexString 'ABC' } catch { $threw = $true }
    Assert-SelfTestTrue 'odd-length hex refuses' $threw
    Assert-SelfTestTrue 'a PST EntryID naming the path is accepted' (Test-StoreEntryIdNamesPath -EntryId $eid -Path 'c:\outlookai-tier\IDENTITY.pst')
    Assert-SelfTestTrue 'a PST EntryID naming another path is refused' (-not (Test-StoreEntryIdNamesPath -EntryId $eid -Path 'C:\OutlookAI-Tier\Outlook.pst'))

    $rows = @([pscustomobject]@{ KeyName = '00000001'; Clsid = $Pop3Clsid; Email = 'tier@vm.invalid' },
              [pscustomobject]@{ KeyName = '00000002'; Clsid = '{ED475414-B0D6-11D2-8C3B-00104B2A6676}'; Email = $null },
              [pscustomobject]@{ KeyName = '00000004'; Clsid = $Pop3Clsid; Email = 'identity@vm.invalid' })
    Assert-SelfTestTrue 'the one POP3 account with the address is selected' ((Select-IdentityAccountRow -Rows $rows -Email 'identity@vm.invalid').Row.KeyName -eq '00000004')
    Assert-SelfTestTrue 'no such account refuses' ($null -ne (Select-IdentityAccountRow -Rows $rows -Email 'nobody@vm.invalid').Refusal)
    Assert-SelfTestTrue 'the match is case-sensitive, as the tests compare it' ($null -ne (Select-IdentityAccountRow -Rows $rows -Email 'IDENTITY@vm.invalid').Refusal)
    $dupes = @($rows) + @([pscustomobject]@{ KeyName = '00000006'; Clsid = $Pop3Clsid; Email = 'identity@vm.invalid' })
    Assert-SelfTestTrue 'two accounts with the address refuse' ($null -ne (Select-IdentityAccountRow -Rows $dupes -Email 'identity@vm.invalid').Refusal)
    $notPop = @([pscustomobject]@{ KeyName = '00000004'; Clsid = '{ED475420-B0D6-11D2-8C3B-00104B2A6676}'; Email = 'identity@vm.invalid' })
    Assert-SelfTestTrue 'a non-POP3 account with the address refuses' ($null -ne (Select-IdentityAccountRow -Rows $notPop -Email 'identity@vm.invalid').Refusal)

    $tier = [pscustomobject]@{ Name = 'OutlookAI tier sink'; DeliveryPath = 'C:\OutlookAI-Tier\Outlook.pst'; DeliveryStoreId = 'AA'; DraftsOk = $true }
    $good = [pscustomobject]@{ Name = 'OutlookAI identity sink'; DeliveryPath = 'C:\OutlookAI-Tier\identity.pst'; DeliveryStoreId = 'BB'; DraftsOk = $true }
    $shared = [pscustomobject]@{ Name = 'OutlookAI identity sink'; DeliveryPath = 'C:\OutlookAI-Tier\Outlook.pst'; DeliveryStoreId = 'AA'; DraftsOk = $true }
    $null1 = [pscustomobject]@{ Name = 'OutlookAI identity sink'; DeliveryPath = $null; DeliveryStoreId = $null; DraftsOk = $false }
    Assert-SelfTestTrue 'own store, distinct from the tier account''s: no problems' ((@(Get-IdentityVerdict -Accounts @($tier, $good) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst')).Count -eq 0)
    Assert-SelfTestTrue 'bound to the tier store (what the .prf alone produces): refused' ((@(Get-IdentityVerdict -Accounts @($tier, $shared) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst')).Count -gt 0)
    Assert-SelfTestTrue 'NULL delivery store: refused' ((@(Get-IdentityVerdict -Accounts @($tier, $null1) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst')).Count -gt 0)
    Assert-SelfTestTrue 'identity account missing: refused' ((@(Get-IdentityVerdict -Accounts @($tier) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst')).Count -gt 0)

    # The delivery folder. The PST's hidden root is node 0x122, so its EntryID ends in 22010000.
    $uid = '0000000038A1BB1005E5101AA1BB08002B2A56C2'
    $rootHex = $uid + '22010000'
    Assert-SelfTestTrue 'a PST folder EntryID carries its node id in its last four bytes, little-endian' ((Get-PstFolderNid (ConvertFrom-HexString $rootHex)) -eq 0x122)
    Assert-SelfTestTrue 'an EntryID of another shape has no PST node id' ($null -eq (Get-PstFolderNid (ConvertFrom-HexString ('00' * 46))))
    $why = Get-DeliveryFolderRefusal -EntryIdHex $rootHex -Name '' -Visible $false
    Assert-SelfTestTrue 'the PST''s root folder is refused, by name' ($null -ne $why -and $why.Contains('non-IPM ROOT'))
    Assert-SelfTestTrue 'even if it were named and reported visible' ($null -ne (Get-DeliveryFolderRefusal -EntryIdHex $rootHex -Name 'Inbox' -Visible $true))
    Assert-SelfTestTrue 'Top of Outlook data file is not an Inbox either' ((Get-DeliveryFolderRefusal -EntryIdHex ($uid + '22800000') -Name 'identity@vm.invalid' -Visible $true).Contains('IPM subtree root'))
    Assert-SelfTestTrue 'nor the search root' ($null -ne (Get-DeliveryFolderRefusal -EntryIdHex ($uid + '42800000') -Name 'Search Root' -Visible $true))
    Assert-SelfTestTrue 'no Inbox at all is refused, and says why' ((Get-DeliveryFolderRefusal -EntryIdHex '' -Name '' -Visible $false).Contains('FOLDER_IPM_INBOX_VALID'))
    $inboxHex = $uid + 'A2800000'
    Assert-SelfTestTrue 'a named, visible folder of its own is accepted' ($null -eq (Get-DeliveryFolderRefusal -EntryIdHex $inboxHex -Name 'Inbox' -Visible $true))
    Assert-SelfTestTrue 'a nameless one is refused' ($null -ne (Get-DeliveryFolderRefusal -EntryIdHex $inboxHex -Name ' ' -Visible $true))
    Assert-SelfTestTrue 'an invisible one is refused' ($null -ne (Get-DeliveryFolderRefusal -EntryIdHex $inboxHex -Name 'Inbox' -Visible $false))
    Assert-SelfTestTrue 'a visibility nobody established is refused' ($null -ne (Get-DeliveryFolderRefusal -EntryIdHex $inboxHex -Name 'Inbox' -Visible $null))
    Assert-SelfTestTrue 'hex that is not hex is refused' ($null -ne (Get-DeliveryFolderRefusal -EntryIdHex 'XYZ1' -Name 'Inbox' -Visible $true))
    Assert-SelfTestTrue 'a folder whose parent chain reaches the root folder is visible' (Test-FolderIsVisible -Name 'Inbox' -AncestorEntryIds @('ROOT') -RootEntryId 'root')
    Assert-SelfTestTrue 'at any depth' (Test-FolderIsVisible -Name 'Projects' -AncestorEntryIds @('INBOX', 'ROOT') -RootEntryId 'ROOT')
    Assert-SelfTestTrue 'a chain that ends before the root is not' (-not (Test-FolderIsVisible -Name 'Inbox' -AncestorEntryIds @('NONIPMROOT', $null) -RootEntryId 'ROOT'))
    Assert-SelfTestTrue 'nor a nameless folder, nor one whose root would not read' ((-not (Test-FolderIsVisible -Name '' -AncestorEntryIds @('ROOT') -RootEntryId 'ROOT')) -and (-not (Test-FolderIsVisible -Name 'Inbox' -AncestorEntryIds @('ROOT') -RootEntryId '')))
    # What Verify's job said of that folder.
    Assert-SelfTestTrue 'a folder that Outlook reported, named and visible, is accepted' ($null -eq (Get-ReportedFolderRefusal -Lines @('STORE|x|y', "DFOLDER|Inbox|ROOT|ROOT", 'ACCOUNT|a') -EntryIdHex $inboxHex))
    Assert-SelfTestTrue 'one that it reported outside the folder tree is refused' ([string](Get-ReportedFolderRefusal -Lines @('DFOLDER|Inbox|ROOT|NONIPMROOT,') -EntryIdHex $inboxHex)).Contains('folder tree')
    Assert-SelfTestTrue 'one that would not open is refused, with what Outlook said' ([string](Get-ReportedFolderRefusal -Lines @('DFOLDER-ERR|no such object') -EntryIdHex $inboxHex)).Contains('no such object')
    Assert-SelfTestTrue 'one of which it said nothing is refused' ([string](Get-ReportedFolderRefusal -Lines @('STORE|x|y', 'ACCOUNT|a') -EntryIdHex $inboxHex)).Contains('did not say')
    Assert-SelfTestTrue 'and so is an account that has none' ([string](Get-ReportedFolderRefusal -Lines @() -EntryIdHex '')).Contains('at all')
    Assert-SelfTestTrue 'a delivery-folder refusal fails the verdict' ((@(Get-IdentityVerdict -Accounts @($tier, $good) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst' -DeliveryFolderRefusal $why) -join ' ').Contains('delivery FOLDER'))
    $absentDrafts = [pscustomobject]@{ Name = 'OutlookAI identity sink'; DeliveryPath = 'C:\OutlookAI-Tier\identity.pst'; DeliveryStoreId = 'BB'; DraftsOk = $false; DraftsAbsent = $true }
    Assert-SelfTestTrue 'Drafts not designated is not a failure - new_draft makes it' ((@(Get-IdentityVerdict -Accounts @($tier, $absentDrafts) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst')).Count -eq 0)
    $brokenDrafts = [pscustomobject]@{ Name = 'OutlookAI identity sink'; DeliveryPath = 'C:\OutlookAI-Tier\identity.pst'; DeliveryStoreId = 'BB'; DraftsOk = $false; DraftsAbsent = $false }
    Assert-SelfTestTrue 'a designated Drafts that will not open is' ((@(Get-IdentityVerdict -Accounts @($tier, $brokenDrafts) -IdentityName 'OutlookAI identity sink' -Path 'C:\OutlookAI-Tier\identity.pst')).Count -gt 0)

    # The mint. Each refusal has its control beside it.
    $minted = 'C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst'
    $before = @('Outlook Data File - CorpusProfile.pst', 'Outlook.pst')
    Assert-SelfTestTrue 'the mint preflight passes a guest with no import pending, a new profile name and ForcePSTPath there (the control)' ($null -eq (Get-MintPreflightRefusal -ImportPrf '' -MintProfileExists $false -MintProfileName 'IdentityMint' -ForcePstPath 'C:\OutlookAI-Tier' -ForcePstPathExists $true))
    $why = Get-MintPreflightRefusal -ImportPrf 'C:\OutlookAI-Tier\identity-account.prf' -MintProfileExists $false -MintProfileName 'IdentityMint' -ForcePstPath 'C:\OutlookAI-Tier' -ForcePstPathExists $true
    Assert-SelfTestTrue 'a pending ImportPRF refuses the mint, and says how to complete it' ($null -ne $why -and $why.Contains('ImportPRF') -and $why.Contains('-CancelLogonPrompt'))
    Assert-SelfTestTrue 'a mint profile that already exists refuses (/PIM would open it, not mint)' ((Get-MintPreflightRefusal -ImportPrf '' -MintProfileExists $true -MintProfileName 'IdentityMint' -ForcePstPath 'C:\OutlookAI-Tier' -ForcePstPathExists $true).Contains('already exists'))
    Assert-SelfTestTrue 'no ForcePSTPath refuses' ($null -ne (Get-MintPreflightRefusal -ImportPrf '' -MintProfileExists $false -MintProfileName 'IdentityMint' -ForcePstPath '' -ForcePstPathExists $false))
    Assert-SelfTestTrue 'a ForcePSTPath that is not there refuses' ($null -ne (Get-MintPreflightRefusal -ImportPrf '' -MintProfileExists $false -MintProfileName 'IdentityMint' -ForcePstPath 'C:\Nowhere' -ForcePstPathExists $false))

    $one = @([pscustomobject]@{ FilePath = $minted; IsDefault = $true })
    Assert-SelfTestTrue 'the minted store is found: the one default store, a new file in ForcePSTPath (the control)' ((Select-MintedStore -Stores $one -PstsBefore $before -ForcePstPath 'C:\OutlookAI-Tier').Row.FilePath -eq $minted)
    Assert-SelfTestTrue 'and ForcePSTPath compares without its case or a trailing backslash' ($null -eq (Select-MintedStore -Stores $one -PstsBefore $before -ForcePstPath 'c:\outlookai-tier\').Refusal)
    $two = @($one) + @([pscustomobject]@{ FilePath = 'C:\OutlookAI-Tier\Outlook.pst'; IsDefault = $false })
    Assert-SelfTestTrue 'a mint profile holding two stores refuses' ($null -ne (Select-MintedStore -Stores $two -PstsBefore $before -ForcePstPath 'C:\OutlookAI-Tier').Refusal)
    Assert-SelfTestTrue 'a store that is not the default refuses' ($null -ne (Select-MintedStore -Stores @([pscustomobject]@{ FilePath = $minted; IsDefault = $false }) -PstsBefore $before -ForcePstPath 'C:\OutlookAI-Tier').Refusal)
    Assert-SelfTestTrue 'a store outside ForcePSTPath refuses' ($null -ne (Select-MintedStore -Stores @([pscustomobject]@{ FilePath = 'C:\Users\vmadmin\Documents\Outlook Files\Outlook.pst'; IsDefault = $true }) -PstsBefore $before -ForcePstPath 'C:\OutlookAI-Tier').Refusal)
    $old = Select-MintedStore -Stores @([pscustomobject]@{ FilePath = 'C:\OutlookAI-Tier\OUTLOOK.PST'; IsDefault = $true }) -PstsBefore $before -ForcePstPath 'C:\OutlookAI-Tier'
    Assert-SelfTestTrue 'a file that was there before the start - the tier store, say - refuses, whatever its case' ($null -ne $old.Refusal -and $old.Refusal.Contains('before the /PIM start'))
    Assert-SelfTestTrue 'no store at all refuses' ($null -ne (Select-MintedStore -Stores @() -PstsBefore $before -ForcePstPath 'C:\OutlookAI-Tier').Refusal)

    $empty = @('Deleted Items', 'Inbox', 'Outbox', 'Sent Items', 'Calendar', 'Contacts', 'Journal', 'Notes', 'Tasks', 'Drafts', 'RSS Feeds') | ForEach-Object { [pscustomobject]@{ Path = $_; Items = 0 } }
    Assert-SelfTestTrue 'a minted store whose every folder is empty may be attached (the control)' ($null -eq (Get-MintItemsRefusal -Folders $empty -Truncated $false))
    $withItem = @($empty) + @([pscustomobject]@{ Path = 'Inbox/Sub'; Items = 1 })
    $why = Get-MintItemsRefusal -Folders $withItem -Truncated $false
    Assert-SelfTestTrue 'one item anywhere refuses, and names the folder' ($null -ne $why -and $why.Contains('Inbox/Sub=1'))
    Assert-SelfTestTrue 'a count that would not read refuses' ($null -ne (Get-MintItemsRefusal -Folders (@($empty) + @([pscustomobject]@{ Path = 'Calendar'; Items = $null })) -Truncated $false))
    Assert-SelfTestTrue 'a walk that stopped at its limit refuses' ($null -ne (Get-MintItemsRefusal -Folders $empty -Truncated $true))
    Assert-SelfTestTrue 'no folder counted refuses' ($null -ne (Get-MintItemsRefusal -Folders @() -Truncated $false))

    $record = [pscustomobject]@{ MintProfile = 'IdentityMint'; MintedPath = $minted }
    Assert-SelfTestTrue 'the identity store is the minted file the record names, when -PstPath is not given' ((Resolve-IdentityPstPath -BoundPath '' -MintRecord $record).Path -eq $minted)
    Assert-SelfTestTrue '-PstPath wins over the record' ((Resolve-IdentityPstPath -BoundPath 'D:\x.pst' -MintRecord $record).Path -eq 'D:\x.pst')
    Assert-SelfTestTrue 'a record from -Phase Mint alone - nothing minted yet - refuses' ($null -ne (Resolve-IdentityPstPath -BoundPath '' -MintRecord ([pscustomobject]@{ MintProfile = 'IdentityMint' })).Refusal)
    Assert-SelfTestTrue 'no record and no -PstPath refuses: there is no default path' ($null -ne (Resolve-IdentityPstPath -BoundPath '' -MintRecord $null).Refusal)
    # The same rule that refuses an AddStoreEx store's root accepts the Inbox of a minted store.
    Assert-SelfTestTrue 'the minted store''s Inbox (node 0x8082) is a delivery folder nothing refuses' ($null -eq (Get-DeliveryFolderRefusal -EntryIdHex '0000000006BC1DA715E59C419E92901D3513E13682800000' -Name 'Inbox' -Visible $true))

    Write-Host ''
    Write-Host 'The guest halves - the import, AddStoreEx, the COM reads and whether Outlook honours the bound values - are what -Phase proves, not this.'
    exit (Complete-SelfTest)
}

if ($SelfTest) { Invoke-SelfTest }
if (-not $Phase) { throw 'Pass -Phase Mint|CaptureMint|Import|CaptureStore|Bind|Verify, or -SelfTest.' }

# ---- Only on a guest from here ----
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser

# The mint record: what Mint found in ForcePSTPath, and what CaptureMint found minted. $null when there is
# none; a record that will not read refuses, and is not taken for none.
function Read-MintRecord {
    if (-not (Test-Path -LiteralPath $MintRecordPath)) { return $null }
    try { return (Get-Content -LiteralPath $MintRecordPath -Raw | ConvertFrom-Json) }
    catch { throw "The mint record at $MintRecordPath would not read: $($_.Exception.Message)" }
}

if (@('CaptureStore', 'Bind', 'Verify') -contains $Phase) {
    $resolvedPst = Resolve-IdentityPstPath -BoundPath $PstPath -MintRecord (Read-MintRecord)
    if ($resolvedPst.Refusal) { throw "REFUSING: $($resolvedPst.Refusal)" }
    $PstPath = $resolvedPst.Path
    Say "identity store: $PstPath (from $($resolvedPst.Source))"
}

# What a store offers an account to deliver into, read without the lookups that create folders. The Inbox is
# asked for only when the store's PR_VALID_FOLDER_MASK proves it: on a PST that AddStoreEx made,
# GetDefaultFolder(6) hands back the hidden root folder.
function Read-DeliveryTarget {
    param($Store)
    $accessor = $Store.PropertyAccessor
    $mask = $null
    try { $mask = [int]$accessor.GetProperty($ValidFolderMaskSchema) } catch { $mask = $null }
    if ($null -eq $mask) { throw "The store's PR_VALID_FOLDER_MASK would not read, so nothing proves whether it has an Inbox. Refusing to capture." }
    $inboxHex = ''; $inboxName = ''; $inboxVisible = $false; $draftsHex = ''
    if (($mask -band $FolderIpmInboxValid) -ne 0) {
        $inbox = $Store.GetDefaultFolder(6)
        $inboxHex = [string]$inbox.EntryID
        $inboxName = [string]$inbox.Name
        $rootId = [string]$Store.GetRootFolder().EntryID
        $ancestors = New-Object System.Collections.Generic.List[object]
        $parent = $null
        try { $parent = $inbox.Parent } catch { $parent = $null }
        for ($depth = 0; $depth -lt 32 -and $null -ne $parent; $depth++) {
            $parentId = $null
            try { $parentId = [string]$parent.EntryID } catch { $parentId = $null }
            $ancestors.Add($parentId)
            if ($null -eq $parentId -or $parentId -ieq $rootId) { break }
            try { $parent = $parent.Parent } catch { $parent = $null }
        }
        $inboxVisible = Test-FolderIsVisible -Name $inboxName -AncestorEntryIds $ancestors.ToArray() -RootEntryId $rootId
        # Drafts by its designation: GetDefaultFolder(16) creates one in a PST that lacks it.
        try { $draftsHex = [string]$inbox.PropertyAccessor.BinaryToString($inbox.PropertyAccessor.GetProperty($DraftsEntryIdSchema)) } catch { $draftsHex = '' }
    }
    if (-not $draftsHex) {
        try { $draftsHex = [string]$accessor.BinaryToString($accessor.GetProperty($DraftsEntryIdSchema)) } catch { $draftsHex = '' }
    }
    return [pscustomobject]@{
        Mask = $mask; InboxDesignated = (($mask -band $FolderIpmInboxValid) -ne 0)
        InboxEntryID = $inboxHex; InboxName = $inboxName; InboxVisible = $inboxVisible; DraftsEntryID = $draftsHex
    }
}

# Every folder under a store's root, breadth first, with its item count. It reads Folders and Items.Count
# only, and no lookup that creates anything. What will not read is recorded as $null, and a walk that stops
# at its limits as truncated; Get-MintItemsRefusal refuses both.
function Get-FolderItemCounts {
    param($Root, [int] $MaxDepth = 8, [int] $MaxFolders = 500)
    $rows = New-Object System.Collections.Generic.List[object]
    $truncated = $false
    $rootCount = $null
    try { $rootCount = [int]$Root.Items.Count } catch { $rootCount = $null }
    $rows.Add([pscustomobject]@{ Path = '(the root folder)'; Items = $rootCount })
    $queue = New-Object System.Collections.Generic.Queue[object]
    $queue.Enqueue(@($Root, '', 0))
    while ($queue.Count -gt 0 -and -not $truncated) {
        $entry = $queue.Dequeue()
        $folder = $entry[0]; $path = [string]$entry[1]; $depth = [int]$entry[2]
        $children = $null
        try { $children = $folder.Folders } catch { $children = $null }
        if ($null -eq $children) { $rows.Add([pscustomobject]@{ Path = "$path (its subfolders)"; Items = $null }); continue }
        for ($i = 1; $i -le $children.Count; $i++) {
            if ($rows.Count -ge $MaxFolders) { $truncated = $true; break }
            $child = $children.Item($i)
            $name = [string]$child.Name
            $childPath = $name
            if ($path) { $childPath = "$path/$name" }
            $count = $null
            try { $count = [int]$child.Items.Count } catch { $count = $null }
            $rows.Add([pscustomobject]@{ Path = $childPath; Items = $count })
            if ($depth + 1 -lt $MaxDepth) { $queue.Enqueue(@($child, $childPath, ($depth + 1))) }
            else {
                # At the depth limit: a folder that has subfolders, or will not say, is a part of the store
                # that this walk did not count.
                $below = -1
                try { $below = [int]$child.Folders.Count } catch { $below = -1 }
                if ($below -ne 0) { $truncated = $true }
            }
        }
    }
    return [pscustomobject]@{ Folders = $rows.ToArray(); Truncated = $truncated }
}

function Get-AccountRows {
    $mgr = Join-Path (Join-Path $ProfilesKey $ProfileName) $AcctMgrName
    if (-not (Test-Path -LiteralPath $mgr)) { throw "Profile '$ProfileName' has no account manager key ($mgr). Does the profile exist?" }
    $rows = @()
    foreach ($k in Get-ChildItem -LiteralPath $mgr) {
        $rows += [pscustomobject]@{
            KeyName = $k.PSChildName; KeyPath = $k.PSPath; Clsid = $k.GetValue('clsid'); Email = $k.GetValue('Email')
            AccountName = $k.GetValue('Account Name'); StoreBytes = $k.GetValue($StoreValue); FolderBytes = $k.GetValue($FolderValue)
        }
    }
    return $rows
}

function Show-Accounts {
    foreach ($r in Get-AccountRows) {
        if ($r.Clsid -ne $Pop3Clsid) { continue }
        Say ("  account {0}: '{1}' Email='{2}'" -f $r.KeyName, $r.AccountName, $r.Email)
        Say ("      {0} = {1}" -f $StoreValue, (ConvertTo-HexString $r.StoreBytes))
        Say ("      {0} = {1}" -f $FolderValue, (ConvertTo-HexString $r.FolderBytes))
    }
}

switch ($Phase) {
    'Mint' {
        Assert-OutlookNotRunning $OutlookRewritesProfileWhy
        $importPrf = ''
        if (Test-Path -LiteralPath $SetupKey) { $importPrf = [string](Get-ItemProperty -LiteralPath $SetupKey).ImportPRF }
        $profileExists = Test-Path -LiteralPath (Join-Path $ProfilesKey $MintProfileName)
        $force = ''
        if (Test-Path -LiteralPath $OutlookKey) { $force = [Environment]::ExpandEnvironmentVariables([string](Get-ItemProperty -LiteralPath $OutlookKey).ForcePSTPath) }
        $forceExists = (-not [string]::IsNullOrWhiteSpace($force)) -and (Test-Path -LiteralPath $force -PathType Container)
        $refusal = Get-MintPreflightRefusal -ImportPrf $importPrf -MintProfileExists $profileExists -MintProfileName $MintProfileName -ForcePstPath $force -ForcePstPathExists $forceExists
        if ($refusal) { throw "REFUSING to prepare the mint: $refusal" }
        $before = @(Get-ChildItem -LiteralPath $force -Filter '*.pst' -File | ForEach-Object { $_.Name })
        Say "mint profile '$MintProfileName' (does not exist yet); ForcePSTPath '$force' holds $($before.Count) PST(s): $($before -join ', ')"
        if (-not $Execute) { Say "Dry run. Would record that in $MintRecordPath."; return }
        $record = [pscustomobject]@{ MintProfile = $MintProfileName; ForcePSTPath = $force; PstsBefore = $before; RecordedAt = (Get-Date).ToString('o') }
        Set-Content -LiteralPath $MintRecordPath -Value ($record | ConvertTo-Json) -Encoding UTF8
        Say "wrote $MintRecordPath"
        Say "NEXT: start  OUTLOOK.EXE /PIM $MintProfileName  in session 1 (Register-InteractiveTask.ps1) and let it settle ~90 s - it opens 'Outlook Today' with no dialog - then:"
        Say '  .\Add-IdentityAccount.ps1 -Phase CaptureMint -Execute'
    }
    'CaptureMint' {
        $record = Read-MintRecord
        if ($null -eq $record) { throw "No mint record at $MintRecordPath. Run -Phase Mint -Execute first, with Outlook closed." }
        if ([string]$record.MintProfile -ne $MintProfileName) { throw "The mint record is for profile '$($record.MintProfile)', not '$MintProfileName'." }
        $script:minted = $null
        Invoke-WithOutlookSession -Body {
            param($ns)
            if ($ns.CurrentProfileName -ne $MintProfileName) { throw "Outlook is on profile '$($ns.CurrentProfileName)', not the mint profile '$MintProfileName'. Start it as OUTLOOK.EXE /PIM $MintProfileName." }
            if ($ns.Accounts.Count -ne 0) { throw "The mint profile holds $($ns.Accounts.Count) account(s); a profile /PIM made holds none." }
            $defaultId = [string]$ns.DefaultStore.StoreID
            $rows = @()
            for ($i = 1; $i -le $ns.Stores.Count; $i++) {
                $s = $ns.Stores.Item($i)
                $rows += [pscustomobject]@{ FilePath = [string]$s.FilePath; IsDefault = ([string]$s.StoreID -eq $defaultId); Store = $s }
            }
            $sel = Select-MintedStore -Stores $rows -PstsBefore @($record.PstsBefore) -ForcePstPath ([string]$record.ForcePSTPath)
            if ($sel.Refusal) { throw "REFUSING: $($sel.Refusal)." }
            $store = $sel.Row.Store
            $script:minted = [pscustomobject]@{
                MintedPath = $sel.Row.FilePath; DisplayName = [string]$store.DisplayName
                Target = (Read-DeliveryTarget $store); Counts = (Get-FolderItemCounts -Root $store.GetRootFolder())
            }
        }
        $m = $script:minted
        $items = 0
        foreach ($f in @($m.Counts.Folders)) { if ($null -ne $f.Items) { $items += $f.Items } }
        Say ("minted store '{0}' at {1} (profile '{2}'): mask 0x{3:X}; Inbox designated={4}, name '{5}', visible={6}; Drafts {7}; {8} folder(s) counted, {9} item(s)" -f $m.DisplayName, $m.MintedPath, $MintProfileName, $m.Target.Mask, $m.Target.InboxDesignated, $m.Target.InboxName, $m.Target.InboxVisible, $(if ($m.Target.DraftsEntryID) { 'designated' } else { 'NOT designated' }), @($m.Counts.Folders).Count, $items)
        $refusal = Get-DeliveryFolderRefusal -EntryIdHex $m.Target.InboxEntryID -Name $m.Target.InboxName -Visible $m.Target.InboxVisible
        if ($refusal) { throw "REFUSING: the minted store's Inbox - $refusal. The mint route does not hold here; nothing was recorded." }
        $itemsRefusal = Get-MintItemsRefusal -Folders $m.Counts.Folders -Truncated $m.Counts.Truncated
        if ($itemsRefusal) { throw "REFUSING: $itemsRefusal. Nothing was recorded." }
        if (-not $Execute) { Say "Dry run. Would record '$($m.MintedPath)' in $MintRecordPath."; return }
        foreach ($p in @(@('MintedPath', $m.MintedPath), @('DisplayNameAfterMint', $m.DisplayName), @('ValidFolderMask', $m.Target.Mask), @('InboxName', $m.Target.InboxName), @('CapturedAt', (Get-Date).ToString('o')))) {
            $record | Add-Member -NotePropertyName $p[0] -NotePropertyValue $p[1] -Force
        }
        Set-Content -LiteralPath $MintRecordPath -Value ($record | ConvertTo-Json) -Encoding UTF8
        Say "recorded in $MintRecordPath - the phases from here take the identity store's path from it"
        Say 'NEXT, with Outlook still on the mint profile - name the store:'
        Say "  .\Rename-OutlookStore.ps1 -StoreFilePath '$($m.MintedPath)' -DisplayName $StoreDisplayName -Execute"
        Say 'THEN: quit Outlook gracefully - from the host, Testbed/host/Restart-Guest.ps1 -VMName <this guest> -Execute - and, Outlook closed:'
        Say '  .\Add-IdentityAccount.ps1 -Phase Import -Execute     (skip it if the identity account exists already)'
        Say 'THEN: start Outlook on the tier profile, and with it running:'
        Say "  .\Add-OutlookPstStore.ps1 -ProfileName $ProfileName -DisplayName $StoreDisplayName -Path '$($m.MintedPath)' -Execute"
        Say '  .\Add-IdentityAccount.ps1 -Phase CaptureStore -Execute'
    }
    'Import' {
        Assert-OutlookNotRunning $OutlookRewritesProfileWhy
        if (-not (Test-Path -LiteralPath (Join-Path $ProfilesKey $ProfileName))) { throw "REFUSING: profile '$ProfileName' does not exist. Build the tier profile first (New-TierProfile.ps1)." }
        $default = (Get-ItemProperty -LiteralPath $OutlookKey).DefaultProfile
        if ($default -ne $ProfileName) { throw "REFUSING: the default profile is '$default', not '$ProfileName'. Outlook imports at start-up into the profile it opens; make '$ProfileName' the default first (Set-DefaultOutlookProfile.ps1)." }
        $already = @(Get-AccountRows | Where-Object { $_.Email -is [string] -and $_.Email -ceq $EmailAddress })
        if ($already.Count -gt 0) { throw "REFUSING: an account with Email '$EmailAddress' already exists ($($already[0].KeyName)). An Append import is not known to be idempotent; go on to CaptureStore / Bind / Verify instead." }
        $tokens = @{ '{{PROFILE_NAME}}' = $ProfileName; '{{ACCOUNT_NAME}}' = $AccountName; '{{POP3_HOST}}' = $SinkHost; '{{SMTP_HOST}}' = $SinkHost; '{{POP3_USER}}' = $Pop3User
                     '{{EMAIL_ADDRESS}}' = $EmailAddress; '{{DISPLAY_NAME}}' = $DisplayName; '{{POP3_PORT}}' = $Pop3Port; '{{SMTP_PORT}}' = $SmtpPort }
        $prf = Get-RenderedIdentityPrf -TemplateText ([IO.File]::ReadAllText($TemplatePath)) -Tokens $tokens
        Say "profile $ProfileName (default), account '$AccountName' <$EmailAddress>, POP3 $SinkHost`:$Pop3Port, SMTP $SinkHost`:$SmtpPort"
        Say "would write $RenderedPrf, set $SetupKey\ImportPRF to it, and delete First-Run and FirstRun"
        if (-not $Execute) { Say 'Dry run. Nothing written.'; return }
        if (-not (Test-Path -LiteralPath $WorkDir)) { New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null }
        [IO.File]::WriteAllText($RenderedPrf, $prf, (New-Object Text.ASCIIEncoding))
        if ([IO.File]::ReadAllText($RenderedPrf) -ne $prf) { throw 'The .prf read back differently from what was written.' }
        Say "wrote $RenderedPrf ($($prf.Length) chars, ASCII, CRLF) and read it back byte-identical"
        if (-not (Test-Path -LiteralPath $SetupKey)) { New-Item -Path $SetupKey -Force | Out-Null }
        New-ItemProperty -LiteralPath $SetupKey -Name 'ImportPRF' -PropertyType String -Value $RenderedPrf -Force | Out-Null
        foreach ($n in @('First-Run', 'FirstRun')) {
            $sk = Get-Item -LiteralPath $SetupKey
            if (@($sk.GetValueNames()) -contains $n) { Remove-ItemProperty -LiteralPath $SetupKey -Name $n -Force; Say "deleted Setup\$n (ImportPRF is ignored while it exists)" }
            else { Say "Setup\$n already absent" }
        }
        if ((Get-ItemProperty -LiteralPath $SetupKey).ImportPRF -ne $RenderedPrf) { throw 'ImportPRF did not read back.' }
        Say 'NEXT: start Outlook once (it imports at start-up and deletes ImportPRF itself).'
        $minted = Resolve-IdentityPstPath -BoundPath $PstPath -MintRecord (Read-MintRecord)
        if ($minted.Refusal) {
            Say 'The identity store is not minted yet, and a /PIM start must not find an import pending - so let this start complete the import, quit Outlook gracefully (Restart-Guest.ps1 -Execute -CancelLogonPrompt), then:'
            Say '  .\Add-IdentityAccount.ps1 -Phase Mint -Execute'
        }
        else {
            Say 'Then, with it running:'
            Say "  .\Add-OutlookPstStore.ps1 -ProfileName $ProfileName -DisplayName $StoreDisplayName -Path '$($minted.Path)' -Execute"
            Say '  .\Add-IdentityAccount.ps1 -Phase CaptureStore -Execute'
        }
    }
    'CaptureStore' {
        $script:captured = $null
        Invoke-WithOutlookSession -Body {
            param($ns)
            if ($ns.CurrentProfileName -ne $ProfileName) { throw "Outlook is on profile '$($ns.CurrentProfileName)', not '$ProfileName'." }
            $target = [IO.Path]::GetFullPath($PstPath)
            $hit = $null
            for ($i = 1; $i -le $ns.Stores.Count; $i++) { $s = $ns.Stores.Item($i); if ($s.FilePath -and ($s.FilePath -ieq $target)) { $hit = $s } }
            if (-not $hit) { throw "No store in '$ProfileName' has FilePath '$target'. Run Add-OutlookPstStore.ps1 first." }
            if ($hit.DisplayName -cne $StoreDisplayName) { throw "The store at '$target' is named '$($hit.DisplayName)', not '$StoreDisplayName'. Name it first (Add-OutlookPstStore.ps1 renames)." }

            $t = Read-DeliveryTarget $hit
            $script:captured = [pscustomobject]@{
                FilePath = $hit.FilePath; DisplayName = $hit.DisplayName; StoreID = $hit.StoreID
                InboxEntryID = $t.InboxEntryID; InboxName = $t.InboxName; InboxVisible = $t.InboxVisible
                InboxDesignated = $t.InboxDesignated; DraftsEntryID = $t.DraftsEntryID; ValidFolderMask = $t.Mask
                Profile = $ns.CurrentProfileName; CapturedAt = (Get-Date).ToString('o')
            }
        }
        $c = $script:captured
        Say ("store '{0}' at {1}: StoreID {2} bytes; mask 0x{3:X}; Inbox designated={4}, EntryID {5} bytes, name '{6}', visible={7}; Drafts {8}" -f $c.DisplayName, $c.FilePath, ($c.StoreID.Length / 2), $c.ValidFolderMask, $c.InboxDesignated, ($c.InboxEntryID.Length / 2), $c.InboxName, $c.InboxVisible, $(if ($c.DraftsEntryID) { 'designated' } else { 'NOT designated' }))
        $refusal = Get-DeliveryFolderRefusal -EntryIdHex $c.InboxEntryID -Name $c.InboxName -Visible $c.InboxVisible
        if ($refusal) {
            throw ("REFUSING to capture '$($c.DisplayName)' as the identity account's delivery target: $refusal. " +
                'Bound to it, the account would file its POP3 mail where nobody can see it. A store AddStoreEx creates has no ' +
                'Inbox; the identity store is minted instead (-Phase Mint, then -Phase CaptureMint). Nothing was written.')
        }
        if (-not (Test-StoreEntryIdNamesPath -EntryId (ConvertFrom-HexString $c.StoreID) -Path $c.FilePath)) { throw 'The StoreID does not carry the PST path; refusing to record it.' }
        if (-not $Execute) { Say "Dry run. Would write $IdsPath."; return }
        Set-Content -LiteralPath $IdsPath -Value ($c | ConvertTo-Json) -Encoding UTF8
        Say "wrote $IdsPath"
        Say 'NEXT: close Outlook the one way the runbook allows - from the host, Testbed/host/Restart-Guest.ps1 -VMName <this guest> -Execute -CancelLogonPrompt (it cancels the identity logon dialog, quits gracefully, restarts unforced; never taskkill) - then:  .\Add-IdentityAccount.ps1 -Phase Bind -Execute'
    }
    'Bind' {
        Assert-OutlookNotRunning $OutlookRewritesProfileWhy
        if (-not (Test-Path -LiteralPath $IdsPath)) { throw "No capture at $IdsPath. Run -Phase CaptureStore -Execute first, with Outlook running." }
        $ids = Get-Content -LiteralPath $IdsPath -Raw | ConvertFrom-Json
        if ($ids.FilePath -ine [IO.Path]::GetFullPath($PstPath)) { throw "The capture is for '$($ids.FilePath)', not '$PstPath'." }
        $refusal = Get-DeliveryFolderRefusal -EntryIdHex $ids.InboxEntryID -Name $ids.InboxName -Visible $ids.InboxVisible
        if ($refusal) { throw "REFUSING to bind: the captured delivery folder - $refusal." }
        $storeBytes = ConvertFrom-HexString $ids.StoreID
        $folderBytes = ConvertFrom-HexString $ids.InboxEntryID
        if (-not (Test-StoreEntryIdNamesPath -EntryId $storeBytes -Path $ids.FilePath)) { throw 'The captured StoreID does not carry the PST path; refusing.' }
        $sel = Select-IdentityAccountRow -Rows (Get-AccountRows) -Email $EmailAddress
        if ($sel.Refusal) { throw "REFUSING: $($sel.Refusal)" }
        $row = $sel.Row
        Say "account $($row.KeyName) '$($row.AccountName)' <$EmailAddress>"
        Say ("  before: {0} = {1}" -f $StoreValue, (ConvertTo-HexString $row.StoreBytes))
        Say ("  before: {0} = {1}" -f $FolderValue, (ConvertTo-HexString $row.FolderBytes))
        if ((ConvertTo-HexString $row.StoreBytes) -eq $ids.StoreID.ToUpperInvariant() -and (ConvertTo-HexString $row.FolderBytes) -eq $ids.InboxEntryID.ToUpperInvariant()) { Say 'already bound to that store - nothing to write'; return }
        if (-not $Execute) { Say "Dry run. Would bind it to '$($ids.DisplayName)' ($($ids.FilePath))."; return }
        Set-ItemProperty -LiteralPath $row.KeyPath -Name $StoreValue -Value $storeBytes -Type Binary
        Set-ItemProperty -LiteralPath $row.KeyPath -Name $FolderValue -Value $folderBytes -Type Binary
        $back = Get-Item -LiteralPath $row.KeyPath
        if ((ConvertTo-HexString $back.GetValue($StoreValue)) -ne $ids.StoreID.ToUpperInvariant()) { throw "$StoreValue did not read back." }
        if ((ConvertTo-HexString $back.GetValue($FolderValue)) -ne $ids.InboxEntryID.ToUpperInvariant()) { throw "$FolderValue did not read back." }
        Say "  after:  bound to '$($ids.DisplayName)' - both values read back byte-identical"
        Say 'NEXT: with Outlook still closed, store the POP3 password it will otherwise prompt for:  .\New-TierProfile.ps1 -StoreSinkPassword -Execute'
        Say 'THEN: start Outlook, then  .\Add-IdentityAccount.ps1 -Phase Verify -TrySmtpAddress'
    }
    'Verify' {
        Say "registry, profile ${ProfileName}:"
        Show-Accounts
        # The identity account's delivery folder, as Outlook will use it: the bytes Bind wrote.
        $identityRow = $null
        foreach ($r in @(Get-AccountRows)) { if ($r.Clsid -eq $Pop3Clsid -and $r.Email -is [string] -and $r.Email -ceq $EmailAddress) { $identityRow = $r } }
        $folderHex = ''; $folderStoreHex = ''
        if ($null -ne $identityRow) { $folderHex = ConvertTo-HexString $identityRow.FolderBytes; $folderStoreHex = ConvertTo-HexString $identityRow.StoreBytes }
        # The COM reads run in a job with a deadline, one member per line, so that a read that blocks is
        # reported as that. As in Read-DeliveryTarget, no lookup here creates a folder.
        $job = Start-Job -ArgumentList @($ProfileName, $folderHex, $folderStoreHex) -ScriptBlock {
            param($want, $folderHex, $folderStoreHex)
            $mask = 'http://schemas.microsoft.com/mapi/proptag/0x35DF0003'
            $draftsTag = 'http://schemas.microsoft.com/mapi/proptag/0x36D70102'
            $ol = New-Object -ComObject Outlook.Application
            $ns = $ol.GetNamespace('MAPI')
            $null = $ns.GetDefaultFolder(6)
            "PROFILE|$($ns.CurrentProfileName)"
            for ($i = 1; $i -le $ns.Stores.Count; $i++) { $s = $ns.Stores.Item($i); "STORE|$($s.DisplayName)|$($s.FilePath)" }
            for ($i = 1; $i -le $ns.Accounts.Count; $i++) {
                $a = $ns.Accounts.Item($i)
                $name = $a.DisplayName
                $ds = $a.DeliveryStore
                if ($null -eq $ds) { "ACCOUNT|$name|$($a.AccountType)|||0|" }
                else {
                    $ok = 0; $dn = ''; $dh = ''
                    $m = $null
                    try { $m = [int]$ds.PropertyAccessor.GetProperty($mask) } catch { $m = $null }
                    if ($null -ne $m -and ($m -band 2) -ne 0) {
                        try { $ib = $ds.GetDefaultFolder(6); $dh = [string]$ib.PropertyAccessor.BinaryToString($ib.PropertyAccessor.GetProperty($draftsTag)) } catch { $dh = '' }
                    }
                    if (-not $dh) { try { $dh = [string]$ds.PropertyAccessor.BinaryToString($ds.PropertyAccessor.GetProperty($draftsTag)) } catch { $dh = '' } }
                    if ($dh) { try { $d = $ns.GetFolderFromID($dh, $ds.StoreID); $dn = $d.Name; $ok = 1 } catch { $dn = 'ERR ' + $_.Exception.Message } }
                    else { $dn = 'NOT DESIGNATED - new_draft makes it on first use'; $ok = 2 }
                    "ACCOUNT|$name|$($a.AccountType)|$($ds.DisplayName)|$($ds.FilePath)|$ok|$dn|$($ds.StoreID)"
                }
            }
            if ($folderHex) {
                try {
                    $df = $ns.GetFolderFromID($folderHex, $folderStoreHex)
                    $rootId = [string]$df.Store.GetRootFolder().EntryID
                    $chain = @()
                    $p = $null
                    try { $p = $df.Parent } catch { $p = $null }
                    for ($k = 0; $k -lt 32 -and $null -ne $p; $k++) {
                        $pe = ''
                        try { $pe = [string]$p.EntryID } catch { $pe = '' }
                        $chain += $pe
                        if (-not $pe -or $pe -ieq $rootId) { break }
                        try { $p = $p.Parent } catch { $p = $null }
                    }
                    "DFOLDER|$($df.Name)|$rootId|$($chain -join ',')"
                }
                catch { "DFOLDER-ERR|$($_.Exception.Message)" }
            }
        }
        $waited = [System.Diagnostics.Stopwatch]::StartNew()
        while ($waited.Elapsed.TotalSeconds -lt 180 -and $job.State -eq 'Running') { Start-Sleep -Seconds 2 }
        $lines = @(Receive-Job -Job $job 2>&1 | ForEach-Object { [string]$_ })
        if ($job.State -eq 'Running') { Stop-Job -Job $job; Remove-Job -Job $job -Force; throw "The COM read did not finish in 180 s. Last line: $($lines[-1])" }
        Remove-Job -Job $job -Force
        $accounts = @()
        $folderRefusal = Get-ReportedFolderRefusal -Lines $lines -EntryIdHex $folderHex
        foreach ($l in $lines) {
            $f = $l.Split('|')
            switch ($f[0]) {
                'PROFILE' { Say "COM: profile '$($f[1])'"; if ($f[1] -ne $ProfileName) { throw "Outlook is on '$($f[1])', not '$ProfileName'." } }
                'STORE' { Say "COM: store '$($f[1])'  $($f[2])" }
                'ACCOUNT' {
                    $acc = [pscustomobject]@{ Name = $f[1]; DeliveryPath = $(if ($f[4]) { $f[4] } else { $null }); DeliveryStoreId = $(if ($f.Count -gt 7) { $f[7] } else { $null }); DraftsOk = ($f[5] -eq '1'); DraftsAbsent = ($f[5] -eq '2') }
                    $accounts += $acc
                    $dsText = '<NULL>'; if ($f[4]) { $dsText = "'$($f[3])' ($($f[4]))" }
                    Say ("COM: account '{0}' type={1} DeliveryStore={2} Drafts={3}" -f $f[1], $f[2], $dsText, $(if ($f.Count -gt 6) { $f[6] } else { '' }))
                }
                'DFOLDER' { Say ("COM: the identity account delivers into '{0}' (PST node id {1})" -f $f[1], $(if ($null -ne (Get-PstFolderNid (ConvertFrom-HexString $folderHex))) { '0x{0:X}' -f (Get-PstFolderNid (ConvertFrom-HexString $folderHex)) } else { 'n/a' })) }
                default { Say "COM: $l" }
            }
        }
        $distinct = @($accounts | Where-Object { $_.DeliveryStoreId } | ForEach-Object { $_.DeliveryStoreId } | Sort-Object -Unique).Count
        Say "COM: $($accounts.Count) account(s), $distinct distinct delivery store(s)"
        $problems = @(Get-IdentityVerdict -Accounts $accounts -IdentityName $AccountName -Path ([IO.Path]::GetFullPath($PstPath)) -DeliveryFolderRefusal $folderRefusal)
        if ($TrySmtpAddress) {
            $sj = Start-Job -ScriptBlock {
                $ol = New-Object -ComObject Outlook.Application
                $ns = $ol.GetNamespace('MAPI')
                for ($i = 1; $i -le $ns.Accounts.Count; $i++) { $a = $ns.Accounts.Item($i); "SMTP|$($a.DisplayName)|reading"; "SMTP|$($a.DisplayName)|$($a.SmtpAddress)" }
            }
            $waited.Restart()
            while ($waited.Elapsed.TotalSeconds -lt 45 -and $sj.State -eq 'Running') { Start-Sleep -Seconds 2 }
            $sl = @(Receive-Job -Job $sj 2>&1 | ForEach-Object { [string]$_ })
            foreach ($l in $sl) { $f = $l.Split('|'); if ($f[2] -ne 'reading') { Say "COM: account '$($f[1])' SmtpAddress='$($f[2])'" } }
            if ($sj.State -eq 'Running') {
                Say 'COM: Account.SmtpAddress BLOCKED - the Object Model Guard prompt (antivirus reported out of date). Not a binding fault; the registry Email above is what Outlook stores.'
                Stop-Job -Job $sj
            }
            Remove-Job -Job $sj -Force -ErrorAction SilentlyContinue
        }
        if ($problems.Count -gt 0) {
            foreach ($p in $problems) { Say "FAIL: the identity account - $p" }
            exit 1
        }
        Say "OK: '$AccountName' delivers to its own store '$StoreDisplayName' ($PstPath), into a named, visible folder that is not the PST's root; its Drafts is designated and opens, or is not designated yet; and no other account shares the store."
        exit 0
    }
}
