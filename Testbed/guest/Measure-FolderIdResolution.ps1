# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    READ-ONLY measurement for the folder-ID follow-ups of Q131-Q136: what reading each store's top folder
    costs, whether two stores of the profile are one mailbox, which store entry a folder ID opens in -
    and an ID no folder has - and whether the subject-and-time probe that opens an index hit finds the
    test account's newest indexed items.

.DESCRIPTION
    RUN ON A GUEST, in session 1 through Testbed/guest/Register-InteractiveTask.ps1 -RunLevel Limited,
    with Outlook ALREADY RUNNING: it attaches to that Outlook and, unless -StartWithNoWindow asks for a
    cold read (below), never starts one. On the Exchange VM a start past Office's activation grace raises
    the activation wizard, so start it so only inside the grace. Windows PowerShell 5.1.

    -Section Roots (written for option (b) of the uncached Exchange store's ID). A store's ID is S and the
    provider UID at bytes 4..19 of its top folder's entry id - except an Exchange store Outlook does not
    cache, whose top folder OutlookComSession.GetStoreDetails did not read (a server round trip), so it got
    T and its whole StoreID. For every store this times, -Repeat + 1 times, what GetStoreDetails would pay:
    Stores.Item(i), the reads it always makes, Store.GetRootFolder() and the top folder's EntryID - each
    pass on a store object fetched afresh. The first pass is reported apart; a windowed Outlook's folder
    pane holds every store's top folder open, so NamespaceState says which Outlook it was. And it compares
    every store with every other by StoreID and by top-folder provider UID: Exchange automaps a mailbox the
    profile's account has Full Access to as a second, online entry beside the mailbox's own cached store
    (Docs/live-tier-on-the-vm.md section 4.4a) - one mailbox in two entries.

    -StartWithNoWindow (Q216 (5), decided 2026-11-30 on the maintainer's behalf: a cold read). When no Outlook
    runs in this session, the probe starts one through Outlook's class factory, as the MCP server's
    OutlookAutomation.CreateApplication does, so that COM starts it with -Embedding, with no window
    (Connect-RunningOutlook, ScriptHelpers.ps1); then, as OutlookComSession does, the namespace and its Logon on the
    default profile. In place of the server's settle wait (OutlookStartGuard) it reads nothing but the store count,
    once a second, until the profile's store list has stood still for 20 s (at most 180 s): Outlook adds the
    mailboxes Exchange maps in as it starts. Then it reads every store once, and that first read is a COLD one, as
    nothing has held any top folder open: the Roots lines give it as rootColdMs and storeColdMs. Without the switch
    it never starts an Outlook.

    -HostCut <folder> (the same decision's second half: a read with the server unreachable). After the Roots
    section the probe writes roots-done.txt into the folder and waits, up to -HostCutWaitSeconds, for the host's
    server-cut.txt: the host disconnects the VM's network adapter and then writes that file over PowerShell
    Direct, which needs no network. The probe reads the namespace's and every account's connection mode and the
    Roots section again ('unreachable'), writes unreachable-done.txt, waits for server-back.txt - the adapter
    connected again - and reads them a third time ('reconnected'). The host makes the folder; the four marker
    files are all the probe writes there.

    -Section FolderIds (the twin entries and the ID no folder has). For every store whose top folder has a
    46-byte Exchange entry id: that id, and the same id with its six counter bytes set to FF - the ID
    T2/LiveIds.UnknownFolderIdIn builds, which no folder has - are opened with GetFolderFromID, once with
    the id alone and once with each store's StoreID beside it. Each line says whether it opened, in WHICH
    store entry (its position, type and cached flag), and whether the opened folder's Name, DefaultItemType
    and item count read - a folder that opens and then answers nothing is not one.

    -Section IndexHits (the thread test that could not open its one index member). The test account's
    newest index rows, as LiveMailServiceTests.Thread_IndexPath_AndComFallback picks them - its store,
    newest received first, no attachment rows - and for each: its kind, its folder path, and what the
    subject-and-time probe the index-hit locator runs finds there (OutlookComSession.TryResolveByPath):
    how many items carry the subject, and how far their ReceivedTime, CreationTime and SentOn are from the
    row's received time. The hub comes from the staged live-test settings (StagedLiveTestSettings.ps1).

    PRINTED: positions, Exchange store types, cached flags, folder paths of the test account's mailbox,
    item classes, counts, seconds and HRESULTs. Never a store's name, an address, a StoreID, a UID, an
    entry id or a subject: those are compared through a short SHA-256 prefix, which says equal or not and
    nothing else.

    WHAT MAKES IT SAFE: GetFolderFromID, GetRootFolder, Restrict, EntryID and property reads, and a SELECT
    against the search index - no Save, Delete, Move, Add, Send or Display. Keep it that way if you extend
    it; -SelfTest checks the script for a member that changes anything. It writes its result file, and with
    -HostCut its marker files, and nothing else; with -StartWithNoWindow it starts an Outlook that has no window
    and never quits it. Guarded like every guest script (Assert-TestbedGuest, so Testbed/guest/
    OutlookMapiInterop.ps1 must sit beside it) before it writes its result file or binds Outlook.

.PARAMETER Section
    Roots, FolderIds, IndexHits, or All (the default).

.PARAMETER Repeat
    Passes after the first, per store, for -Section Roots. Default 5.

.PARAMETER Hub
    The test account's store, for -Section IndexHits. Default: the hub the staged live-test settings name.

.PARAMETER StartWithNoWindow
    Start Outlook with no window when none runs in this session, and read every store's top folder cold.

.PARAMETER HostCut
    The folder the host made for the read with the server unreachable; see the description.

.PARAMETER HostCutWaitSeconds
    How long the probe waits for each of the host's two markers. Default 900.

.PARAMETER OutPath
    Where the result is written as well as printed. Default C:\OutlookAI-StreamK\measure\folder-id-resolution.txt.

.PARAMETER ExpectedUser
    The account the guest guard accepts. The default is the guard; see OutlookMapiInterop.ps1.

.PARAMETER SelfTest
    The pure parts - the provider UID's place in an entry id, the hash prefix, the pairing of equal
    values, the unknown ID, the summary - and that nothing in the script changes anything. No Outlook.
#>
[CmdletBinding()]
param(
    [ValidateSet('All', 'Roots', 'FolderIds', 'IndexHits')] [string] $Section = 'All',
    [ValidateRange(0, 50)] [int] $Repeat = 5,
    [string] $Hub,
    [string] $OutPath = 'C:\OutlookAI-StreamK\measure\folder-id-resolution.txt',
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch] $StartWithNoWindow,
    [string] $HostCut,
    [ValidateRange(30, 3600)] [int] $HostCutWaitSeconds = 900,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# =============================================================================================
# PURE PARTS
# =============================================================================================

# Bytes 4..19 of an entry id, as upper-case hex - the provider UID every entry id of a store carries
# (OutlookIds.ProviderUidHexOf). $null for anything shorter than 20 bytes, not hex, or an all-zero UID.
function Get-ProviderUidHex([string] $EntryIdHex) {
    if ([string]::IsNullOrEmpty($EntryIdHex) -or $EntryIdHex.Length -lt 40 -or ($EntryIdHex.Length % 2) -ne 0) { return $null }
    if ($EntryIdHex -notmatch '^[0-9A-Fa-f]+$') { return $null }
    $uid = $EntryIdHex.Substring(8, 32).ToUpperInvariant()
    if ($uid -eq ('0' * 32)) { return $null }
    return $uid
}

# For each position, the other positions whose value is the same (case-insensitive); '-' for none and
# for a position with no value. Values: an array indexed like the stores, $null where nothing read.
function Get-SharedWith([object[]] $Values) {
    $result = @()
    for ($i = 0; $i -lt $Values.Count; $i++) {
        $mine = [string]$Values[$i]
        if ([string]::IsNullOrEmpty($mine)) { $result += '-'; continue }
        $others = @()
        for ($j = 0; $j -lt $Values.Count; $j++) {
            if ($j -ne $i -and -not [string]::IsNullOrEmpty([string]$Values[$j]) -and [string]::Equals($mine, [string]$Values[$j], [StringComparison]::OrdinalIgnoreCase)) {
                $others += ($j + 1)
            }
        }
        if ($others.Count -eq 0) { $result += '-' } else { $result += ($others -join ',') }
    }
    return , $result
}

# min/median/max of a list of milliseconds, one decimal, as 'min/median/max'; 'n/a' for none. A $null
# in the list - a pass that failed before it was timed - is left out, never counted as 0.
function Format-Spread([object[]] $Ms) {
    $list = @($Ms | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ })
    if ($list.Count -eq 0) { return 'n/a' }
    $sorted = @($list | Sort-Object)
    $mid = $sorted[[int][Math]::Floor(($sorted.Count - 1) / 2)]
    $f = { param($v) ([double]$v).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture) }
    return ((& $f $sorted[0]) + '/' + (& $f $mid) + '/' + (& $f $sorted[$sorted.Count - 1]))
}

# The one-line verdict on the identities: which pairs of stores share a provider UID - and of those,
# which share their StoreID too.
function Get-IdentityVerdict([object[]] $UidShared, [object[]] $StoreIdShared) {
    $pairs = @()
    for ($i = 0; $i -lt $UidShared.Count; $i++) {
        if ([string]$UidShared[$i] -eq '-') { continue }
        foreach ($other in ([string]$UidShared[$i] -split ',')) {
            $j = [int]$other
            if ($j -le ($i + 1)) { continue }
            $sameStoreId = ([string]$StoreIdShared[$i] -split ',') -contains [string]$j
            $pairs += ('' + ($i + 1) + '~' + $j + $(if ($sameStoreId) { '(same StoreID)' } else { '(StoreIDs differ)' }))
        }
    }
    if ($pairs.Count -eq 0) { return 'NO-SHARED-UID' }
    return 'SHARED-UID ' + ($pairs -join ' ')
}

# The ID T2/LiveIds.UnknownFolderIdIn builds from a 46-byte Exchange folder entry id: its six counter
# bytes (38..43) set to FF - an id no folder has. $null for any other length.
function Get-UnknownExchangeFolderId([string] $EntryIdHex) {
    if ([string]::IsNullOrEmpty($EntryIdHex) -or $EntryIdHex.Length -ne 92 -or $EntryIdHex -notmatch '^[0-9A-Fa-f]+$') { return $null }
    return $EntryIdHex.Substring(0, 76).ToUpperInvariant() + 'FFFFFFFFFFFF' + $EntryIdHex.Substring(88).ToUpperInvariant()
}

# The folder names an index item URL files a row under - the segments between the store-type segment
# (/0/ or /1/) and the item's own last segment, percent-decoded for the five characters the index
# encodes (%25 %2F %5C %2A %3F). @() when the URL has no store-type segment. Pure.
function Get-UrlFolderSegments([string] $Url, [string] $RootPrefix) {
    if ([string]::IsNullOrEmpty($Url) -or [string]::IsNullOrEmpty($RootPrefix) -or -not $Url.StartsWith($RootPrefix, [StringComparison]::OrdinalIgnoreCase)) { return @() }
    $rest = $Url.Substring($RootPrefix.Length).TrimStart('/')
    $parts = @($rest -split '/')
    if ($parts.Count -lt 2 -or ($parts[0] -ne '0' -and $parts[0] -ne '1')) { return @() }
    $folders = @()
    for ($i = 1; $i -lt $parts.Count - 1; $i++) {
        $s = [string]$parts[$i]
        $s = $s.Replace('%2F', '/').Replace('%2f', '/').Replace('%5C', '\').Replace('%5c', '\').Replace('%2A', '*').Replace('%2a', '*').Replace('%3F', '?').Replace('%3f', '?').Replace('%25', '%')
        $folders += $s
    }
    return , $folders
}

# Seconds from the index's received time (UTC) to an Outlook time (local wall clock), one decimal; 'n/a'
# when either is missing. Pure but for the machine's own time zone, which is the conversion's point.
function Format-SecondsFrom($IndexUtc, $OutlookLocal) {
    if ($null -eq $IndexUtc -or $null -eq $OutlookLocal) { return 'n/a' }
    $local = [DateTime]$OutlookLocal
    if ($local.Year -ge 4500) { return 'none' }
    $utc = [DateTime]::SpecifyKind($local, [DateTimeKind]::Local).ToUniversalTime()
    return (($utc - [DateTime]$IndexUtc).TotalSeconds).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture)
}

# Whether a store count read once a second has settled: the same over its last $StableSeconds + 1 readings
# ('settled'), still moving ('waiting'), or out of readings ('timeout'). Pure.
function Get-SettleState([int[]] $Counts, [int] $StableSeconds, [int] $MaxReadings) {
    if ($Counts.Count -gt $StableSeconds) {
        $last = $Counts[$Counts.Count - 1]
        $same = $true
        for ($i = $Counts.Count - 1 - $StableSeconds; $i -lt $Counts.Count; $i++) { if ($Counts[$i] -ne $last) { $same = $false } }
        if ($same) { return 'settled' }
    }
    if ($Counts.Count -ge $MaxReadings) { return 'timeout' }
    return 'waiting'
}

# A marker file of -HostCut, by name: the two this side writes and the two the host does. Pure.
function Get-HostCutFile([string] $Folder, [string] $Name) {
    if (@('roots-done', 'server-cut', 'unreachable-done', 'server-back') -notcontains $Name) { throw "no marker file is called '$Name'" }
    return (Join-Path $Folder ($Name + '.txt'))
}

function Invoke-SelfTest {
    Start-SelfTest

    $exchange = '00000000' + ('A1' * 16) + '0100' + ('22' * 16) + '000000001234' + '0000'
    Assert-SelfTestTrue 'the provider UID is bytes 4..19' ((Get-ProviderUidHex $exchange) -eq ('A1' * 16))
    Assert-SelfTestTrue 'lower-case hex gives the same UID' ((Get-ProviderUidHex $exchange.ToLowerInvariant()) -eq ('A1' * 16))
    Assert-SelfTestTrue 'an id shorter than 20 bytes has none' ($null -eq (Get-ProviderUidHex ('00' * 19)))
    Assert-SelfTestTrue 'an all-zero UID is none' ($null -eq (Get-ProviderUidHex ('00' * 24)))
    Assert-SelfTestTrue 'a value that is not hex has none' ($null -eq (Get-ProviderUidHex ('ZZ' * 24)))
    Assert-SelfTestTrue 'a short hash is 12 hex digits (Get-ShortHash, shared from ScriptHelpers.ps1)' ((Get-ShortHash 'abc' -IgnoreCase) -match '^[0-9a-f]{12}$')
    Assert-SelfTestTrue 'the hash ignores case' ((Get-ShortHash 'abc' -IgnoreCase) -eq (Get-ShortHash 'ABC' -IgnoreCase))
    Assert-SelfTestTrue 'different values hash apart' ((Get-ShortHash 'abc' -IgnoreCase) -ne (Get-ShortHash 'abd' -IgnoreCase))
    Assert-SelfTestTrue 'it is the first 12 hex digits of the SHA-256 of the upper-case spelling, as this script''s own copy made it' ((Get-ShortHash 'abc' -IgnoreCase) -eq 'b5d4045c3f46')
    # The attach the scripts share (Connect-RunningOutlook, ScriptHelpers.ps1). Its refusal is taken only where no
    # Outlook runs in this session, as on the build VM: anywhere else it would attach.
    if (-not (Test-OutlookInThisSession)) {
        # From its text, as a job or a helper process runs it: check-testbed-references takes a call for an Outlook
        # session opened before the guest guard, and this one opens none.
        # ps51-native-stderr-ok: a script block made from Get-RunningOutlookAttachText's text, not a program
        $attach = & ([scriptblock]::Create((Get-RunningOutlookAttachText) + 'Connect-RunningOutlook'))
        Assert-SelfTestTrue 'with no OUTLOOK.EXE in this session the attach refuses, attaches nothing and says why' ($null -eq $attach.App -and -not $attach.Running -and $null -eq $attach.Via -and ([string]$attach.Why).StartsWith('no OUTLOOK.EXE runs in this session'))
        Assert-SelfTestTrue 'and starts no Outlook' (-not (Test-OutlookInThisSession))
    }
    else {
        Write-Host '  NOTE  an OUTLOOK.EXE runs in this session, so the no-Outlook refusal is not taken here'
    }
    $attachText = [string]${function:Connect-RunningOutlook}
    $factoryAt = $attachText.IndexOf('New-Object -ComObject Outlook.Application')
    Assert-SelfTestTrue 'it asks this session''s processes, then the Running Object Table, before the class factory' ($factoryAt -gt 0 -and $attachText.IndexOf('Test-OutlookInThisSession') -ge 0 -and $attachText.IndexOf('Test-OutlookInThisSession') -lt $factoryAt -and $attachText.IndexOf('GetActiveObject') -lt $factoryAt)
    $startAt = $attachText.IndexOf("Via = 'StartedWithNoWindow'")
    Assert-SelfTestTrue 'the attach starts an Outlook only with -StartWithNoWindow, and only when none runs in this session' ($attachText.Contains('if (-not $running -and -not $StartWithNoWindow) {') -and $startAt -gt $attachText.IndexOf('if ($running) {') -and $startAt -gt $attachText.LastIndexOf("Via = 'ClassFactory'"))
    Assert-SelfTestTrue 'a count the same over its last readings has settled' ((Get-SettleState @(2, 3, 3, 3) 2 180) -eq 'settled')
    Assert-SelfTestTrue 'one still moving is waiting' ((Get-SettleState @(2, 2, 2, 3) 2 180) -eq 'waiting')
    Assert-SelfTestTrue 'too few readings are waiting' ((Get-SettleState @(3, 3) 2 180) -eq 'waiting')
    Assert-SelfTestTrue 'out of readings is a timeout, unless the last ones settled' (((Get-SettleState @(1, 2, 3) 2 3) -eq 'timeout') -and ((Get-SettleState @(3, 3, 3) 2 3) -eq 'settled'))
    Assert-SelfTestTrue 'the marker files are the four named, in the folder given' (((Get-HostCutFile 'C:\x' 'server-cut') -eq 'C:\x\server-cut.txt') -and $(try { [void](Get-HostCutFile 'C:\x' 'other'); $false } catch { $true }))
    Assert-SelfTestTrue 'no value has no hash' ($null -eq (Get-ShortHash '' -IgnoreCase))
    $shared = Get-SharedWith @('X', 'y', 'x', $null, 'Z')
    Assert-SelfTestTrue 'equal values name each other' (($shared[0] -eq '3') -and ($shared[2] -eq '1'))
    Assert-SelfTestTrue 'a value of its own shares with none' (($shared[1] -eq '-') -and ($shared[4] -eq '-'))
    Assert-SelfTestTrue 'no value shares with none' ($shared[3] -eq '-')
    Assert-SelfTestTrue 'three equal values name both others' ((Get-SharedWith @('a', 'a', 'a'))[1] -eq '1,3')
    Assert-SelfTestTrue 'the spread is min/median/max' ((Format-Spread @(5, 1, 3)) -eq '1.0/3.0/5.0')
    Assert-SelfTestTrue 'an empty spread says so' ((Format-Spread @()) -eq 'n/a')
    Assert-SelfTestTrue 'a pass that was never timed is left out, not counted as 0' ((Format-Spread @($null, 4, 2)) -eq '2.0/2.0/4.0')
    Assert-SelfTestTrue 'no shared UID is said so' ((Get-IdentityVerdict @('-', '-') @('-', '-')) -eq 'NO-SHARED-UID')
    Assert-SelfTestTrue 'a shared UID with one StoreID is named once' ((Get-IdentityVerdict @('2', '1') @('2', '1')) -eq 'SHARED-UID 1~2(same StoreID)')
    Assert-SelfTestTrue 'a shared UID with two StoreIDs says they differ' ((Get-IdentityVerdict @('-', '3', '2') @('-', '-', '-')) -eq 'SHARED-UID 2~3(StoreIDs differ)')
    $unknown = Get-UnknownExchangeFolderId $exchange
    Assert-SelfTestTrue 'the unknown ID keeps the flags, UID, type and database GUID' ($unknown.Substring(0, 76) -eq $exchange.Substring(0, 76).ToUpperInvariant())
    Assert-SelfTestTrue 'and sets the six counter bytes to FF' ($unknown.Substring(76, 12) -eq 'FFFFFFFFFFFF')
    Assert-SelfTestTrue 'and keeps the pad' ($unknown.Substring(88) -eq '0000')
    Assert-SelfTestTrue 'a PST-sized id has no unknown twin here' ($null -eq (Get-UnknownExchangeFolderId ('00' * 24)))
    $root = 'mapi16://{S-1-5-21-1}/someone($abc)'
    $segs = Get-UrlFolderSegments ($root + '/0/Inbox/Sub%2Fname/at=x') $root
    Assert-SelfTestTrue 'a URL gives its folder names, the item segment left out' (($segs.Count -eq 2) -and ($segs[0] -eq 'Inbox') -and ($segs[1] -eq 'Sub/name'))
    Assert-SelfTestTrue 'a URL of another root gives none' ((Get-UrlFolderSegments ('mapi16://{S-1-5-21-1}/other($1)/0/Inbox/x') $root).Count -eq 0)
    Assert-SelfTestTrue 'an encoded percent is decoded last, once' ((Get-UrlFolderSegments ($root + '/0/50%252A off/x') $root)[0] -eq '50%2A off')
    Assert-SelfTestTrue 'a missing time is n/a' ((Format-SecondsFrom $null (Get-Date)) -eq 'n/a')
    Assert-SelfTestTrue 'Outlook''s no-date (4501) is none' ((Format-SecondsFrom ([DateTime]::UtcNow) ([DateTime]'4501-01-01')) -eq 'none')

    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    # The index's ADODB recordset and connection are closed, and nothing else is: $rs and $conn are the only Close targets allowed.
    $members = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true) | Where-Object { -not ($_.Member.Extent.Text -eq 'Close' -and @('$rs', '$conn') -contains $_.Expression.Extent.Text) } | ForEach-Object { $_.Member.Extent.Text.Trim("'", '"') })
    $bad = @($members | Where-Object { $_ -match '^(Delete|Save|Move|Send|SetProperty|SetProperties|DeleteProperties|Remove|Copy|Close|Quit|Display|SaveAs|ExecuteMso|MoveTo|CopyTo)$' })
    Assert-SelfTestTrue ('no late-bound member that changes anything: ' + ($bad -join ', ')) ($bad.Count -eq 0)
    Assert-SelfTestTrue 'it attaches only through the shared Connect-RunningOutlook: no GetActiveObject and no Outlook.Application of its own' (@($members | Where-Object { $_ -eq 'GetActiveObject' }).Count -eq 0 -and @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'New-Object' -and $n.Extent.Text.Contains('Outlook.Application') }, $true)).Count -eq 0 -and @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Connect-RunningOutlook' }, $true)).Count -ge 1)
    $commands = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ -match '^(Set-(?!Content$)|New-Item|Remove-|Rename-|Move-|Add-Content|Out-File)' })
    # Its own result file is the one thing written: Set-Content once, and New-Item for its directory.
    $writers = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ -in @('Set-Content', 'New-Item') })
    Assert-SelfTestTrue ('no cmdlet that writes, but the result file: ' + ($commands -join ', ')) ($commands.Count -eq 0 -or (@($commands | Where-Object { $_ -ne 'New-Item' }).Count -eq 0))
    Assert-SelfTestTrue 'the result file is written in one place' ($writers.Count -eq 2)
    $fileWrites = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Extent.Text -eq 'WriteAllText' }, $true))
    $signal = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Send-HostSignal' }, $true))
    Assert-SelfTestTrue 'and the marker files in one place: Send-HostSignal, into the -HostCut folder, by name' ($fileWrites.Count -eq 1 -and $signal.Count -eq 1 -and $signal[0].Extent.Text.Contains('[System.IO.File]::WriteAllText((Get-HostCutFile $HostCut $Name)'))
    $connects = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Connect-RunningOutlook' }, $true) | ForEach-Object { $_.Extent.Text })
    Assert-SelfTestTrue 'it asks the attach for a start only through its own -StartWithNoWindow' (@($connects | Where-Object { $_ -match 'StartWithNoWindow' }).Count -eq 1 -and @($connects | Where-Object { $_ -eq 'Connect-RunningOutlook -StartWithNoWindow:$StartWithNoWindow' }).Count -eq 1)

    exit (Complete-SelfTest)
}

# Get-ShortHash, by which it compares and prints ids and names, is one of the helpers the scripts share,
# dot-sourced from ScriptHelpers.ps1 beside this script before the self-test that holds it (Q154, S7).
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { Invoke-SelfTest }

# =============================================================================================
# THE MEASUREMENT - on a guest only
# =============================================================================================

. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser

$lines = New-Object System.Collections.Generic.List[string]
function Out-Line([string] $Text) { $lines.Add($Text); Write-Output $Text }
function Get-HResult($ErrorRecord) {
    $e = $ErrorRecord.Exception
    while ($e.InnerException -and -not ($e -is [Runtime.InteropServices.COMException])) { $e = $e.InnerException }
    return ('0x{0:X8}' -f $e.HResult)
}
function Release($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Object)
    }
}
function Ms([double] $Value) { return $Value.ToString('0.0', [Globalization.CultureInfo]::InvariantCulture) }

# The Outlook running in this session, through the attach the scripts share (Connect-RunningOutlook, ScriptHelpers.ps1):
# the Running Object Table first, the class factory once an OUTLOOK.EXE is seen in this session - never a new Outlook.
# Through the table alone it could not attach to an Outlook that had not yet lost the focus (OutlookAI-Indexed3,
# 2026-11-18: ATTACH-FAILED 0x800401E3).
# With -StartWithNoWindow, and only then, an Outlook that does not run here is started with no window (Q216 (5)).
if ($HostCut -and -not (Test-Path -LiteralPath $HostCut -PathType Container)) {
    Out-Line ('HOST-CUT-REFUSED: the folder ' + $HostCut + ' does not exist - the host makes it before the probe starts. Nothing measured.')
    exit 4
}
$startWatch = [Diagnostics.Stopwatch]::StartNew()
$attach = Connect-RunningOutlook -StartWithNoWindow:$StartWithNoWindow
$startMs = $startWatch.Elapsed.TotalMilliseconds
if (-not $attach.Running) {
    if ($StartWithNoWindow) { Out-Line ('OUTLOOK-NOT-STARTED: ' + $attach.Why + '. Nothing measured.') }
    else { Out-Line 'OUTLOOK-NOT-RUNNING: this probe attaches to the Outlook running in its own session, and starts one only with -StartWithNoWindow. Nothing measured.' }
    exit 3
}
if ($null -eq $attach.App) {
    Out-Line ('ATTACH-FAILED: ' + $attach.Why + '. Nothing measured.')
    exit 3
}
$outlook = $attach.App
$startedHere = ($attach.Via -eq 'StartedWithNoWindow')
if ($startedHere) { Out-Line ('started Outlook with no window through its class factory, on the default profile, in ' + (Ms $startMs) + ' ms') }
else { Out-Line ('attached through the ' + $(if ($attach.Via -eq 'RunningObjectTable') { 'Running Object Table' } else { 'class factory' })) }

$ns = $outlook.GetNamespace('MAPI')
# An Outlook this probe started is logged on as the product's session logs on one it started: the default profile,
# no dialog (OutlookComSession).
if ($startedHere) {
    try { $ns.Logon([Type]::Missing, [Type]::Missing, $false, $false) } catch { Out-Line ('LOGON ' + (Get-HResult $_) + ' - read on regardless') }
}
# The namespace's connection mode and offline flag, every account's mode by position, and the explorers.
function Get-NamespaceStateLine([string] $Label) {
    $explorers = -1
    try { $explorers = [int]$outlook.Explorers.Count } catch { }
    $mode = 'unreadable'
    try { $mode = [string][int]$ns.ExchangeConnectionMode } catch { }
    $offline = 'unreadable'
    try { $offline = [string][bool]$ns.Offline } catch { }
    $modes = @()
    $accounts = $null
    try {
        $accounts = $ns.Accounts
        for ($a = 1; $a -le [int]$accounts.Count; $a++) {
            $account = $null
            try { $account = $accounts.Item($a); $modes += [string][int]$account.ExchangeConnectionMode } catch { $modes += 'unreadable' } finally { Release $account }
        }
    }
    catch { $modes = @('unreadable') }
    finally { Release $accounts }
    return ($Label + ' explorers=' + $explorers + ' exchangeConnectionMode=' + $mode + ' offline=' + $offline + ' accountModes=' + ($modes -join ','))
}
Out-Line ('RUN ' + (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') + ' computer=' + $env:COMPUTERNAME + ' outlook=' + [string]$outlook.Version + ' section=' + $Section + ' repeat=' + $Repeat + ' startedWithNoWindow=' + $startedHere + ' profileHash=' + (Get-ShortHash ([string]$ns.CurrentProfileName) -IgnoreCase))
Out-Line (Get-NamespaceStateLine 'NamespaceState')

# An Outlook this probe started has opened no top folder yet. Its store list grows as it adds the mailboxes
# Exchange maps in, so only the count is read, once a second, until it has stood still for 20 s - at most 180 s.
if ($startedHere) {
    $counts = New-Object System.Collections.Generic.List[int]
    $settle = 'waiting'
    while ($settle -eq 'waiting') {
        $listed = $null
        try { $listed = $ns.Stores; $counts.Add([int]$listed.Count) } catch { $counts.Add(-1) } finally { Release $listed }
        $settle = Get-SettleState $counts.ToArray() 20 180
        if ($settle -eq 'waiting') { Start-Sleep -Seconds 1 }
    }
    Out-Line ('STORES-' + $settle.ToUpperInvariant() + ' count=' + $counts[$counts.Count - 1] + ' after ' + $counts.Count + ' reading(s) a second apart; counts seen ' + ((@($counts | Select-Object -Unique)) -join ','))
    Out-Line (Get-NamespaceStateLine 'NamespaceState settled')
}

# Every store once: what tells two entries apart, and the top folder's id - timed, as the probe's first read of each,
# which is a cold one in an Outlook it started with no window: the reads GetStoreDetails always makes, then the top folder.
$stores = $ns.Stores
$count = [int]$stores.Count
$entries = @()
for ($i = 1; $i -le $count; $i++) {
    $store = $null; $root = $null
    try {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $store = $stores.Item($i)
        $name = [string]$store.DisplayName
        $storeId = [string]$store.StoreID
        $type = $null; $cached = $null
        try { $type = [int]$store.ExchangeStoreType } catch { }
        try { $cached = [bool]$store.IsCachedExchange } catch { }
        $storeCold = $sw.Elapsed.TotalMilliseconds
        $rootId = $null; $rootCold = $null; $coldError = $null
        try { $root = $store.GetRootFolder(); $rootId = [string]$root.EntryID; $rootCold = $sw.Elapsed.TotalMilliseconds - $storeCold }
        catch { $coldError = (Get-HResult $_) + ' after ' + (Ms ($sw.Elapsed.TotalMilliseconds - $storeCold)) + ' ms' }
        $entries += [pscustomobject]@{ Index = $i; Type = $type; Cached = $cached; Name = $name; StoreId = $storeId; RootId = $rootId; StoreColdMs = $storeCold; RootColdMs = $rootCold; ColdError = $coldError }
    }
    finally {
        Release $root
        Release $store
    }
}

# Which entry a store object is: by StoreID, type, cached flag AND name - two entries of one mailbox share the StoreID.
function Get-EntryPosition($StoreObject) {
    $sid = $null; $t = $null; $c = $null; $n = $null
    try { $sid = [string]$StoreObject.StoreID } catch { }
    try { $t = [int]$StoreObject.ExchangeStoreType } catch { }
    try { $c = [bool]$StoreObject.IsCachedExchange } catch { }
    try { $n = [string]$StoreObject.DisplayName } catch { }
    $hit = @($entries | Where-Object { $_.StoreId -eq $sid -and $_.Type -eq $t -and $_.Cached -eq $c -and $_.Name -eq $n })
    if ($hit.Count -eq 1) { return [string]$hit[0].Index }
    return '?(' + $hit.Count + ' match)'
}

# The Roots section; again in each phase of -HostCut, whose name it then carries. The cold read is the first phase's.
function Invoke-RootsSection([string] $Phase) {
    $label = ''
    if ($Phase) { $label = ' (' + $Phase + ')' }
    Out-Line ('== Roots' + $label + ': the top-folder read GetStoreDetails would pay, and the stores'' identities ==')
    $rows = @()
    for ($i = 1; $i -le $count; $i++) {
        $first = $null
        $later = New-Object System.Collections.Generic.List[double]
        $propsMs = New-Object System.Collections.Generic.List[double]
        $errorText = $null
        for ($pass = 0; $pass -le $Repeat; $pass++) {
            $store = $null; $root = $null
            $sw = [Diagnostics.Stopwatch]::StartNew()
            try {
                $store = $stores.Item($i)
                [void][string]$store.DisplayName
                [void][string]$store.StoreID
                try { [void][int]$store.ExchangeStoreType } catch { }
                try { [void][bool]$store.IsCachedExchange } catch { }
                $afterProps = $sw.Elapsed.TotalMilliseconds
                $root = $store.GetRootFolder()
                [void][string]$root.EntryID
                $total = $sw.Elapsed.TotalMilliseconds
                $propsMs.Add($afterProps)
                if ($pass -eq 0) { $first = $total - $afterProps } else { $later.Add($total - $afterProps) }
            }
            catch {
                $failedAt = $sw.Elapsed.TotalMilliseconds
                $errorText = (Get-HResult $_) + ' after ' + (Ms $failedAt) + ' ms'
                if ($pass -eq 0) { $first = $failedAt }
            }
            finally {
                Release $root
                Release $store
            }
        }
        $rows += [pscustomobject]@{ Index = $i; First = $first; Later = $later.ToArray(); Props = $propsMs.ToArray(); Error = $errorText }
    }

    $storeIdShared = Get-SharedWith @($entries | ForEach-Object { $_.StoreId })
    $uidShared = Get-SharedWith @($entries | ForEach-Object { Get-ProviderUidHex $_.RootId })
    foreach ($row in $rows) {
        $k = $row.Index - 1
        $e = $entries[$k]
        $firstText = 'n/a'
        if ($null -ne $row.First) { $firstText = Ms ([double]$row.First) }
        $errorPart = ''
        if ($row.Error) { $errorPart = ' error=' + $row.Error }
        $coldPart = ''
        if (-not $Phase) {
            $coldText = 'n/a'
            if ($null -ne $e.RootColdMs) { $coldText = Ms ([double]$e.RootColdMs) }
            if ($e.ColdError) { $coldText = 'FAILED ' + $e.ColdError }
            $coldPart = ' rootColdMs=' + $coldText + ' storeColdMs=' + (Ms ([double]$e.StoreColdMs))
        }
        $text = 'STORE ' + $row.Index + ' exchangeStoreType=' + $e.Type + ' cached=' + $e.Cached +
            ' storeIdHash=' + (Get-ShortHash $e.StoreId -IgnoreCase) + ' sameStoreIdAs=' + $storeIdShared[$k] +
            ' rootUidHash=' + (Get-ShortHash (Get-ProviderUidHex $e.RootId) -IgnoreCase) + ' sameRootUidAs=' + $uidShared[$k] +
            $coldPart + ' rootFirstMs=' + $firstText + ' rootLaterMs=' + (Format-Spread $row.Later) +
            ' alwaysReadPropsMs=' + (Format-Spread $row.Props) + $errorPart
        Out-Line $text
    }

    $uncached = @($rows | Where-Object { $null -ne $entries[$_.Index - 1].Type -and $entries[$_.Index - 1].Type -ne 3 -and $entries[$_.Index - 1].Cached -ne $true })
    $answer = 'ANSWER-ROOTS uncachedExchangeStores=' + $uncached.Count
    if ($Phase) { $answer += ' phase=' + $Phase }
    else { $answer += ' rootColdMs=' + (Format-Spread @($uncached | ForEach-Object { $entries[$_.Index - 1].RootColdMs })) + ' startedWithNoWindow=' + $startedHere }
    $answer += ' rootFirstMs=' + (Format-Spread @($uncached | ForEach-Object { $_.First })) +
        ' rootLaterMs=' + (Format-Spread @($uncached | ForEach-Object { $_.Later })) +
        ' identity=' + (Get-IdentityVerdict $uidShared $storeIdShared)
    Out-Line $answer
}

# The host's half of -HostCut: a marker this side writes, and one it waits for - bounded, looked for twice a second.
function Send-HostSignal([string] $Name) {
    [System.IO.File]::WriteAllText((Get-HostCutFile $HostCut $Name), (Get-Date).ToUniversalTime().ToString('o'))
}
function Wait-HostSignal([string] $Name) {
    $path = Get-HostCutFile $HostCut $Name
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt $HostCutWaitSeconds) {
        if (Test-Path -LiteralPath $path) { return $true }
        Start-Sleep -Milliseconds 500
    }
    return $false
}

if ($Section -eq 'All' -or $Section -eq 'Roots') {
    Invoke-RootsSection ''
    if ($HostCut) {
        Send-HostSignal 'roots-done'
        Out-Line ('HOST-CUT roots-done written; waiting up to ' + $HostCutWaitSeconds + ' s for the host''s server-cut')
        if (Wait-HostSignal 'server-cut') {
            Out-Line (Get-NamespaceStateLine 'NamespaceState unreachable')
            Invoke-RootsSection 'unreachable'
            Out-Line (Get-NamespaceStateLine 'NamespaceState unreachable, after')
            Send-HostSignal 'unreachable-done'
            if (Wait-HostSignal 'server-back') {
                Out-Line (Get-NamespaceStateLine 'NamespaceState reconnected')
                Invoke-RootsSection 'reconnected'
                Out-Line (Get-NamespaceStateLine 'NamespaceState reconnected, after')
            }
            else { Out-Line ('HOST-CUT no server-back within ' + $HostCutWaitSeconds + ' s') }
        }
        else { Out-Line ('HOST-CUT no server-cut within ' + $HostCutWaitSeconds + ' s: no read was made with the server unreachable') }
    }
}

# One GetFolderFromID attempt, described: where it opened, and whether the folder answers.
function Get-OpenLine([string] $Label, [string] $FolderIdHex, [string] $StoreIdHex) {
    $folder = $null; $owner = $null; $items = $null
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        if ($StoreIdHex) { $folder = $ns.GetFolderFromID($FolderIdHex, $StoreIdHex) } else { $folder = $ns.GetFolderFromID($FolderIdHex) }
        $opened = Ms $sw.Elapsed.TotalMilliseconds
        $where = '?'
        try { $owner = $folder.Store; $where = Get-EntryPosition $owner } catch { $where = 'storeUnreadable ' + (Get-HResult $_) }
        $sameId = $false
        $openedId = $null
        try { $openedId = [string]$folder.EntryID; $sameId = $openedId.ToUpperInvariant() -eq $FolderIdHex.ToUpperInvariant() } catch { }
        # When it opened ANOTHER folder than the one asked for: is that a store's top folder?
        $isTop = @($entries | Where-Object { $_.RootId -and $openedId -and $_.RootId.ToUpperInvariant() -eq $openedId.ToUpperInvariant() }).Count -gt 0
        $nameRead = 'ok'
        try { $nameRead = 'ok (hash ' + (Get-ShortHash ([string]$folder.Name) -IgnoreCase) + ')' } catch { $nameRead = 'FAILS ' + (Get-HResult $_) }
        $typeRead = 'ok'
        try { $typeRead = 'ok (' + [int]$folder.DefaultItemType + ')' } catch { $typeRead = 'FAILS ' + (Get-HResult $_) }
        $countRead = 'ok'
        try { $items = $folder.Items; $countRead = 'ok (' + [int]$items.Count + ')' } catch { $countRead = 'FAILS ' + (Get-HResult $_) }
        # What tells a folder Outlook hands out for an id no folder has from a real one: its parent, its
        # path, and the properties a real folder carries.
        $parentText = 'none'
        $parent = $null
        try {
            $parent = $folder.Parent
            $parentId = $null
            try { $parentId = [string]$parent.EntryID } catch { }
            $parentIsTop = @($entries | Where-Object { $_.RootId -and $parentId -and $_.RootId.ToUpperInvariant() -eq $parentId.ToUpperInvariant() }).Count -gt 0
            $parentText = $(if ($parentId) { 'a folder (a store''s top folder ' + $parentIsTop + ')' } else { 'no entry id (the namespace)' })
        }
        catch { $parentText = 'FAILS ' + (Get-HResult $_) }
        finally { Release $parent }
        $pathText = 'unreadable'
        try { $pathText = 'segments ' + @(([string]$folder.FolderPath).TrimStart('\') -split '\\').Count } catch { $pathText = 'FAILS ' + (Get-HResult $_) }
        $props = @()
        foreach ($tag in @(@('parentEntryId', '0x0E090102'), @('sourceKey', '0x65E00102'), @('recordKey', '0x0FF90102'), @('folderType', '0x36010003'), @('subfolders', '0x360A000B'), @('contentCount', '0x36020003'))) {
            try { [void]$folder.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/' + $tag[1]); $props += ($tag[0] + ' ok') } catch { $props += ($tag[0] + ' ' + (Get-HResult $_)) }
        }
        return ($Label + ' OPENED in ' + $opened + ' ms in entry ' + $where + '; same entry id ' + $sameId + '; a store''s top folder ' + $isTop + '; Name ' + $nameRead + '; DefaultItemType ' + $typeRead + '; Items.Count ' + $countRead + '; Parent ' + $parentText + '; FolderPath ' + $pathText + '; ' + ($props -join ', '))
    }
    catch {
        return ($Label + ' REFUSED ' + (Get-HResult $_) + ' after ' + (Ms $sw.Elapsed.TotalMilliseconds) + ' ms')
    }
    finally {
        Release $items
        Release $owner
        Release $folder
    }
}

if ($Section -eq 'All' -or $Section -eq 'FolderIds') {
    Out-Line '== FolderIds: which entry GetFolderFromID opens an Exchange folder id in, and what it does with an id no folder has =='
    foreach ($e in $entries) {
        $unknown = Get-UnknownExchangeFolderId $e.RootId
        if (-not $unknown) { continue }
        foreach ($case in @(@('top folder', $e.RootId), @('unknown id', $unknown))) {
            Out-Line (Get-OpenLine ('STORE ' + $e.Index + ' ' + $case[0] + ' / id alone:') $case[1] $null)
            foreach ($other in $entries) {
                Out-Line (Get-OpenLine ('STORE ' + $e.Index + ' ' + $case[0] + ' / with store ' + $other.Index + '''s StoreID:') $case[1] $other.StoreId)
            }
        }
    }
}

if ($Section -eq 'All' -or $Section -eq 'IndexHits') {
    Out-Line '== IndexHits: the test account''s newest index rows, and what the subject-and-time probe finds for each =='
    . "$PSScriptRoot\StagedLiveTestSettings.ps1"
    if (-not $Hub) { $Hub = Get-StagedSettingsValue $StagedSettingsPath 'testHubStoreDisplayName' }
    $hubEntries = @($entries | Where-Object { $_.Name -ieq $Hub })
    if (-not $Hub -or $hubEntries.Count -eq 0) {
        Out-Line 'NO-HUB: no -Hub, and the staged live-test settings name no store of this profile. Section skipped.'
    }
    else {
        $hubEntry = $hubEntries[0]
        Out-Line ('hub is store ' + $hubEntry.Index + ' (' + $hubEntries.Count + ' store(s) of that name)')
        $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $mapiRoot = 'mapi16://{' + $sid + '}/'
        $conn = New-Object -ComObject ADODB.Connection
        $conn.Open("Provider=Search.CollatorDSO;Extended Properties='Application=Windows';")
        try {
            # The hub's roots: one per data file the index holds under its name.
            $rs = New-Object -ComObject ADODB.Recordset
            $rs.Open("SELECT System.ItemUrl FROM SystemIndex WHERE DIRECTORY='" + $mapiRoot + "'", $conn)
            $roots = @()
            while (-not $rs.EOF) {
                $u = [string]$rs.Fields.Item('System.ItemUrl').Value
                $seg = $u.Substring([Math]::Min($u.Length, $mapiRoot.Length)).TrimEnd('/')
                if ($seg.StartsWith($Hub + '($', [StringComparison]::OrdinalIgnoreCase)) { $roots += ($mapiRoot + $seg) }
                $rs.MoveNext()
            }
            $rs.Close()
            Out-Line ('index roots under the hub''s name: ' + $roots.Count)
            foreach ($r in $roots) {
                $rs = New-Object -ComObject ADODB.Recordset
                $rs.Open("SELECT TOP 40 System.ItemUrl, System.Subject, System.Message.DateReceived, System.Kind, System.ItemType, System.Message.ConversationID FROM SystemIndex WHERE SCOPE='" + $r + "' ORDER BY System.Message.DateReceived DESC", $conn)
                $n = 0
                while (-not $rs.EOF -and $n -lt 20) {
                    # As the thread test picks its seed: a conversation id and a subject.
                    if ([string]::IsNullOrEmpty([string]$rs.Fields.Item('System.Message.ConversationID').Value)) { $rs.MoveNext(); continue }
                    $n++
                    $url = [string]$rs.Fields.Item('System.ItemUrl').Value
                    $subject = [string]$rs.Fields.Item('System.Subject').Value
                    $received = $rs.Fields.Item('System.Message.DateReceived').Value
                    $kind = @($rs.Fields.Item('System.Kind').Value) -join '|'
                    $itemType = [string]$rs.Fields.Item('System.ItemType').Value
                    $isAttachment = $url.IndexOf('/at=', [StringComparison]::OrdinalIgnoreCase) -ge 0
                    $folderNames = Get-UrlFolderSegments $url $r
                    $line = 'ROW ' + $n + ' kind=' + $kind + ' itemType=' + $itemType + ' attachmentRow=' + $isAttachment + ' folder=' + ($folderNames -join '/') + ' subjectHash=' + (Get-ShortHash $subject -IgnoreCase) + ' subjectEmpty=' + [string]::IsNullOrEmpty($subject)
                    if (-not $isAttachment -and $subject) {
                        # The locator's walk (Folders[name]) and its subject probe (Items.Restrict on the subject).
                        $store = $null; $cur = $null; $all = $null; $restricted = $null
                        try {
                            $store = $stores.Item($hubEntry.Index)
                            $cur = $store.GetRootFolder()
                            foreach ($name in $folderNames) { $next = $cur.Folders.Item($name); Release $cur; $cur = $next }
                            $quoted = $subject.Replace("'", "''")
                            $all = $cur.Items
                            $restricted = $all.Restrict('@SQL="urn:schemas:httpmail:subject" = ''' + $quoted + '''')
                            $mc = [int]$restricted.Count
                            $line += ' subjectMatches=' + $mc
                            for ($m = 1; $m -le [Math]::Min($mc, 3); $m++) {
                                $it = $null
                                try {
                                    $it = $restricted.Item($m)
                                    $cls = [string]$it.MessageClass
                                    $rt = $null; $ct = $null; $so = $null
                                    try { $rt = $it.ReceivedTime } catch { }
                                    try { $ct = $it.CreationTime } catch { }
                                    try { $so = $it.SentOn } catch { }
                                    $line += ' [' + $cls + ' receivedS=' + (Format-SecondsFrom $received $rt) + ' createdS=' + (Format-SecondsFrom $received $ct) + ' sentS=' + (Format-SecondsFrom $received $so) + ']'
                                }
                                finally { Release $it }
                            }
                        }
                        catch { $line += ' walk-or-probe FAILED ' + (Get-HResult $_) }
                        finally {
                            Release $restricted
                            Release $all
                            Release $cur
                            Release $store
                        }
                    }
                    Out-Line $line
                    $rs.MoveNext()
                }
                $rs.Close()
                Out-Line ('rows under root ' + (Get-ShortHash $r -IgnoreCase) + ': ' + $n)
            }
        }
        finally {
            $conn.Close()
        }
    }
}

$dir = Split-Path -Parent $OutPath
if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
Set-Content -LiteralPath $OutPath -Value $lines -Encoding UTF8
Release $stores
Release $ns
Release $outlook
exit 0
