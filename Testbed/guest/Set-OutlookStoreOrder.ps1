# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Puts the mailboxes that Exchange added by itself to the Exchange VM's Outlook profile behind those of the profile's
    accounts, so that Outlook takes each account's own mailbox for that account.

.DESCRIPTION
    Runs on the Exchange VM, in Windows PowerShell 5.1, as the user whose profile it is, over PowerShell Direct. Outlook
    must be closed: run it after Testbed/host/Restart-Guest.ps1. It refuses while OUTLOOK.EXE runs. Building the machine
    (Testbed/README.md section 1d, E4) calls it once, after the second account.

    Why it is needed: the real mailbox has Full Access to the test account's mailbox, so Exchange adds the test account's
    mailbox to the profile as soon as the real mailbox is signed in, as an online store. The test account itself comes
    after that, and the profile then holds its mailbox twice under one StoreID, the online entry first. Outlook gives
    that first one as the test account's Account.DeliveryStore. It is not cached, so the sign-in check says NOT-SIGNED-IN
    and the live tests refuse the machine, also after a restart. With the online entry last, Outlook gives the account
    its own cached mailbox at the next start, and leaves the order as it is.

    What it writes: one value of the profile, the list of its stores, PR_STORE_PROVIDERS (01023d00) in the section
    9207f3e0a3b11019908b08002b2a56c2. That list has sixteen bytes a store, in the order Outlook shows them. The stores stay
    the same. Those that Outlook marks as never the default store (STATUS_NO_DEFAULT_STORE in PR_RESOURCE_FLAGS, 00033009)
    go last; otherwise the order stays. Microsoft reserves that list for MAPI and documents no other way to order it:
    https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagstoreproviders-canonical-property
    https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagresourceflags-canonical-property

    It prints the list as it was, which is what you need to put it back. It touches no mailbox and prints no name.

    Exit codes: 0 the order is right, or a dry run; 1 the list did not read back as written; 4 no such profile.

.PARAMETER Execute
    Writes the order. Without it, this is a dry run.

.PARAMETER ProfileName
    The Outlook profile. The default, Outlook, is the Exchange VM's.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.PARAMETER SelfTest
    Checks the order made of a list and its stores' flags. Needs no guest, no Outlook and no registry.

.EXAMPLE
    & 'C:\OutlookAI-Q5\Set-OutlookStoreOrder.ps1' -Execute
#>
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')] [switch] $Execute,
    [Parameter(ParameterSetName = 'Run')] [string] $ProfileName = 'Outlook',
    [Parameter(ParameterSetName = 'Run')] [string[]] $ExpectedUser = @('vmadmin'),
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)
$ErrorActionPreference = 'Stop'

$NoDefaultStore = 0x40

# The stores of a list of sixteen-byte ids, as the names of their sections: 32 hexadecimal digits each.
function Split-StoreList([byte[]] $List) {
    if ($List.Length -eq 0 -or $List.Length % 16 -ne 0) { throw "a list of stores is sixteen bytes a store, and this one is $($List.Length) bytes" }
    for ($i = 0; $i -lt $List.Length; $i += 16) { -join ($List[$i..($i + 15)] | ForEach-Object { $_.ToString('x2') }) }
}

# The list of those names.
function Join-StoreList([string[]] $Ids) {
    return , [byte[]]@(foreach ($id in $Ids) { for ($i = 0; $i -lt 32; $i += 2) { [Convert]::ToByte($id.Substring($i, 2), 16) } })
}

# The stores in the order they are to have. $Flags gives the PR_RESOURCE_FLAGS of each.
function Get-StoreOrder([string[]] $Ids, [hashtable] $Flags) {
    foreach ($id in $Ids) { if (-not $Flags.ContainsKey($id)) { throw "store $id has no section with flags in the profile" } }
    $Ids | Where-Object { -not ($Flags[$_] -band $NoDefaultStore) }
    $Ids | Where-Object { $Flags[$_] -band $NoDefaultStore }
}

# The self-test's assertions, and Assert-OutlookNotRunning.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) {
    Write-Host "Set-OutlookStoreOrder.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No guest, no Outlook."
    Start-SelfTest
    $first = '000102030405060708090a0b0c0d0e0f'; $online = 'f0' * 16; $second = '1a' * 16
    # The flags as measured on the Exchange VM: the default store, the online entry, the second account's own store.
    $flags = @{ $first = 0x1006; $online = 0x40; $second = 0 }
    Assert-SelfTestEqual 'the online entry goes behind the second account''s own store' "$first|$second|$online" ((Get-StoreOrder @($first, $online, $second) $flags) -join '|')
    Assert-SelfTestEqual 'an order that is right stays' "$first|$second|$online" ((Get-StoreOrder @($first, $second, $online) $flags) -join '|')
    Assert-SelfTestEqual 'one store stays' $first ((Get-StoreOrder @($first) $flags) -join '|')
    Assert-SelfTestEqual 'two online entries keep their order' "$first|$online|$second" ((Get-StoreOrder @($online, $second, $first) @{ $first = 0x1006; $online = 0x40; $second = 0x40 }) -join '|')
    Assert-SelfTestThrows 'a store without flags is refused' { Get-StoreOrder @($first, $online) @{ $first = 0 } }
    $list = Join-StoreList @($first, $online)
    Assert-SelfTestEqual 'the list is sixteen bytes a store' 32 $list.Length
    Assert-SelfTestEqual 'a list reads back as it was written' "$first|$online" ((Split-StoreList $list) -join '|')
    Assert-SelfTestThrows 'a list that is not whole is refused' { Split-StoreList ([byte[]]@(1, 2, 3)) }
    exit (Complete-SelfTest)
}

# The guard comes first: this changes an Outlook profile, so it may run on a test guest only.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser
Assert-OutlookNotRunning $OutlookRewritesProfileWhy

$root = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles\$ProfileName"
$section = "$root\9207f3e0a3b11019908b08002b2a56c2"
if (-not (Test-Path -LiteralPath $section)) { Write-Host "REFUSING: no Outlook profile '$ProfileName' with a list of stores"; exit 4 }
$ids = @(Split-StoreList ([byte[]](Get-Item -LiteralPath $section).GetValue('01023d00')))
$flags = @{}
foreach ($id in $ids) {
    $value = if (Test-Path -LiteralPath "$root\$id") { (Get-Item -LiteralPath "$root\$id").GetValue('00033009') }
    if ($null -ne $value) { $flags[$id] = [BitConverter]::ToInt32([byte[]]$value, 0) }
}
$ordered = @(Get-StoreOrder $ids $flags)
Write-Host "the profile's $($ids.Count) stores: $($ids -join ' ')"
if (($ordered -join ' ') -eq ($ids -join ' ')) { Write-Host 'STORE-ORDER-RIGHT: nothing to change'; exit 0 }
if (-not $Execute) { Write-Host "DRY RUN: -Execute to make it $($ordered -join ' ')"; exit 0 }
Set-ItemProperty -LiteralPath $section -Name '01023d00' -Value (Join-StoreList $ordered) -Type Binary
$now = @(Split-StoreList ([byte[]](Get-Item -LiteralPath $section).GetValue('01023d00')))
if (($now -join ' ') -ne ($ordered -join ' ')) { Write-Host "FAILED: the list reads $($now -join ' ')"; exit 1 }
Write-Host "STORE-ORDER-RIGHT: now $($now -join ' ')"
exit 0
