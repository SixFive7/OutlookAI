# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

<#
.SYNOPSIS
    Gives an Outlook store an exact display name, by renaming its root folder.

.DESCRIPTION
    Runs on a test guest, in the interactive session and with the same rights as Outlook, under Windows PowerShell 5.1. It
    needs OutlookMapiInterop.ps1 and ScriptHelpers.ps1 beside it, and refuses any other machine, a dry run included, because
    even that lists the stores of a profile.

    Outlook makes the data file of the live tests' account itself (New-TierProfile.ps1) and calls it 'Outlook Data File'. The
    live tests find their mailbox by the store's display name and use that name as an address, so it has to be the account's
    address.

    Store.DisplayName cannot be written. It follows the name of the store's root folder, '@' included, and the account stays
    bound to its store (Office LTSC 2024, 16.0.17932). No mail is created, changed, moved or deleted.

.PARAMETER StoreFilePath
    The .pst whose store is renamed, compared with Store.FilePath as a full path and without regard to case.

.PARAMETER DisplayName
    The name to set. For the live tests' store this has to be the account's address.

.PARAMETER Execute
    Rename. Without it, reports what it would do and changes nothing.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.EXAMPLE
    .\Rename-OutlookStore.ps1 -StoreFilePath C:\OutlookAI-Tier\Outlook.pst -DisplayName tier@vm.invalid
    .\Rename-OutlookStore.ps1 -StoreFilePath C:\OutlookAI-Tier\Outlook.pst -DisplayName tier@vm.invalid -Execute
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $StoreFilePath,
    [Parameter(Mandatory = $true)] [string] $DisplayName,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch] $Execute
)

$ErrorActionPreference = 'Stop'

# Before anything else: every path below opens Outlook.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser

. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($DisplayName -match '[\\/]') {
    throw "'$DisplayName' contains a slash. '/' is the one character Outlook is consistently reported to reject in a folder name."
}

$target = $StoreFilePath
try { $target = [System.IO.Path]::GetFullPath($StoreFilePath) } catch {}

$ol = $null
$ns = $null
try {
    # GetDefaultFolder starts MAPI on the default profile. NameSpace.Logon can ask for a profile even when one is the default.
    $ol = New-Object -ComObject Outlook.Application
    $ns = $ol.GetNamespace('MAPI')
    $null = $ns.GetDefaultFolder(6)

    $store = $null
    for ($i = 1; $i -le $ns.Stores.Count; $i++) {
        $s = $ns.Stores.Item($i)
        if ($s.FilePath -and ($s.FilePath -ieq $target)) { $store = $s; break }
    }
    if (-not $store) {
        Say "Stores in this profile:"
        for ($i = 1; $i -le $ns.Stores.Count; $i++) {
            $s = $ns.Stores.Item($i)
            Say ("    '{0}'  {1}" -f $s.DisplayName, $s.FilePath)
        }
        throw "No store in this profile has FilePath '$target'."
    }

    $root = $store.GetRootFolder()
    Say ("current: Store.DisplayName='{0}'  root.Name='{1}'" -f $store.DisplayName, $root.Name)

    if ($store.DisplayName -ceq $DisplayName) {
        Say "Already named '$DisplayName'. Nothing to do."
        return
    }
    if (-not $Execute) {
        Say "DRY RUN. Would rename to '$DisplayName'. Re-run with -Execute."
        return
    }

    $root.Name = $DisplayName
    Start-Sleep -Seconds 2

    # Read back from the collection: $store could still give the value that was just set.
    $after = $null
    for ($i = 1; $i -le $ns.Stores.Count; $i++) {
        $s = $ns.Stores.Item($i)
        if ($s.FilePath -and ($s.FilePath -ieq $target)) { $after = $s; break }
    }
    if (-not $after) { throw "The store vanished from the profile after the rename." }

    Say ("after:   Store.DisplayName='{0}'  root.Name='{1}'" -f $after.DisplayName, $after.GetRootFolder().Name)
    if ($after.DisplayName -cne $DisplayName) {
        throw "Store.DisplayName reads '$($after.DisplayName)', not '$DisplayName'. The root folder was renamed but the store did not follow."
    }
    Say "OK - Store.DisplayName is '$DisplayName'."
}
finally {
    foreach ($v in @($ns, $ol)) {
        if ($v) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($v) }
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
