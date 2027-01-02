# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    What the guest scripts that make Outlook profiles and stores share: the guard that keeps them off any other machine, the
    form of a .pst path, and a session with the running Outlook. Dot-sourced, never run on its own:

        . "$PSScriptRoot\OutlookMapiInterop.ps1"

.DESCRIPTION
    Windows PowerShell 5.1.

    Despite its name it makes no MAPI call, and no script here does. Where each job is done:

      create a profile            New-TierProfile.ps1 and New-OutlookProfile.ps1, by importing a .prf file
      add a data file             Add-OutlookPstStore.ps1, with NameSpace.AddStoreEx
      name a store                Rename-OutlookStore.ps1, by renaming its root folder
      choose the default profile  Set-DefaultOutlookProfile.ps1, in the registry
      delete a profile            by hand, in Windows' Mail control panel. Never delete a profile's registry key: that leaves
                                  its data files behind and the default profile pointing at nothing.

    Who ever needs Extended MAPI from PowerShell: declare IProfAdmin as {0002031C-0000-0000-C000-000000000046},
    IMsgServiceAdmin as {0002031D-...} and IMsgServiceAdmin2 as {00020387-...}, as in Microsoft's MAPIStubLibrary. With a
    wrong id the cast of the object fails with E_NOINTERFACE, which looks as if Office did not support it.
#>

$ErrorActionPreference = 'Stop'

# The guest guard, the first call of every script that writes. These scripts create and change Outlook profiles and stores;
# on the workstation that would be a real profile with other people's mailboxes in it. The guests log on by themselves as
# vmadmin (Testbed/README.md section 2), and no other machine here does. No switch turns it off: the only way past it is to
# name another user.
function Assert-TestbedGuest {
    param([string[]] $ExpectedUser = @('vmadmin'))

    $who = $env:USERNAME
    foreach ($candidate in $ExpectedUser) {
        if ($who -eq $candidate) { return }
    }

    throw @"
REFUSING TO RUN. This session is logged on as '$who', which is not one of: $($ExpectedUser -join ', ').

These scripts create and reconfigure Outlook profiles and stores. On the maintainer's workstation
that would operate on a real profile carrying real mail and delegate mailboxes.

The testbed guests autologon as 'vmadmin' (Testbed/README.md section 2). If you are building the
SECOND Windows account - the unindexed one in Docs/live-tier-on-the-vm.md section 2.4 - it has a
different name and nothing here can guess it, so pass it explicitly:

    -ExpectedUser <that account's username>

Do not 'fix' this by widening the default. The default is the guard.
"@
}

<#
    The -Why that the scripts which write a profile give Assert-OutlookNotRunning (ScriptHelpers.ps1). Add-OutlookPstStore.ps1
    does not: it works through the object model and needs a running Outlook.
#>
$OutlookRewritesProfileWhy = @"
What this script writes is read by Outlook at STARTUP, and a running Outlook writes its own view
of the profile back when it closes - which silently reverts whatever was just written. A forced
kill can leave the profile mid-write.
"@

<#
    The one spelling of a .pst path. Outlook writes the path it reports back in its own way, so a comparison with what somebody
    typed can miss; every comparison in these scripts uses what this returns. The file need not exist, because Outlook makes
    it. The folder has to.
#>
function Resolve-PstPath {
    param([Parameter(Mandatory = $true)] [string] $Path)

    $full = [System.IO.Path]::GetFullPath($Path)
    $directory = [System.IO.Path]::GetDirectoryName($full)
    if (-not (Test-Path -LiteralPath $directory)) {
        throw "The directory for the PST does not exist: $directory. Create it first; Outlook creates the .pst, not the folder."
    }
    return $full
}

<#
    Attaches to Outlook through COM, gives its MAPI NameSpace to a script block, and releases everything afterwards.

    Never call exit inside -Body: it can skip the release, and an Outlook that still has references held does not close
    cleanly. Return a value or throw. This never quits Outlook.

    It works on the default profile. NameSpace.Logon could open another one, but it can also raise the profile picker, and a
    dialog on a guest without a person is a hang. So make the profile you mean the default first
    (Set-DefaultOutlookProfile.ps1), and check $ns.CurrentProfileName in -Body.
#>
function Invoke-WithOutlookSession {
    param([Parameter(Mandatory = $true)] [scriptblock] $Body)

    $outlook = $null
    $ns = $null
    try {
        $outlook = New-Object -ComObject Outlook.Application
        $ns = $outlook.GetNamespace('MAPI')

        # olFolderInbox = 6. This call starts MAPI on the default profile. It fails when that profile has no store, and the
        # bare HRESULT would read as a broken Outlook.
        try { $null = $ns.GetDefaultFolder(6) }
        catch {
            throw @"
Could not open the default profile's Inbox, so MAPI was never initialised and nothing below it can
be trusted. Underlying error: $($_.Exception.Message)

The usual cause is not a broken Outlook. It is that the DEFAULT profile has no store - a profile
built with no PST has nowhere for an Inbox to be. Check which profile is default, and what it
holds:

    .\Set-DefaultOutlookProfile.ps1 -ListOnly
"@
        }

        & $Body $ns
    }
    finally {
        foreach ($reference in @($ns, $outlook)) {
            if ($null -ne $reference) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($reference) }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
