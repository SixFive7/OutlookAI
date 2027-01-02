# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Loads the guest credential from the gitignored live-fixtures directory. Never prints it.

.DESCRIPTION
    THIS FILE HOLDS NO CREDENTIAL AND MUST NEVER HOLD ONE: this repository is public. It names the one place
    where a guest credential is, and its shape, so that no other script holds one:

        McpServer/OutlookAI.McpServer.Tests/live-fixtures/vm-credentials.json

    gitignored by the `McpServer/**/live-fixtures/` rule. Tools/Checks/check-testbed-references.ps1 checks that
    the rule still covers it.

        {
          "vmName":     "",
          "username":   "<the guest account>",
          "password":   "<the guest account's password>",
          "rotatedUtc": "2026-08-24T00:00:00Z",
          "rotatedWhy": "<why, so the next rotation has context>",
          "note":       "<anything a reader needs>"
        }

    `vmName` ties a credential to one guest. Empty, as it is here, means any guest: one account serves every
    testbed VM. Fill it in only for a credential of one machine alone; every other machine is then refused.

    Write the file by hand when you make the guest account. Set the password to never expire: a maximum
    password age makes every run fail weeks later.

    To change the password once the guest has a mail account, change it as the account itself. A reset by an
    administrator destroys the account's DPAPI master key, and the password Outlook saved goes with it.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.PARAMETER VMName
    Which guest the credential is for. When the file's `vmName` has a value it must be this one, so that a
    credential of one guest is never given to another. It has no default, because a default would pick a
    machine the caller did not mean.

.OUTPUTS
    [PSCredential]

.EXAMPLE
    $cred = & Testbed/host/Get-GuestCredential.ps1 -VMName OutlookAI-Indexed
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [Parameter(Mandatory = $true)] [string] $VMName
)
# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

# ConvertTo-SecureString comes from the Security module, and Windows PowerShell 5.1 started from
# PowerShell 7 cannot load 7's copy of it. This loads the shell's own, for this script and for its
# caller.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')

$path = Join-Path $RepoRoot 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\vm-credentials.json'
if (-not (Test-Path -LiteralPath $path)) {
    throw @"
No guest credential at:
    $path
That directory is gitignored and machine-local, so a fresh clone never has it. Create it with
the shape documented in the header of this script. Never put it anywhere else.
"@
}

$json = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json

foreach ($field in @('username', 'password')) {
    if (-not $json.PSObject.Properties.Name.Contains($field) -or [string]::IsNullOrWhiteSpace($json.$field)) {
        throw "vm-credentials.json is missing '$field'. See the header of $PSCommandPath."
    }
}

# An empty `vmName` means any guest: one credential file serves every testbed VM.
if ($VMName -and $json.PSObject.Properties.Name.Contains('vmName') -and $json.vmName -and $json.vmName -ne $VMName) {
    throw @"
vm-credentials.json holds a credential pinned to '$($json.vmName)', not '$VMName'. Refusing to use it.
One account serves all four VMs - OutlookAI-Indexed, OutlookAI-Unindexed, OutlookAI-Build and OutlookAI-Exchange -
so the intended setting for that field is an empty string. Clear it, or create a per-guest credential file.
"@
}

# The user name is shown because a wrong account otherwise looks like a wrong password. The password
# goes to no stream, no log and no variable that outlives this call.
Write-Verbose "Guest credential loaded for user '$($json.username)'."

New-Object System.Management.Automation.PSCredential(
    $json.username,
    (ConvertTo-SecureString $json.password -AsPlainText -Force))
