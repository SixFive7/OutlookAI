# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Copies a file into the guest over PowerShell Direct.

.DESCRIPTION
    PowerShell Direct needs no network on the guest, which is the point: the testbed's guest is
    meant to have no route to the outside once the toolchain is in, and a file transfer that
    needed one would undo that.

    This lands in SESSION 0. That is fine for what this does - copying bytes touches no COM - but
    it is why nothing here starts Outlook or runs a corpus verb. Those go through
    Testbed/guest/Register-InteractiveTask.ps1.

    `Copy-VMFile` is deliberately not used. It needs the Guest Service Interface integration
    service enabled, it is host-to-guest only, and it gives no error worth reading when the
    service is off. A PSSession over VMBus does both directions with one mechanism.

.PARAMETER VMName
    MANDATORY. Which guest to copy into. There is no default: FOUR MACHINES COEXIST -
    OutlookAI-Indexed, OutlookAI-Unindexed, OutlookAI-Build and OutlookAI-Exchange - and a default that silently
    picks one of four is the exact shape of mistake this testbed keeps making. Here it would be
    staging a payload on a machine you were not looking at, which then looks like a copy that
    did not happen.

.PARAMETER Path
    Host file to copy. Repeatable.

.PARAMETER Destination
    Guest path. A directory when several files are given; a file path when one is.

.PARAMETER Session
    A session into that guest which the caller holds: used, and left open. Without it the script
    opens one of its own and closes it.

.EXAMPLE
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName OutlookAI-Indexed -Path .work/testbed-payload/McpServer.zip -Destination C:\OutlookAI-Q5\McpServer.zip
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $VMName,
    [Parameter(Mandatory = $true)] [string[]] $Path,
    [Parameter(Mandatory = $true)] [string] $Destination,
    [string] $RepoRoot,
    [System.Management.Automation.Runspaces.PSSession] $Session
)
# Defaults that need $PSScriptRoot are set HERE, not in param(). Windows PowerShell 5.1 leaves
# $PSScriptRoot empty while param() defaults are evaluated under -File, so a default built from
# it threw before the script ran. Measured 2026-09-24; this repository targets 5.1 (Q78).
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

# The session to the guest is opened there, and opened again when that fails.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

$resolved = @()
foreach ($p in $Path) {
    $item = Resolve-Path -LiteralPath $p -ErrorAction SilentlyContinue
    if (-not $item) { throw "Not found on the host: $p" }
    $resolved += $item.Path
}

$opened = $null
if ($null -eq $Session) {
    $cred = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $VMName
    $opened = Open-TestbedSession -VMName $VMName -Credential $cred -Say { param($line) Write-Host "  $line" }
    $Session = $opened
}
try {
    $destDir = Split-Path -Parent $Destination
    if ($resolved.Count -gt 1) { $destDir = $Destination }
    if ($destDir) {
        Invoke-Command -Session $session -ScriptBlock {
            param($d)
            if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Force -Path $d | Out-Null }
        } -ArgumentList $destDir
    }

    foreach ($p in $resolved) {
        $target = $Destination
        if ($resolved.Count -gt 1) { $target = Join-Path $Destination (Split-Path -Leaf $p) }
        Write-Host "  -> $target"
        Copy-Item -LiteralPath $p -Destination $target -ToSession $session -Force
    }
}
finally {
    if ($null -ne $opened) { Remove-PSSession $opened }
}

Write-Host "Copied $($resolved.Count) file(s) into $VMName."
