# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Copies files from this PC into a guest over PowerShell Direct.

.DESCRIPTION
    PowerShell Direct needs no network on the guest, and the offline guests have none. `Copy-VMFile` would need
    the Guest Service Interface switched on, and it only copies towards the guest.

    The session is in session 0, where Outlook cannot be started. Copying needs no Outlook; what does goes
    through Testbed/guest/Register-InteractiveTask.ps1.

.PARAMETER VMName
    Which guest to copy into: OutlookAI-Indexed, OutlookAI-Unindexed, OutlookAI-Build or OutlookAI-Exchange, or a
    clone. It has no default, because a default would copy to a machine you did not mean.

.PARAMETER Path
    One file on this PC, or several with a comma between them. A value that names a file as it stands is that
    file, comma and all.

.PARAMETER Destination
    Path on the guest: the file's own path for one file, a directory for several. A directory that is not there
    is made.

.PARAMETER Session
    An open session into that guest. The script uses it and leaves it open, and refuses one into another VM.
    Without it the script opens one of its own and closes it.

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
# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
# Opens the session to the guest, and opens it again when that fails.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

# Refuses a session into another VM than the one that is named: the files would go there, over whatever it has
# under these names, and the last line would name this one.
function Assert-SessionOf([string] $SessionVmId, [string] $Name) {
    $id = Get-TestbedVmId $Name
    if ($SessionVmId -ne $id) { throw "REFUSED: -Session is into the VM with the id '$SessionVmId', and $Name is '$id'. Nothing was copied." }
}
if ($null -ne $Session) { Assert-SessionOf ([string]$Session.VMId) $VMName }

# `pwsh -File` hands a list over as one value, and a folder's or a file's own name may hold a comma.
$named = @($Path | ForEach-Object { if (Test-Path -LiteralPath $_) { $_ } else { Split-CommaList $_ } })
$resolved = @()
foreach ($p in $named) {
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
