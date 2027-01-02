# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Where testbed VM leases are and how they are read and claimed. Dot-sourced by every script that takes
    or reads one, so that they cannot disagree.

.DESCRIPTION
    The leases are in one fixed folder of the PC:

      - not in the repository: a lease holds a process id of this PC and means nothing on another one;
      - not in a user's profile: the idle-saver runs as a scheduled task and reads the leases that people
        and scripts write from their own shells. With a folder per user it could save a VM that is in use.

    Nothing here is secret: a lease says that a VM is in use, by which process, until when and why.
#>

# Set by a -SelfTest to a scratch directory; empty, the leases are the machine's.
$TestbedLeaseDirectoryOverride = ''

function Get-TestbedLeaseDirectory {
    [CmdletBinding()]
    param()

    $dir = [string]$TestbedLeaseDirectoryOverride
    if (-not $dir) { $dir = Join-Path $env:SystemDrive 'OutlookAI-Testbed\leases' }
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    return $dir
}

function Get-TestbedLease {
    <#
    .SYNOPSIS
        The live lease for a VM, or $null. An expired or unreadable lease counts as absent.
    .DESCRIPTION
        An unreadable lease counts as absent so that one truncated file cannot keep a VM running for good,
        which nobody would notice. The price is a VM that is saved while somebody uses it, which shows at
        once and is put right by starting it again.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)] [string] $VMName)

    $path = Join-Path (Get-TestbedLeaseDirectory) "$VMName.lease.json"
    if (-not (Test-Path -LiteralPath $path)) { return $null }

    try {
        $lease = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        # By the epoch number, never by expiresUtc: ConvertFrom-Json turns an ISO-8601 string into a
        # DateTime without its UTC mark, and ToUniversalTime() then shifts it by the time zone's offset,
        # so a lease reads as expired hours before it is.
        $expiresUnix = [long]$lease.expiresUnix
    } catch {
        Write-Verbose "Lease for $VMName is unreadable ($($_.Exception.Message)); treating as absent."
        return $null
    }

    if ($expiresUnix -le [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) { return $null }
    return $lease
}

function Enter-TestbedLeaseClaim {
    <#
    .SYNOPSIS
        An exclusive hold on a VM's lease, for a caller that reads it and then acts on what it read.
        Dispose it as soon as that is done.
    .DESCRIPTION
        Reading a lease and writing one are two steps, and two callers that find the same VM free at the
        same moment would both take it. The first would find out only at its next renewal, after the other
        had restored a checkpoint under its run. This makes the two one step: a file beside the lease,
        opened with no sharing and held from the read to the write. Set-TestbedLease.ps1 takes it itself,
        so a caller of that script does not hold it. The idle-saver holds it while it saves a VM.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)] [string] $VMName, [int] $TimeoutSeconds = 60)

    if ($VMName -notmatch '^[A-Za-z0-9._-]{1,64}$') { throw "VM name '$VMName' is not a plain name; refusing to build a path from it." }
    $path = Join-Path (Get-TestbedLeaseDirectory) "$VMName.claim"
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ($true) {
        try { return [System.IO.File]::Open($path, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None) }
        catch [System.IO.IOException] {
            if ((Get-Date) -ge $deadline) { throw "the lease claim on $VMName stayed held for $TimeoutSeconds s" }
            Start-Sleep -Milliseconds 200
        }
    }
}
