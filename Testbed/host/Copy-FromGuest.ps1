# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Copies results, logs and the corpus manifest from a guest to this PC.

.DESCRIPTION
    By default it takes:

        corpus-*.jsonl      the manifest, the only thing that can remove the corpus
        *.log               build and run logs

    THE MANIFEST. `corpus-teardown` deletes only what the manifest records, by EntryID and subject tag, and
    the mailbox-safety rules allow no other way. Without it a corpus cannot be removed. So copy it after every
    corpus build and after every re-anchor, which appends a replacement line for each item.

    WHERE THEY LAND: the gitignored live-fixtures directory. A manifest is megabytes of EntryIDs of one
    machine's mailbox, and measurements are numbers about one machine; neither belongs in the repository. What
    makes the corpus again is in it, in Testbed/testbed.json.

        <Destination>\corpus-<corpusId>.jsonl       manifests, in the root that all guests share
        <Destination>\<VMName>\*.log                everything else, in a directory for each guest

    Two corpora have two ids, vm-indexed and vm-unindexed (Testbed/README.md section 3), so their manifests
    have two names. The manifests share one root to keep it that way: when two guests are given the same id,
    their manifests meet here and the script refuses. In a directory for each guest nobody would see it.
    Transcripts and logs have the same name on every guest, so they need a directory for each.

    A transcript or log that stands directly in the root is left alone, and every run warns about it: nothing
    says which guest wrote it.

    The guest hashes every file before anything is copied. A file that is already here with other content is
    refused and not overwritten: a manifest because nothing else can remove its corpus, a transcript or log
    because its measurement cannot be taken again once the machine has changed. -Force overwrites.

    A file comes in under a name of its own and gets its real one when it is whole, so a copy that breaks off
    leaves nothing that looks like a result, and a file that appeared here in the meantime is refused too. A
    name that the guest gives must be a plain file name: with a folder in it the whole copy is refused.

.PARAMETER VMName
    Which guest to copy from: OutlookAI-Indexed, OutlookAI-Unindexed, OutlookAI-Build or OutlookAI-Exchange, or a
    clone. It has no default, because a default would copy from a machine you did not mean.

    It is also the name of the subdirectory for the results, so it must be a single path segment. A Hyper-V
    name may hold a separator; the script refuses one that does.

.PARAMETER GuestPath
    Directory on the guest to collect from. Default C:\OutlookAI-Q5, where the guest's tools are.

.PARAMETER Include
    File name patterns to copy, with a comma between them. A file named corpus-*.jsonl is treated as a
    manifest, whichever pattern matched it.

.PARAMETER Destination
    Directory on this PC. Default: the gitignored live-fixtures/vm-corpus. Manifests go into it directly,
    the rest into <Destination>\<VMName>.

.PARAMETER Force
    Overwrite a file that is already here with other content. Use it when the copy on the guest is the newer
    one of the same thing: after a rebuild, a re-anchor or a new measurement of the same guest.

.EXAMPLE
    pwsh -File Testbed/host/Copy-FromGuest.ps1 -VMName OutlookAI-Indexed
    pwsh -File Testbed/host/Copy-FromGuest.ps1 -VMName OutlookAI-Unindexed
    pwsh -File Testbed/host/Copy-FromGuest.ps1 -VMName OutlookAI-Indexed -Include *.jsonl -Destination C:\somewhere\else
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $VMName,
    [string]   $GuestPath = 'C:\OutlookAI-Q5',
    [string[]] $Include = @('corpus-*.jsonl', '*.log'),
    [string]   $Destination,
    [switch]   $Force,
    [string]   $RepoRoot
)
# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
$Include = @(Split-CommaList $Include)
# Get-FileHash comes from the Utility module. Windows PowerShell 5.1 started from PowerShell 7 loads
# 7's copy of that module, which lacks it there; this loads the shell's own.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')
# Opens the session to the guest, and opens it again when that fails.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

# A manifest is recognised by its name, for the directory it goes to and for the message of a refusal.
$ManifestPattern = 'corpus-*.jsonl'

# Whether a name is one plain part of a path. With a separator or a drive in it, it would name another folder.
function Test-PathPart([string] $Name) {
    return ([bool]$Name.Trim() -and $Name -notmatch '[\\/:\*\?"<>\|]' -and $Name -ne '.' -and $Name -ne '..')
}

# A file from the guest, under its own name here once it is whole. -Replace lets it take the place of the file
# that stands there; without it, one that appeared since the check before the copy is refused.
function Receive-GuestFile {
    param($Session, [object] $File, [string] $Target, [bool] $Replace)
    $part = "$Target.$([Guid]::NewGuid().ToString('N')).part"
    try {
        Copy-Item -LiteralPath $File.FullName -Destination $part -FromSession $Session -Force -ErrorAction Stop
        # Half a manifest, or one that is being written, names half of what may be removed from a store.
        if ($File.Name -like $ManifestPattern -and $File.Sha256 -and (Get-FileHash -LiteralPath $part -Algorithm SHA256).Hash -ne $File.Sha256) { throw "REFUSED: $($File.Name) changed on the guest while it was copied. Let what writes it finish, and copy again." }
        if ($Replace) { Move-Item -LiteralPath $part -Destination $Target -Force; return }
        # Throws when the file is there: two copies can both have seen no file a moment ago.
        try { [System.IO.File]::Move($part, $Target) }
        catch { throw "REFUSED: $Target came to be here while $($File.Name) was copied, from another copy at the same time. It was left as it is: copy again, and the two are compared." }
    }
    finally { if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force } }
}

# The guest's name becomes a directory name. With a separator in it the results would land outside the
# destination or under another name.
if ($VMName -ne $VMName.Trim() -or -not (Test-PathPart $VMName)) {
    throw "REFUSED: -VMName '$VMName' is not usable as a directory name. It names the subdirectory this guest's results land in, and a name that is not a single plain path segment would file them somewhere other than where you would look for them. Rename the VM, or pass -Destination and pull one guest at a time."
}

if (-not $Destination) {
    $Destination = Join-Path $RepoRoot 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\vm-corpus'
}
New-Item -ItemType Directory -Force -Path $Destination | Out-Null
$GuestDestination = Join-Path $Destination $VMName

# Transcripts and logs that stand directly in the root: nothing says which guest wrote them. Looked for
# before the session is opened, so that the warning also shows when the copy below refuses.
$legacyFlat = @(Get-ChildItem -LiteralPath $Destination -File -ErrorAction SilentlyContinue |
        Where-Object {
            $n = $_.Name
            ($n -notlike $ManifestPattern) -and (($Include | Where-Object { $n -like $_ }).Count -gt 0)
        })
if ($legacyFlat.Count -gt 0) {
    Write-Warning "$($legacyFlat.Count) file(s) stand directly in $Destination, and nothing says which guest wrote them:"
    foreach ($l in $legacyFlat) { Write-Warning "    $($l.Name)" }
    Write-Warning 'They are left as they are: filed under a guess, a file would put one machine''s numbers under the other'
    Write-Warning 'when the indexed and the unindexed guest are compared. Move each into the folder of the guest that'
    Write-Warning 'wrote it if you know which one it was, or delete it if you do not. This is said at every copy until'
    Write-Warning 'they are gone.'
    Write-Host ''
}

# What the guest lists: each file with its hash, taken there before anything is copied, so that the host
# can refuse before it overwrites.
#
# A file that is still open for writing has no hash, and Copy-Item cannot open it either, which would end
# the whole copy. What it holds now is copied beside it with shared reading, and that copy is fetched
# (InUse). One that lets nobody read it is left out (LeftOut). Both are said. A manifest is neither: half
# a manifest names half of what may be removed from a store, so there the copy fails.
$ListGuestFiles = {
    param($root, $patterns, $manifests)
    if (-not (Test-Path -LiteralPath $root)) { return @() }
    Get-ChildItem -LiteralPath $root -File |
        Where-Object { $n = $_.Name; ($patterns | Where-Object { $n -like $_ }).Count -gt 0 } |
        ForEach-Object {
            $file = [pscustomobject]@{ FullName = $_.FullName; Name = $_.Name; Length = $_.Length; Sha256 = $null; InUse = $false; LeftOut = '' }
            try { $file.Sha256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256 -ErrorAction Stop).Hash }
            catch { }
            if (-not $file.Sha256 -and $file.Name -notlike $manifests) {
                try {
                    $beside = Join-Path ([System.IO.Path]::GetTempPath()) 'copy-from-guest'
                    New-Item -ItemType Directory -Force -Path $beside | Out-Null
                    $beside = Join-Path $beside $file.Name
                    $from = [System.IO.File]::Open($file.FullName, 'Open', 'Read', 'ReadWrite, Delete')
                    try {
                        $to = [System.IO.File]::Create($beside)
                        try { $from.CopyTo($to); $file.Length = $to.Length } finally { $to.Dispose() }
                    }
                    finally { $from.Dispose() }
                    $file.FullName = $beside
                    $file.InUse = $true
                }
                catch { $file.LeftOut = $_.Exception.GetBaseException().Message }
            }
            $file
        }
}

$cred = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $VMName
$session = Open-TestbedSession -VMName $VMName -Credential $cred -Say { param($line) Write-Host "  $line" }
try {
    $files = Invoke-Command -Session $session -ScriptBlock $ListGuestFiles -ArgumentList $GuestPath, $Include, $ManifestPattern

    if (-not $files -or $files.Count -eq 0) {
        Write-Warning "Nothing matched $($Include -join ', ') under $GuestPath on $VMName."
        Write-Warning 'If you expected a manifest here, look wider before concluding it is lost:'
        Write-Warning '  Get-ChildItem C:\ -Recurse -Filter corpus-*.jsonl -ErrorAction SilentlyContinue'
        return
    }

    $elsewhere = @($files | Where-Object { -not (Test-PathPart $_.Name) })
    if ($elsewhere.Count -gt 0) { throw "REFUSED: $VMName lists '$($elsewhere[0].Name)', which is no plain file name. Nothing was copied." }

    # Made only when there is something for it, so that an empty directory does not suggest results.
    $pulledResults = @($files | Where-Object { $_.Name -notlike $ManifestPattern }).Count -gt 0
    if ($pulledResults) {
        New-Item -ItemType Directory -Force -Path $GuestDestination | Out-Null
    }

    foreach ($f in $files) {
        if ($f.LeftOut) { Write-Host "  LEFT OUT: $($f.Name) - $($f.LeftOut)"; continue }
        if ($f.InUse) { Write-Host "  IN USE: $($f.Name) - what it held at this moment" }
        $isManifest = $f.Name -like $ManifestPattern
        if ($isManifest) { $targetDir = $Destination } else { $targetDir = $GuestDestination }
        $target = Join-Path $targetDir $f.Name

        $there = Test-Path -LiteralPath $target
        if (-not $Force -and $there) {
            if (-not $f.Sha256) {
                throw @"
REFUSED: $target already exists here, and $($f.Name) could not be hashed on $VMName - so there is
no way to tell whether the incoming copy is the same file, a newer one, or another machine's.

A file open for writing is the usual cause: a build or a measurement still running on the guest.
Let it finish and pull again. If you already know the incoming copy is the one you want, -Force.
"@
            }

            $existing = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
            if ($existing -ne $f.Sha256 -and $isManifest) {
                throw @"
REFUSED: $target already exists here and holds DIFFERENT content from the copy on $VMName.

That file is a corpus manifest - the EntryID allowlist 'corpus-teardown' requires, and the file
'corpus-verify' reads to decide whether a corpus is still measurable. Teardown deletes only what a
manifest records, by EntryID AND ordinal subject tag, both required; there is no second route the
mailbox-safety rules permit. Replace the wrong one and the corpus it described becomes items in a
real store that nothing is entitled to remove, and the loss is silent - a manifest that is 2.9 MB
of plausible EntryIDs for the wrong machine looks exactly like the right one.

Stopping costs you one command. Overwriting costs a store nobody can clean up.

Manifests are the one part of the pull that lands in the shared root, and this refusal is why:
two manifests with the same name mean two corpora that share a corpus id, and a folder per guest
would hide that instead of showing it. They should not share one: give each guest its own id
(vm-indexed, vm-unindexed - Testbed/README.md section 3), rebuild with it, and the names stop
colliding. If this really is a newer copy of the SAME corpus - after a rebuild, or a re-anchor -
move the old one aside and re-run, or pass -Force.
"@
            }
            elseif ($existing -ne $f.Sha256) {
                throw @"
REFUSED: $target already exists here and holds DIFFERENT content from the copy on $VMName.

This directory is $VMName's alone, so the file underneath is an EARLIER PULL OF THIS SAME GUEST -
not another machine's, which is what the per-guest directory rules out. Almost always that means
you re-ran the measurement or the build and this is the newer transcript.

Nothing in a real store depends on this file the way it depends on a manifest. What it does hold
is a measurement of one machine at one moment, and once that machine has been rebuilt, re-indexed
or re-anchored the old numbers cannot be taken again. Comparing the indexed and the unindexed
guest is the entire reason there are two of them.

So: -Force if the incoming copy is the one you want, or move the old one aside first if you want
to keep both.
"@
            }
        }

        $shown = $f.Name
        if (-not $isManifest) { $shown = Join-Path $VMName $f.Name }
        Write-Host ("  {0,-44} {1,10:N0} bytes" -f $shown, $f.Length)
        Receive-GuestFile -Session $session -File $f -Target $target -Replace ($Force -or $there)
    }
}
finally {
    Remove-PSSession $session
}

Write-Host ''
Write-Host "Manifests      -> $Destination"
# Named only when something landed there.
if ($pulledResults) { Write-Host "Results, logs  -> $GuestDestination" }
else { Write-Host "Results, logs  -> nothing matched this time; $GuestDestination was not created." }
Write-Host 'Both are gitignored. The manifest is the only thing that can tear the corpus down - keep a copy off this machine too.'
Write-Host 'Manifests share one folder, so that two corpora with one id collide, and visibly.'
Write-Host 'Everything else has a folder per guest, because a transcript does not say which machine wrote it.'
