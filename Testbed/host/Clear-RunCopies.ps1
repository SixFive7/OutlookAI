# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Clears by hand what test runs left and their commits can make again: archives, package feeds,
    published payloads, add-in builds and build trees. Without -Execute it only says what would go.

.DESCRIPTION
    Both runners do this themselves: a run that passed removes its own copies, and every run clears those of
    the earlier runs, in every checkout of the repository, that ended 60 minutes ago or more. This script does
    the second without a run. -RepoPath takes one checkout whose work is done, -RunsRoot runs that were moved
    elsewhere. The rules are the same (RunCopies.ps1): every log, result, summary, screenshot and crash dump
    stays, a run that still goes is not touched, no link is followed, and a build tree that holds work is left.

    EXIT CODES: 0 done, also when something in use was left - it is listed; -SelfTest 1 when a check failed.

.PARAMETER RepoPath
    One checkout, and only its runs. Default: every checkout of the repository this script is in.

.PARAMETER RunsRoot
    Folders that hold runs, instead of the checkouts' .work\build-vm-runs and .work\guest-live-runs.

.PARAMETER KeepMinutes
    Leave a run alone until it ended this many minutes ago. Default: the runners' own 60. Fewer only together
    with -RepoPath or -RunsRoot: somebody may still be looking at a run of another checkout.

.PARAMETER Execute
    Remove them. Without it nothing is changed.

.PARAMETER SelfTest
    Tests RunCopies.ps1 on scratch folders under %TEMP%: what goes and what stays, a junction out of the run's
    folder, a path over 260 characters, a read-only file, a file in use, a run that still goes, two runs that
    clear at once, the keep time, which checkouts are looked in, the build trees through a stand-in for git, and
    how both runners call it. It uses no git and no Hyper-V.

.EXAMPLE
    pwsh -File Testbed/host/Clear-RunCopies.ps1                 # what the next run would clear
    pwsh -File Testbed/host/Clear-RunCopies.ps1 -RepoPath .claude/worktrees/<name> -KeepMinutes 0 -Execute
#>
[CmdletBinding(DefaultParameterSetName = 'Clear')]
param(
    [Parameter(ParameterSetName = 'Clear')] [string]   $RepoPath,
    [Parameter(ParameterSetName = 'Clear')] [string[]] $RunsRoot,
    [Parameter(ParameterSetName = 'Clear')] [int]      $KeepMinutes = -1,
    [Parameter(ParameterSetName = 'Clear')] [switch]   $Execute,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
. (Join-Path $PSScriptRoot 'RunCopies.ps1')

if ($SelfTest) { . (Join-Path $PSScriptRoot 'Clear-RunCopies.SelfTest.ps1'); exit (Invoke-SelfTest) }

if ($KeepMinutes -lt 0) { $KeepMinutes = $FailedRunKeepMinutes }
if ($KeepMinutes -lt $FailedRunKeepMinutes -and -not $RepoPath -and -not $RunsRoot) { throw "-KeepMinutes under $FailedRunKeepMinutes goes with -RepoPath or -RunsRoot: somebody may still be looking at a run of another checkout." }
$from = $PSScriptRoot
if ($RepoPath) { $from = $RepoPath }
$top = (@(Invoke-NativeCommand { & git -C $from rev-parse --show-toplevel 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0) { throw "'$from' is not inside a git repository: $top" }
$repo = [System.IO.Path]::GetFullPath($top)
# From PowerShell's own folder: .NET would take the one the process started in.
if ($RunsRoot) { $roots = @($RunsRoot | ForEach-Object { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($_) }) }
else { $roots = @(Get-RunRoots $repo -OnlyRepo:([bool]$RepoPath)) }
$r = Clear-EarlierRunCopies -Repo $repo -RunsRoot $roots -KeepMinutes $KeepMinutes -Execute ([bool]$Execute)
foreach ($run in $r.Runs) { Write-Host "  $run" }
$verb = 'would be freed (-Execute frees it)'
if ($Execute) { $verb = 'freed' }
Write-Host "$(Format-DiskSize $r.Bytes) of $($r.Runs.Count) run(s) $verb, in $($roots.Count) folder(s) of runs"
Write-Host "kept: $($r.Kept) that ended under $KeepMinutes minutes ago, $($r.Going) that still go or that another run is clearing, $($r.Unknown) without a lock or a summary, while a PowerShell as old as they are still runs"
foreach ($line in $r.Left) { Write-Host "  left: $line" }
exit 0
