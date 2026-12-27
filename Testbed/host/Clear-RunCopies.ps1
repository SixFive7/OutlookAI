#Requires -Version 5.1
<#
.SYNOPSIS
    Clears, by hand, what a checkout's test runs left that their commits can make again: archives, package
    feeds, published payloads, add-in builds and build trees. Without -Execute it only says what would go.

.DESCRIPTION
    Both runners do this themselves (RunCopies.ps1, whose banner has the rules): a run that passed removes its
    own copies, and every run clears those of the checkout's earlier runs that did not pass and ended
    60 minutes ago or more. This is for a checkout that will see no further run - a worktree whose work is
    done - and for runs already moved elsewhere, whose folder -RunsRoot names. It keeps the same rules: every
    log, result, summary, screenshot and crash dump stays, a run that still goes is not touched, no link is
    followed, and a build tree with a change no commit has is left.

    EXIT CODES: 0 done, also when something in use was left - it is listed; -SelfTest 1 when a check failed.

.PARAMETER RepoPath
    The checkout. Default: the one this script is in.

.PARAMETER RunsRoot
    Folders that hold runs, instead of the checkout's .work\build-vm-runs and .work\guest-live-runs.

.PARAMETER KeepMinutes
    Leave a run that did not pass alone until it ended this many minutes ago. Default: the runners' own 60.

.PARAMETER Execute
    Remove them. Without it nothing is changed.

.PARAMETER SelfTest
    RunCopies.ps1 on scratch folders under %TEMP%: what goes and what stays, a junction out of the run's
    folder, a path over 260 characters, a read-only file, a file in use, a run that still goes, the keep time,
    the build trees through a stand-in for git, and that both runners use it as it is meant. No git, no
    Hyper-V. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/Clear-RunCopies.ps1                 # what would go from this checkout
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

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "Clear-RunCopies.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Scratch folders only: no git, no Hyper-V."
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-runcopies-' + [guid]::NewGuid().ToString('N'))
    $root = Join-Path $scratch 'guest-live-runs'
    [void][System.IO.Directory]::CreateDirectory($root)

    function New-TestFile([string] $Path, [int] $Bytes = 10) {
        $long = Get-LongPath $Path
        [void][System.IO.Directory]::CreateDirectory($long.Substring(0, $long.LastIndexOf('\')))
        [System.IO.File]::WriteAllBytes($long, (New-Object byte[] $Bytes))
    }
    # A run's folder with every copy the runners make, ten bytes a file, and everything a run keeps.
    function New-TestRun([string] $Name, [string] $Verdict = '', [switch] $Lock) {
        $dir = Join-Path $root $Name
        foreach ($relative in $RunCopyPaths) {
            if ($relative.EndsWith('.zip')) { New-TestFile (Join-Path $dir $relative) }
            else { New-TestFile (Join-Path $dir (Join-Path $relative 'sub\file.bin')) }
        }
        foreach ($relative in $keeps) { New-TestFile (Join-Path $dir $relative) }
        if ($Verdict) { [System.IO.File]::WriteAllText((Join-Path $dir 'summary.json'), ('{"verdict":"' + $Verdict + '"}')) }
        if ($Lock) { New-TestFile (Join-Path $dir $RunLockName) 0 }
        return $dir
    }
    function Get-Missing([string] $Dir) { return @($keeps | Where-Object { -not (Test-Path -LiteralPath (Join-Path $Dir $_)) }) }
    # git as the build trees meet it: each call recorded, the answer by the subcommand.
    $script:gitCalls = New-Object System.Collections.Generic.List[string]
    $script:gitSays = @{}
    $fakeGit = {
        param([string[]] $GitArguments)
        $line = $GitArguments -join ' '
        $script:gitCalls.Add($line)
        foreach ($key in @($script:gitSays.Keys)) { if ($line.Contains($key)) { return $script:gitSays[$key] } }
        if ($line.Contains('for-each-ref')) { return [pscustomobject]@{ ExitCode = 0; Text = 'refs/heads/x' } }
        if ($line.Contains('worktree remove')) { [System.IO.Directory]::Delete((Get-LongPath $GitArguments[-1]), $true) }
        return [pscustomobject]@{ ExitCode = 0; Text = '' }
    }
    $keeps = @(
        'run.log', 'summary.txt', 'request.json', 'publish-guest.log', 'live-test-settings.json', 'guest\staging.log', 'vm\run.log', 'vm\trx\suite.trx', 'feed\publish.log',
        'payload\publish-McpServer.log', 'livetier\restore-OutlookAI.Core.log', 'livetier\feedcheck-OutlookAI.Core.log', 'released\publish-McpServer.log', 'addin\msbuild.log', 'addin\iscc.out.txt',
        'results\OutlookAI-Indexed\live.trx', 'results\OutlookAI-Indexed\window.png', 'results\OutlookAI-Indexed\source\Source.zip', 'dumps\OutlookAI-Indexed\OUTLOOK.EXE.1.dmp', 'dumps\OutlookAI-Indexed\OUTLOOK.EXE.1.dmp.txt',
        'wer\OutlookAI-Indexed\a.Report.wer'
    )

    try {
        Write-Host ''
        Write-Host '== a run''s copies go, and nothing else =='
        $dir = New-TestRun '20261226-010101-aaaaaaaaaaaa' 'PASS'
        $dry = Remove-RunCopies -RunDir $dir -Repo $scratch -Execute $false -Git $fakeGit
        Assert-SelfTestEqual 'without -Execute the copies are counted' @(($RunCopyPaths.Count * 10), $RunCopyPaths.Count) @([int]$dry.Bytes, $dry.Files)
        Assert-SelfTestEqual 'and nothing is removed' $true (Test-HasRunCopies $dir)
        $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit
        Assert-SelfTestEqual 'every copy goes, and its bytes are counted' @(($RunCopyPaths.Count * 10), $RunCopyPaths.Count, 0) @([int]$t.Bytes, $t.Files, $t.Left.Count)
        Assert-SelfTestEqual 'no copy is left' $false (Test-HasRunCopies $dir)
        Assert-SelfTestEqual 'every log, result, screenshot and dump stays, a results folder with a copy''s name included' '' ((Get-Missing $dir) -join ', ')
        Assert-SelfTestEqual 'a second time there is nothing to do, and that is no failure' @(0, 0) @((Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit).Files, (Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit).Left.Count)

        Write-Host ''
        Write-Host '== links, long paths, read-only files and files in use =='
        $outside = Join-Path $scratch 'outside'
        New-TestFile (Join-Path $outside 'precious.txt')
        $dir = New-TestRun '20261226-010102-aaaaaaaaaaaa' 'PASS'
        [void](New-Item -ItemType Junction -Path (Join-Path $dir 'livetier\source\link') -Target $outside)
        [System.IO.Directory]::Delete((Join-Path $dir 'payload\staging'), $true)
        [void](New-Item -ItemType Junction -Path (Join-Path $dir 'payload\staging') -Target $outside)
        $deep = Join-Path $dir ('livetier\package-cache\' + ((1..12 | ForEach-Object { 'abcdefghijklmnopqrstuvwxyz' }) -join '\') + '\deep.nupkg')
        New-TestFile $deep
        $readOnly = Join-Path $dir 'addin\source\sub\file.bin'
        [System.IO.File]::SetAttributes($readOnly, [System.IO.FileAttributes]::ReadOnly)
        Assert-SelfTestEqual 'the long path is over 260 characters' $true ($deep.Length -gt 260)
        $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit
        Assert-SelfTestEqual 'all of them go' @($false, 0) @((Test-HasRunCopies $dir), $t.Left.Count)
        Assert-SelfTestEqual 'and what a junction points to is untouched' $true (Test-Path -LiteralPath (Join-Path $outside 'precious.txt'))
        $dir = New-TestRun '20261226-010103-aaaaaaaaaaaa' 'PASS'
        [System.IO.Directory]::Delete((Join-Path $dir 'addin'), $true)
        New-TestFile (Join-Path $outside 'AddIn.zip')
        [void](New-Item -ItemType Junction -Path (Join-Path $dir 'addin') -Target $outside)
        [void](Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit)
        Assert-SelfTestEqual 'nor is anything taken through a folder of the run that is itself a junction' $true (Test-Path -LiteralPath (Join-Path $outside 'AddIn.zip'))
        [System.IO.Directory]::Delete((Join-Path $dir 'addin'), $false)
        $dir = New-TestRun '20261226-010104-aaaaaaaaaaaa' 'PASS'
        $held = [System.IO.File]::Open((Join-Path $dir 'livetier\source\sub\file.bin'), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
        try { $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit } finally { $held.Dispose() }
        Assert-SelfTestEqual 'a file in use is left and named, once, and the rest goes' @(1, ($RunCopyPaths.Count - 1), $true) @($t.Left.Count, $t.Files, ([string]($t.Left -join '; ')).StartsWith((Join-Path $dir 'livetier\source\sub\file.bin') + ' - '))
        Write-Host "  what was left: '$($t.Left -join '; ')'; in $dir; the file is there: $(Test-Path -LiteralPath (Join-Path $dir 'livetier\source\sub\file.bin'))"

        Write-Host ''
        Write-Host '== which earlier runs are cleared =='
        $now = [DateTime]::UtcNow
        [System.IO.Directory]::Delete($root, $true)
        $passed = New-TestRun '20261226-020001-aaaaaaaaaaaa' 'PASS'
        $failedNow = New-TestRun '20261226-020002-aaaaaaaaaaaa' 'FAIL' -Lock
        $stopped = New-TestRun '20261226-020003-indexed-aaaaaaaaaaaa-2' '' -Lock
        $unknown = New-TestRun '20261226-020004-aaaaaaaaaaaa'
        $own = New-TestRun '20261226-020005-aaaaaaaaaaaa' 'FAIL' -Lock
        $going = New-TestRun '20261226-020006-aaaaaaaaaaaa' '' -Lock
        $noRun = New-TestRun 'notes' 'PASS'
        $running = $null
        try {
            [System.IO.File]::Delete((Join-Path $going $RunLockName))
            $running = Lock-RunFolder $going
            Assert-SelfTestEqual 'a folder says what its run is' @('passed', 'ended', 'ended', 'unknown', 'going') @($passed, $failedNow, $stopped, $unknown, $going | ForEach-Object { Get-RunFolderState $_ })
            $r = Clear-EarlierRunCopies -Repo $scratch -RunsRoot @($root, $root, (Join-Path $scratch 'none')) -Except $own -NowUtc $now -Git $fakeGit
            Assert-SelfTestEqual 'at once only the passed run''s left-overs go' @($passed, '2', '1', '1') @(($r.Runs -join ';'), $r.Kept, $r.Going, $r.Unknown)
            $r = Clear-EarlierRunCopies -Repo $scratch -RunsRoot @($root) -Except $own -NowUtc $now.AddMinutes($FailedRunKeepMinutes - 2) -Git $fakeGit
            Assert-SelfTestEqual 'two minutes before the keep time nothing more' @(0, 2) @($r.Runs.Count, $r.Kept)
            $r = Clear-EarlierRunCopies -Repo $scratch -RunsRoot @($root) -Except $own -NowUtc $now.AddMinutes($FailedRunKeepMinutes + 2) -Git $fakeGit
            Assert-SelfTestEqual 'after it the failed run''s and the stopped run''s' (@($failedNow, $stopped) -join ';') ((@($r.Runs) | Sort-Object) -join ';')
            Assert-SelfTestEqual 'never the calling run''s, one that goes, one that cannot be judged, or a folder that is no run' @($true, $true, $true, $true) @($own, $going, $unknown, $noRun | ForEach-Object { Test-HasRunCopies $_ })
        }
        finally { if ($null -ne $running) { $running.Dispose() } }
        Assert-SelfTestEqual 'a run whose process ended no longer goes' 'ended' (Get-RunFolderState $going)

        Write-Host ''
        Write-Host '== build trees =='
        function New-TestTree([string] $Name, [switch] $NoGitFile) {
            $dir = Join-Path $root $Name
            New-TestFile (Join-Path $dir 'tree\src\a.cs')
            if (-not $NoGitFile) { New-TestFile (Join-Path $dir 'tree\.git') }
            $script:gitCalls.Clear()
            $script:gitSays = @{}
            return $dir
        }
        $ok = [pscustomobject]@{ ExitCode = 0; Text = '' }
        $dir = New-TestTree '20261226-030001-aaaaaaaaaaaa'
        $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit
        Assert-SelfTestEqual 'a clean tree goes, its registration through git worktree remove' @($false, 0, $true, $false) @((Test-Path -LiteralPath (Join-Path $dir 'tree')), $t.Left.Count, [bool]($script:gitCalls -match 'worktree remove --force'), [bool]($script:gitCalls -match 'bundle'))
        $dir = New-TestTree '20261226-030002-aaaaaaaaaaaa'
        $script:gitSays = @{ 'status' = [pscustomobject]@{ ExitCode = 0; Text = " M src/a.cs`n?? src/b.cs" } }
        $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit
        Assert-SelfTestEqual 'one with a change no commit has is left, and reported' @($true, $true) @((Test-Path -LiteralPath (Join-Path $dir 'tree\src\a.cs')), $t.Left[0].EndsWith('it holds 2 change(s) no commit has'))
        $script:gitSays = @{ 'status' = [pscustomobject]@{ ExitCode = 0; Text = "D src/b.cs`nwarning: could not open directory 'obj/'" } }
        [void](Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit)
        Assert-SelfTestEqual 'one that only misses files goes, whatever git warns of' $false (Test-Path -LiteralPath (Join-Path $dir 'tree'))
        $dir = New-TestTree '20261226-030003-aaaaaaaaaaaa'
        $script:gitSays = @{ 'for-each-ref' = $ok }
        [void](Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit)
        Assert-SelfTestEqual 'a commit no branch holds is saved in the run''s folder first' @($true, $false) @([bool]($script:gitCalls -match ([regex]::Escape("bundle create $(Join-Path $dir 'commit.bundle') HEAD"))), (Test-Path -LiteralPath (Join-Path $dir 'tree')))
        $dir = New-TestTree '20261226-030004-aaaaaaaaaaaa'
        $script:gitSays = @{ 'for-each-ref' = $ok; 'bundle' = [pscustomobject]@{ ExitCode = 128; Text = 'disk full' } }
        $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit
        Assert-SelfTestEqual 'and when it cannot be saved, the tree stays' @($true, 1) @((Test-Path -LiteralPath (Join-Path $dir 'tree\src\a.cs')), $t.Left.Count)
        $dir = New-TestTree '20261226-030005-aaaaaaaaaaaa' -NoGitFile
        [void](Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit)
        Assert-SelfTestEqual 'the rest of a tree git let go of goes, and git is not asked about it' @($false, 0) @((Test-Path -LiteralPath (Join-Path $dir 'tree')), $script:gitCalls.Count)
        $dir = New-TestTree '20261226-030006-aaaaaaaaaaaa'
        $script:gitSays = @{ 'worktree remove' = [pscustomobject]@{ ExitCode = 255; Text = 'failed to delete' } }
        $t = Remove-RunCopies -RunDir $dir -Repo $scratch -Git $fakeGit
        Assert-SelfTestEqual 'a tree git refuses to remove goes anyway, and its registration is pruned' @($false, 0, $true) @((Test-Path -LiteralPath (Join-Path $dir 'tree')), $t.Left.Count, [bool]($script:gitCalls -match 'worktree prune'))

        Write-Host ''
        Write-Host '== the summary =='
        $ownTally = [pscustomobject]@{ Execute = $true; Bytes = [long](2.55 * 1GB); Files = 9; Left = @('a', 'b', 'c', 'd', 'e', 'f') }
        $earlier = [pscustomobject]@{ Bytes = [long]300MB; Runs = @('x', 'y'); Kept = 0; Going = 0; Unknown = 0; Left = @() }
        $lines = @(Format-RunCopyLines $ownTally $earlier)
        Assert-SelfTestTrue 'a passed run says in one line what was freed' ($lines[0] -match '^disk       2\.[56] GB freed: .*; and 300 MB of 2 earlier run\(s\)$')
        Assert-SelfTestEqual 'and names five of the paths left, and how many more' @(7, '           ... and 1 more left') @($lines.Count, $lines[6])
        $lines = @(Format-RunCopyLines $null $null)
        Assert-SelfTestTrue 'one that did not pass says its copies are kept, and until when' ($lines.Count -eq 1 -and $lines[0].Contains('are kept') -and $lines[0].Contains("$FailedRunKeepMinutes minutes"))
        $json = (New-RunCopyRecord $ownTally $earlier) | ConvertTo-Json -Depth 3 | ConvertFrom-Json
        Assert-SelfTestEqual 'summary.json says the same' @('False', '2', '314572800', '6') @($json.copiesKept, $json.earlierRuns, $json.earlierFreedBytes, @($json.left).Count)
    }
    finally {
        # The junctions first, as links, so that no recursive delete meets one; then the scratch folder.
        $rest = New-RunCopyTally
        Remove-RunPath -Path $scratch -Tally $rest
        foreach ($line in $rest.Left) { Write-Host "  scratch left: $line" }
    }

    Write-Host ''
    Write-Host '== both runners use it as it is meant =='
    foreach ($runner in 'Invoke-TestsOnBuildVm.ps1', 'Invoke-LiveTierOnGuest.ps1') {
        $text = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot $runner))
        $run = $text.Substring($text.LastIndexOf('if ($SelfTest) { exit (Invoke-SelfTest) }'))
        $claimed = $run.IndexOf('$runDir = $made.Path')
        $locked = $run.IndexOf('$runLock = Lock-RunFolder $runDir')
        $swept = $run.IndexOf('Clear-EarlierRunCopies -Repo $repo -RunsRoot (Get-RunRoots $repo $ResultsRoot) -Except $runDir')
        $removed = $run.IndexOf("if (`$passed) { `$ownCopies = Remove-RunCopies -RunDir `$runDir -Repo `$repo }")
        $written = $run.IndexOf("'summary.json')", [Math]::Max(0, $removed))
        Assert-SelfTestTrue "$runner locks its folder as soon as it has one, clears earlier runs' copies, and its own only when it passed, before its summary" ($claimed -gt 0 -and $claimed -lt $locked -and $locked -lt $swept -and $swept -lt $removed -and $removed -lt $written)
        Assert-SelfTestEqual "$runner removes its copies in that one place" 1 ([regex]::Matches($run, 'Remove-RunCopies ').Count)
        Assert-SelfTestTrue "$runner says it in its summary" ($run.Contains('Format-RunCopyLines $ownCopies $earlierCopies') -and $run.Contains('New-RunCopyRecord $ownCopies $earlierCopies'))
    }
    foreach ($page in 'AGENTS.md', 'Testbed\README.md') {
        $text = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot (Join-Path '..\..' $page)))
        Assert-SelfTestTrue "$page names this script and the keep time" ($text.Contains('Clear-RunCopies.ps1') -and $text.Contains("$FailedRunKeepMinutes minutes"))
    }
    return (Complete-SelfTest 'git worktree remove and git bundle themselves are not run here: the build VM has no git, and every real run covers them')
}

if ($SelfTest) { exit (Invoke-SelfTest) }

if ($KeepMinutes -lt 0) { $KeepMinutes = $FailedRunKeepMinutes }
if (-not $RepoPath) { $RepoPath = $PSScriptRoot }
$top = (@(Invoke-NativeCommand { & git -C $RepoPath rev-parse --show-toplevel 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0) { throw "'$RepoPath' is not inside a git repository: $top" }
$repo = [System.IO.Path]::GetFullPath($top)
$roots = @(Get-RunRoots $repo)
if ($RunsRoot) { $roots = @($RunsRoot | ForEach-Object { [System.IO.Path]::GetFullPath($_) }) }
$r = Clear-EarlierRunCopies -Repo $repo -RunsRoot $roots -KeepMinutes $KeepMinutes -Execute ([bool]$Execute)
foreach ($run in $r.Runs) { Write-Host "  $run" }
$verb = 'would be freed (-Execute frees it)'
if ($Execute) { $verb = 'freed' }
Write-Host "$(Format-DiskSize $r.Bytes) of $($r.Runs.Count) run(s) $verb, in $($roots -join ' and ')"
Write-Host "kept: $($r.Kept) that did not pass and ended under $KeepMinutes minutes ago, $($r.Going) that still go, $($r.Unknown) with neither a lock nor a summary"
foreach ($line in $r.Left) { Write-Host "  left: $line" }
exit 0
