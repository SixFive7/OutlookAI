# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    What a test run leaves on this host that its commit can make again, and how it is taken away.
    Dot-sourced by the two runners and by Clear-RunCopies.ps1, which holds its self-test, so that the
    three cannot disagree.

.DESCRIPTION
    WHY (2026-12-26). On 2026-12-25 C: had 15 GB free, and 110 GB of what filled it was what the runs of
    Invoke-TestsOnBuildVm.ps1 and Invoke-LiveTierOnGuest.ps1 had left in each checkout's
    .work\build-vm-runs and .work\guest-live-runs: archives of the commit, package feeds, published
    payloads, add-in builds, build trees and crash dumps. Taken away by hand that night. The PC does not
    do it: its 31 days without a touch are counted for a whole folder of .work, and both of these are
    written to by every run.

    A RUN THAT PASSED keeps what it found and loses its copies ($RunCopyPaths and $RunTreePaths), once its
    verdict stands: every log, result, TRX file, summary, screenshot and crash dump stays.

    A RUN THAT DID NOT PASS, OR WAS NEVER TESTED, keeps everything, because somebody will look at it. Every
    run, before it starts, takes away the copies of every earlier run that ended $FailedRunKeepMinutes minutes
    ago or more, in EVERY CHECKOUT OF THE REPOSITORY (decided 2026-12-28), and with them what a passed run
    could not delete.

    WHY AN HOUR AND NOT 31 DAYS. The PC keeps .work for 31 days without a touch, and that is far too long
    here: a live run's copies are 1.1 GB, and 190 live runs of 2026-10-03 to 2026-12-21 did not pass.
    Measured over the 352 runs of both kinds that did not pass in those weeks: half had another run of
    their checkout after them within 6 minutes, and 95 in 100 within 51 - by then whoever looked at the
    failure had gone on. What goes is made again from the commit in about two minutes.

    WHY EVERY CHECKOUT AND NOT THE RUN'S OWN. A checkout lives hours, so the last failures of each outlive
    its last run. Computed over those weeks at 1.1 GB a live run: clearing the run's own checkout after an
    hour would have peaked at 38 GB and left 36 GB for good; clearing every checkout, 23 GB and 1 GB - and
    48 and 18 GB at three hours. The checkouts are those git worktree list names.

    A RUN THAT STILL GOES is never touched. Every run holds its run.lock open, unshared, from the moment
    it has its folder until it ends; Windows closes it with the process, however that ends. So a lock that
    opens is a run that ended, also one that was stopped and wrote no summary - 54 such live runs held
    43 GB. WHOEVER CLEARS AN EARLIER RUN HOLDS ITS run.lock MEANWHILE, so that two runs that start together
    never clear the same one: the second passes over it. Until 2026-12-28 both did, and each reported some 250
    files the other was deleting as left, "access denied". A run without a lock is of a runner from before
    2026-12-26: its summary, written last, says it ended, and without one it counts as ended only when no
    PowerShell on this host is as old as its folder. Else it is left and counted.

    NOTHING OUTSIDE THE RUN'S FOLDER. Only the paths named here go, each under a run's own folder. A link
    or a junction is removed as a link, never followed. Paths are given to Windows in their \\?\ form, which
    has no 260-character limit: git refused 21 of the 39 build trees on 2026-12-26 for that limit. A file
    in use is left, reported in the summary, and changes no verdict.

    A BUILD TREE IS A REGISTERED GIT WORKTREE, and somebody may have worked in it. One that holds a change
    no commit has, a file git ignores outside the builds' own bin and obj, or a repository of its own, and
    one somebody locked, is left and reported. A commit that no branch, tag or remote branch holds is first
    saved in the run's folder, as commit.bundle or released-commit.bundle: a branch that was rebased since
    the run has no other trace of it. Then the files go, and git worktree remove takes its registration -
    its own and no other, so never git worktree prune, which drops that of any worktree it cannot find.

    ONE catch CLAUSE FOR BOTH "NOT FOUND" EXCEPTIONS. Two of them beside a general one sent a file in use to
    the wrong one under Windows PowerShell 5.1, once the function had run some 46 times, and it was left
    without a word (2026-12-28; Tools/Checks/check-powershell-51.ps1, check 5, refuses the shape).
#>

# A run's copies, relative to its folder: what the two runners, Publish-LiveTierPayload.ps1,
# Publish-GuestPayload.ps1 and Publish-AddInPayload.ps1 make from the commit. The logs beside them stay.
$RunCopyPaths = @(
    'Source.zip',
    'feed\Source.zip', 'feed\NuGet.zip', 'feed\added.zip', 'feed\source', 'feed\package-cache', 'feed\nuget-offline', 'feed\feed-check',
    'payload\McpServer.zip', 'payload\Tools.zip', 'payload\staging',
    'livetier\Source.zip', 'livetier\NuGet.zip', 'livetier\source', 'livetier\package-cache', 'livetier\nuget-offline', 'livetier\feed-check',
    'released\McpServer.zip', 'released\ReleasedServer.zip', 'released\staging',
    'addin\Source.zip', 'addin\AddIn.zip', 'addin\source', 'addin\stage', 'addin\installer'
)
# Its build trees, each a registered git worktree, and the bundle a commit of it is saved in.
$RunTreePaths = [ordered]@{ 'tree' = 'commit.bundle'; 'released-tree' = 'released-commit.bundle' }
# Where a checkout's runs are, and what a run's folder is called (New-RunId, New-RunDirectory).
$RunRoots = @('.work\build-vm-runs', '.work\guest-live-runs')
$RunFolderPattern = '^\d{8}-\d{6}-[A-Za-z0-9._-]+$'
$RunLockName = 'run.lock'
$FailedRunKeepMinutes = 60

# A path as Windows takes it without the 260-character limit.
function Get-LongPath([string] $Path) {
    if ($Path.StartsWith('\\')) { return $Path }
    return '\\?\' + [System.IO.Path]::GetFullPath($Path)
}

function Test-IsLink([string] $Path) {
    try { return [bool]([System.IO.File]::GetAttributes((Get-LongPath $Path)) -band [System.IO.FileAttributes]::ReparsePoint) }
    catch { return $false }
}

# What a removal did: the bytes and files gone - or, with -Execute off, that would go - and what is left, and why.
function New-RunCopyTally([bool] $Execute = $true) {
    return [pscustomobject]@{ Execute = $Execute; Bytes = [long]0; Files = 0; Left = (New-Object System.Collections.Generic.List[string]) }
}

# Removes one path, a folder with everything in it. A link goes as a link and is never followed. What cannot
# be removed is left and noted, and the rest goes on. A path that is gone already is no failure: two runs may
# start as one of them ends its clearing of the same old run.
function Remove-RunPath {
    param([string] $Path, [object] $Tally)
    $long = Get-LongPath $Path
    try { $attributes = [System.IO.File]::GetAttributes($long) }
    catch [System.IO.FileNotFoundException], [System.IO.DirectoryNotFoundException] { return }
    catch { $Tally.Left.Add("$Path - $($_.Exception.Message)"); return }
    $isFolder = [bool]($attributes -band [System.IO.FileAttributes]::Directory)
    $isLink = [bool]($attributes -band [System.IO.FileAttributes]::ReparsePoint)
    try {
        if ($isFolder -and -not $isLink) {
            $before = $Tally.Left.Count
            foreach ($entry in (New-Object System.IO.DirectoryInfo $long).GetFileSystemInfos()) { Remove-RunPath -Path ($long + '\' + $entry.Name) -Tally $Tally }
            # A folder that something was left in stays, and what was left is the news.
            if ($Tally.Execute -and $Tally.Left.Count -eq $before) { [System.IO.Directory]::Delete($long, $false) }
            return
        }
        $size = [long]0
        if (-not $isFolder -and -not $isLink) { $size = (New-Object System.IO.FileInfo $long).Length }
        if ($Tally.Execute) {
            if ($attributes -band [System.IO.FileAttributes]::ReadOnly) { [System.IO.File]::SetAttributes($long, ($attributes -band (-bnot [System.IO.FileAttributes]::ReadOnly))) }
            if ($isFolder) { [System.IO.Directory]::Delete($long, $false) } else { [System.IO.File]::Delete($long) }
        }
        $Tally.Bytes += $size
        $Tally.Files++
    }
    catch [System.IO.FileNotFoundException], [System.IO.DirectoryNotFoundException] { return }
    catch { $Tally.Left.Add("$($long.Substring(4)) - $($_.Exception.Message)") }
}

# git, for the build trees: its exit code and its output. The self-test hands Remove-RunTree another, since
# the build VM has no git.
$RunCopyGit = {
    param([string[]] $GitArguments)
    $text = (@(Invoke-NativeCommand { & git -c core.longpaths=true @GitArguments 2>&1 }) | Out-String).Trim()
    return [pscustomobject]@{ ExitCode = $LASTEXITCODE; Text = $text }
}

# Removes a run's build tree. One git still knows goes only when it holds no work: see the banner.
function Remove-RunTree {
    param([string] $Repo, [string] $Tree, [string] $Bundle, [object] $Tally, [scriptblock] $Git = $RunCopyGit)
    if (-not [System.IO.Directory]::Exists((Get-LongPath $Tree))) { return }
    if (Test-IsLink $Tree) { $Tally.Left.Add("$Tree - it is a link, not this run's tree"); return }
    $marker = Join-Path $Tree '.git'
    if ([System.IO.Directory]::Exists((Get-LongPath $marker))) { $Tally.Left.Add("$Tree - it holds a repository of its own"); return }
    $unregister = @('-C', $Repo, 'worktree', 'remove', '--force', '--force', $Tree)
    # No .git file: what an earlier removal left behind. git, asked here, would answer for the checkout around it.
    if (-not [System.IO.File]::Exists((Get-LongPath $marker))) {
        Remove-RunPath -Path $Tree -Tally $Tally
        if ($Tally.Execute -and -not [System.IO.Directory]::Exists((Get-LongPath $Tree))) { [void](& $Git $unregister) }
        return
    }
    $gitFolder = [System.IO.File]::ReadAllText((Get-LongPath $marker)).Trim() -replace '^gitdir:\s*', ''
    $lock = Join-Path $gitFolder 'locked'
    # 'initializing' is git's own, from a git worktree add that was stopped before it ended.
    if ([System.IO.File]::Exists($lock) -and [System.IO.File]::ReadAllText($lock).Trim() -ne 'initializing') { $Tally.Left.Add("$Tree - somebody locked it (git worktree lock)"); return }
    $status = & $Git @('--no-optional-locks', '-C', $Tree, 'status', '--porcelain', '--ignored=matching')
    if ($status.ExitCode -ne 0) { $Tally.Left.Add("$Tree - git cannot say whether it holds work: $($status.Text)"); return }
    # Only the lines that name a change, not git's warnings beside them; a file that is only missing is no
    # work - a removal that was stopped half-way leaves those - and nor is what a build made.
    $work = @(([string]$status.Text) -split "`r?`n" | Where-Object { $_ -cmatch '^([ MTADRCU?]{1,2}|!!) \S' -and $_ -cnotmatch '^\s?D\s' -and $_ -notmatch '^!! (.*[/"])?(bin|obj)/' })
    if ($work.Count -gt 0) { $Tally.Left.Add("$Tree - it holds $($work.Count) thing(s) no commit has and no build made: $(@($work | Select-Object -First 3) -join ', ')"); return }
    $holder = & $Git @('-C', $Tree, 'for-each-ref', '--contains', 'HEAD', '--count=1', '--format=%(refname)', 'refs/heads', 'refs/tags', 'refs/remotes')
    if ($holder.ExitCode -ne 0) { $Tally.Left.Add("$Tree - git cannot say whether a branch holds its commit: $($holder.Text)"); return }
    if (-not $Tally.Execute) { Remove-RunPath -Path $Tree -Tally $Tally; return }
    if (-not $holder.Text) {
        $saved = & $Git @('-C', $Tree, 'bundle', 'create', $Bundle, 'HEAD', '--not', '--branches', '--tags', '--remotes')
        if ($saved.ExitCode -ne 0) { $Tally.Left.Add("$Tree - no branch holds its commit, and git could not save it: $($saved.Text)"); return }
    }
    # The files here, whatever their path length and never through a link; then git, for the registration.
    foreach ($entry in (New-Object System.IO.DirectoryInfo (Get-LongPath $Tree)).GetFileSystemInfos()) {
        if ($entry.Name -ne '.git') { Remove-RunPath -Path (Join-Path $Tree $entry.Name) -Tally $Tally }
    }
    [void](& $Git $unregister)
    # What git left - a file in use keeps its folder - is no tree any more: without .git the next run takes the rest.
    if ([System.IO.Directory]::Exists((Get-LongPath $Tree))) {
        Remove-RunPath -Path $marker -Tally $Tally
        if ([System.IO.Directory]::GetFileSystemEntries((Get-LongPath $Tree)).Length -eq 0) {
            Remove-RunPath -Path $Tree -Tally $Tally
            # The folder is gone, so git lets go of it now.
            [void](& $Git $unregister)
        }
    }
}

# Whether a run's folder still holds any copy.
function Test-HasRunCopies([string] $RunDir) {
    foreach ($relative in @($RunCopyPaths) + @($RunTreePaths.Keys)) {
        $path = Get-LongPath (Join-Path $RunDir $relative)
        if ([System.IO.File]::Exists($path) -or [System.IO.Directory]::Exists($path)) { return $true }
    }
    return $false
}

# Removes a run's copies and nothing else of it. Never throws: what went wrong is in the tally's Left.
function Remove-RunCopies {
    param([string] $RunDir, [string] $Repo, [bool] $Execute = $true, [scriptblock] $Git = $RunCopyGit)
    $tally = New-RunCopyTally $Execute
    try {
        if (Test-IsLink $RunDir) { throw 'it is a link, not a run''s folder' }
        foreach ($relative in $RunCopyPaths) {
            $parent = Split-Path -Parent $relative
            if ($parent -and (Test-IsLink (Join-Path $RunDir $parent))) { continue }
            Remove-RunPath -Path (Join-Path $RunDir $relative) -Tally $tally
        }
        foreach ($name in $RunTreePaths.Keys) {
            Remove-RunTree -Repo $Repo -Tree (Join-Path $RunDir $name) -Bundle (Join-Path $RunDir $RunTreePaths[$name]) -Tally $tally -Git $Git
        }
    }
    catch { $tally.Left.Add("$RunDir - $($_.Exception.Message)") }
    return $tally
}

# Marks a run as going: run.lock, held open and unshared until the caller disposes it or its process ends.
function Lock-RunFolder([string] $RunDir) {
    return [System.IO.File]::Open((Join-Path $RunDir $RunLockName), [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
}

# For a run without a lock: whether the PowerShell that ran it has ended, because none on this host is as old
# as the run's folder. One whose start cannot be read counts as older.
function Test-RunnerGone([string] $RunDir) {
    $made = [System.IO.Directory]::GetCreationTimeUtc($RunDir)
    foreach ($process in @(Get-Process -Name powershell, pwsh -ErrorAction SilentlyContinue)) {
        try { if ($process.StartTime.ToUniversalTime() -le $made) { return $false } } catch { return $false }
    }
    return $true
}

# What a run's folder says of it: 'going', 'ended' - a run that was stopped included - or 'unknown'.
function Get-RunFolderState([string] $RunDir) {
    $lock = Join-Path $RunDir $RunLockName
    if ([System.IO.File]::Exists($lock)) {
        try { [System.IO.File]::Open($lock, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None).Dispose() }
        catch { return 'going' }
        return 'ended'
    }
    $verdict = ''
    try { $verdict = [string](([System.IO.File]::ReadAllText((Join-Path $RunDir 'summary.json')) | ConvertFrom-Json).verdict) } catch { $verdict = '' }
    if ($verdict -or (Test-RunnerGone $RunDir)) { return 'ended' }
    return 'unknown'
}

# When a run last wrote to its folder: the newest write of the files directly in it, its log and summary among them.
function Get-RunLastWriteUtc([string] $RunDir) {
    $newest = [System.IO.Directory]::GetLastWriteTimeUtc($RunDir)
    foreach ($file in [System.IO.Directory]::GetFiles($RunDir)) {
        $when = [System.IO.File]::GetLastWriteTimeUtc($file)
        if ($when -gt $newest) { $newest = $when }
    }
    return $newest
}

# Clears the copies of the earlier runs under -RunsRoot, passed or not, once each ended -KeepMinutes ago or
# more. -Except is the calling run's own folder. Going counts what somebody holds: a run that goes, or one whose
# copies another run is clearing. Never throws.
function Clear-EarlierRunCopies {
    param([string] $Repo, [string[]] $RunsRoot, [string] $Except = '', [int] $KeepMinutes = $FailedRunKeepMinutes, [bool] $Execute = $true, [DateTime] $NowUtc = [DateTime]::UtcNow, [scriptblock] $Git = $RunCopyGit)
    $result = [pscustomobject]@{ Bytes = [long]0; Runs = (New-Object System.Collections.Generic.List[string]); Kept = 0; Going = 0; Unknown = 0; Left = (New-Object System.Collections.Generic.List[string]) }
    foreach ($root in @($RunsRoot | Select-Object -Unique)) {
        try {
            if (-not (Test-Path -LiteralPath $root)) { continue }
            foreach ($folder in (New-Object System.IO.DirectoryInfo $root).GetDirectories()) {
                if ($folder.Name -notmatch $RunFolderPattern -or $folder.FullName -eq $Except) { continue }
                if (($folder.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -or -not (Test-HasRunCopies $folder.FullName)) { continue }
                $state = Get-RunFolderState $folder.FullName
                if ($state -eq 'going') { $result.Going++; continue }
                if ($state -eq 'unknown') { $result.Unknown++; continue }
                if (($NowUtc - (Get-RunLastWriteUtc $folder.FullName)).TotalMinutes -lt $KeepMinutes) { $result.Kept++; continue }
                $claim = $null
                if ($Execute) {
                    try { $claim = Lock-RunFolder $folder.FullName }
                    catch [System.IO.IOException] { $result.Going++; continue }
                    catch { $result.Left.Add("$($folder.FullName) - $($_.Exception.Message)"); continue }
                }
                try { $tally = Remove-RunCopies -RunDir $folder.FullName -Repo $Repo -Execute $Execute -Git $Git }
                finally { if ($null -ne $claim) { $claim.Dispose() } }
                $result.Bytes += $tally.Bytes
                if ($tally.Files -gt 0) { $result.Runs.Add($folder.FullName) }
                foreach ($line in $tally.Left) { $result.Left.Add($line) }
            }
        }
        catch { $result.Left.Add("$root - $($_.Exception.Message)") }
    }
    return $result
}

# The folders earlier runs are looked for in: both runners', in every checkout of the repository - or only in
# -Repo, with -OnlyRepo - and the caller's own -ResultsRoot. One that is reached through a link is not.
function Get-RunRoots {
    param([string] $Repo, [string] $ResultsRoot = '', [switch] $OnlyRepo, [scriptblock] $Git = $RunCopyGit)
    $checkouts = @([System.IO.Path]::GetFullPath($Repo))
    if (-not $OnlyRepo) {
        $list = & $Git @('-C', $Repo, 'worktree', 'list', '--porcelain')
        if ($list.ExitCode -eq 0) { $checkouts += @(([string]$list.Text) -split "`r?`n" | Where-Object { $_ -cmatch '^worktree \S' } | ForEach-Object { [System.IO.Path]::GetFullPath($_.Substring(9)) }) }
    }
    $roots = @()
    foreach ($checkout in @($checkouts | Sort-Object -Unique)) {
        if (Test-IsLink (Join-Path $checkout '.work')) { continue }
        $roots += @($RunRoots | ForEach-Object { Join-Path $checkout $_ } | Where-Object { [System.IO.Directory]::Exists($_) -and -not (Test-IsLink $_) })
    }
    if ($ResultsRoot) { $roots += [System.IO.Path]::GetFullPath($ResultsRoot) }
    return @($roots | Sort-Object -Unique)
}

function Format-DiskSize([long] $Bytes) {
    if ($Bytes -ge 1GB) { return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, '{0:0.0} GB', $Bytes / 1GB) }
    return "$([long][Math]::Round($Bytes / 1MB)) MB"
}

# The summary's line on the disk - what this run freed, or that it kept its copies and until when - and, after
# it, a line for each path that was left. -Own is $null for a run that did not pass.
function Format-RunCopyLines {
    param([object] $Own, [object] $Earlier)
    $earlierText = ''
    if ($null -ne $Earlier -and $Earlier.Runs.Count -gt 0) { $earlierText = "$(Format-DiskSize $Earlier.Bytes) of $($Earlier.Runs.Count) earlier run(s)" }
    if ($null -ne $Own) {
        $text = "disk       $(Format-DiskSize $Own.Bytes) freed: this run's copies of what its commit makes again"
        if ($earlierText) { $text += "; and $earlierText" }
    }
    else {
        $text = "disk       this run's copies are kept, because it did not pass: the next run in any checkout of this repository clears them once this one ended $FailedRunKeepMinutes minutes ago"
        if ($earlierText) { $text += "; freed $earlierText" }
    }
    $text
    $left = @()
    if ($null -ne $Own) { $left += @($Own.Left) }
    if ($null -ne $Earlier) { $left += @($Earlier.Left) }
    foreach ($line in @($left | Select-Object -First 5)) { "           left: $line" }
    if ($left.Count -gt 5) { "           ... and $($left.Count - 5) more left" }
}

# The same for summary.json.
function New-RunCopyRecord {
    param([object] $Own, [object] $Earlier)
    $left = @()
    if ($null -ne $Own) { $left += @($Own.Left) }
    if ($null -ne $Earlier) { $left += @($Earlier.Left) }
    return [ordered]@{
        copiesKept        = ($null -eq $Own)
        freedBytes        = $(if ($null -ne $Own) { $Own.Bytes } else { [long]0 })
        earlierRuns       = $(if ($null -ne $Earlier) { $Earlier.Runs.Count } else { 0 })
        earlierFreedBytes = $(if ($null -ne $Earlier) { $Earlier.Bytes } else { [long]0 })
        left              = $left
    }
}
