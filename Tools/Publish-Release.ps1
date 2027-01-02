# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Builds, tests, signs and publishes an OutlookAI release from this PC.

.DESCRIPTION
    Without -Execute it is a dry run, and a dry run is the whole release except publishing: steps 1
    to 11 run for real, and it ends by printing the push and the `gh release create` it would have
    run. Every step before step 12 only reads, builds under .work\, or writes git objects that no
    branch or tag points at, so a failure in any of them stops the run with nothing published.

       1. Preconditions. Not elevated: an elevated process can carry another account's HKCU, and the
          build runs beside this user's Outlook. A clean working tree, because the guards read the
          tree and the build takes the commit. gh logged in. With -Execute, HEAD must be
          origin/master's tip, because the stamp commit goes onto master as a fast-forward.
       2. Version. The base is the latest GitHub release's tag plus -VersionBump: a major bump
          resets minor and patch, a minor bump resets patch. The fourth part is HEAD's commit count
          plus one, for the stamp commit this run makes. The tag must not exist yet.
       3. Release notes: the "## Unreleased" section of CHANGELOG.md, held to the changelog's rules
          (AGENTS.md, Changelog). Refused are: no entries; an entry that is not '- <icon>
          **One-sentence headline.** the detail'; an icon outside the legend; a headline over 100
          characters or of two sentences; a detail that opens by repeating its headline; groups that
          are not Keep a Changelog's in its order; a legend that is not the palette; a character
          nobody types in what the release page shows; a released section that differs from what the
          latest release's tag carries; and, with -Execute, a section without a preamble. Then the
          stamped changelog is worked out, which step 11 commits as it is, and the GitHub release
          body is made from it: the preamble, each entry's icon and headline with a "read more" link
          to that entry's own lines in the tagged CHANGELOG.md, the legend, and a link to the whole
          section. A body over GitHub's 125,000 characters drops the links; one that is still over
          it refuses with -Execute.
       4. The signing certificate: the thumbprint OutlookAI.csproj pins, from Cert:\CurrentUser\My,
          with its private key. Expired refuses; under 30 days left warns.
       5. Guards: every Tools/Checks/check-*.ps1 under PowerShell 7 and again under Windows
          PowerShell 5.1, each in its own process; then check-pinned-constants.ps1
          -ExpectedSigningThumbprint with the certificate that will sign.
       6. The build's stand-ins. Testbed/host/Publish-AddInPayload.ps1 and
          Tools/Switch-AddInBuild.ps1 replace the Visual Studio build tasks that would register the
          add-in in this user's Outlook. Each compares its stand-ins with Visual Studio's own
          targets file (-CompareInstalledTargets, which only reads). The build VM has no Visual
          Studio, so this is the only place where an update of Visual Studio that made them wrong is
          seen.
       7. Security: Tools/Test-VulnerablePackages.ps1. No NuGet package of the MCP server's
          projects, direct or not, with a known vulnerability, and no security release of .NET after
          the runtime that setup installs. Anything but exit 0 refuses. It needs the internet.
       8. Build: Testbed/host/Publish-AddInPayload.ps1 -ReleaseSigningThumbprint, from a `git
          archive` of HEAD. It proves that the build registered nothing on this PC, signs the
          manifests with the release key, puts the MCP server, RegisterAI and the VSTO runtime in
          the installer, and refuses a program file of another maker that THIRD-PARTY-NOTICES.txt
          does not name.
       9. Signature and size. signtool with the pinned certificate, by thumbprint, and an RFC 3161
          timestamp from the first server that answers. The signature is read back by the updater's
          own check, compiled from its source: WinVerifyTrust, accepting the untrusted root of the
          self-signed key, and the signer's thumbprint. The signed file may be no larger than the
          50 MB that the updater of version 3.1.0.325 takes.
      10. Tests: Testbed/host/Invoke-TestsOnBuildVm.ps1 <HEAD>, the whole non-live suite and every
          script's self-test, on the build VM. Anything but exit 0 refuses, and so does a run in which
          no test of the suite, none of the second time zone or no self-test ran. It is this late
          because it is slow, and the cheap failures come first. Then it says, here and at the end, what
          it refuses nothing for: how many tests ran beside the last passed run of an earlier commit,
          and how the newest whole live run on each kind of guest and the newest whole rehearsal
          (Testbed/host/Invoke-LiveTierOnGuest.ps1 and Invoke-ReleaseRehearsal.ps1) ended, and how far
          their commit is from this one. It reads those from the runs' own records, in every checkout
          of this repository on this PC.
      11. Stamp commit: HEAD's tree with only CHANGELOG.md changed - "## Unreleased", a blank line,
          "## v<version> - <date>" - made with git plumbing, so neither the working tree nor a branch
          moves. Its difference must be those two lines and nothing else, and the committed
          CHANGELOG.md is read back, because the body's line ranges are true of that text only.
      12. Publish, only with -Execute. origin/master must still be HEAD. The stamp commit is pushed to
          master, never forced: if master moved, the push is refused and nothing is released. Then
          `gh release create v<version>` with the signed installer, at that commit, with the body of
          step 3; the release is read back; and a local master that is checked out is fast-forwarded
          to the stamp commit.

    Everything lands in <WorkRoot>\v<version>\, and release.json there is the record of the run: what
    step 10 says of the tests is testCounts, liveTests and rehearsal in it.

    It needs both PowerShell 7 and Windows PowerShell 5.1, and runs under either. It also needs Visual
    Studio with the Office workload, Inno Setup 6, the Windows SDK's signtool, the .NET 11 SDK, gh
    logged in, and the staged media (Testbed/MEDIA.md).

    This file is UTF-8 with a byte order mark, because it holds the changelog's twelve icons: without
    the mark Windows PowerShell 5.1 reads it in the ANSI code page.

.PARAMETER VersionBump
    major.minor.patch: 0.0.1 for a patch, 0.1.0 for a minor, 1.0.0 for a major release. Required,
    except with -SelfTest and -CheckChangelog. 0.0.0 is refused.

.PARAMETER Execute
    Publish. Without it the run is a dry run (above).

.PARAMETER VstoRuntimePath
    The staged VSTO runtime redistributable. Default: .work\media\vstor_redist.exe, then
    Redist\vstor_redist.exe, where it was staged until 2026-12-31 (Testbed/MEDIA.md).

.PARAMETER RegisterAiPath
    The staged RegisterAI.exe. Default: .work\media\RegisterAI.exe, the place Testbed/MEDIA.md names.
    Publish-AddInPayload.ps1 holds it to its pinned SHA-256 and length.

.PARAMETER WorkRoot
    Where releases are built: <WorkRoot>\v<version>. A folder of that name from an earlier run goes
    aside first, as v<version>-before-<time>, because it is the record of what that run did. Default
    .work\release, which git ignores.

.PARAMETER RepoRoot
    Repository root. Defaults to the folder above this script's.

.PARAMETER TestTimeoutMinutes
    How long the build VM's run may take, waiting for a free VM included. Default 200.

.PARAMETER SelfTest
    Runs the pure decisions on made-up inputs and exits. No git, no gh, no network, no certificate,
    no Visual Studio: it runs on the build VM like every other self-test. It also checks that the
    scripts a release starts exist and take the parameters it passes, and holds the repository's own
    CHANGELOG.md to the changelog's rules, so that a malformed entry fails the build VM's run.

.PARAMETER CheckChangelog
    Checks CHANGELOG.md against the changelog's rules, as step 3 does, and writes the release body the
    next release would get to .work\release\changelog-check\. It reads the file and asks git for the
    newest release tag; it builds, tests and publishes nothing. Run it after writing an entry. Exit 0
    clean, 1 a rule is broken.

.EXAMPLE
    pwsh -File Tools/Publish-Release.ps1 -VersionBump 0.0.1             # dry run
    pwsh -File Tools/Publish-Release.ps1 -VersionBump 0.0.1 -Execute    # publishes
    pwsh -File Tools/Publish-Release.ps1 -CheckChangelog                # the changelog alone
    pwsh -File Tools/Publish-Release.ps1 -SelfTest
#>
[CmdletBinding()]
param(
    [string] $VersionBump,
    [switch] $Execute,
    [string] $VstoRuntimePath,
    [string] $RegisterAiPath,
    [string] $WorkRoot,
    [string] $RepoRoot,
    [int]    $TestTimeoutMinutes = 200,
    [switch] $SelfTest,
    [switch] $CheckChangelog
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}
# The running edition's own Security and Utility modules, by path: OwnEditionModules.ps1 says why.
. (Join-Path $PSScriptRoot '..\Testbed\host\OwnEditionModules.ps1')

# Defaults that need $PSScriptRoot are set here: Windows PowerShell 5.1 leaves it empty while param()
# defaults are evaluated under -File.
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent $PSScriptRoot }
if (-not $WorkRoot) { $WorkRoot = Join-Path $RepoRoot '.work\release' }

# ---------------------------------------------------------------------------------------------
# What this script names.
# ---------------------------------------------------------------------------------------------
$Remote = 'origin'
$ReleaseBranch = 'master'

# The largest installer that version 3.1.0.325 accepts. A larger one would end automatic updates on every
# PC that still has that version, without a word. The updater of later versions takes more
# (UpdateCheck.MaxDownloadBytes), and check-pinned-constants.ps1 holds that this is never over it.
$InstallerCapMB = 50

# RFC 3161 timestamp servers, tried in order, so one server's outage does not fail a release.
$TimestampServers = @('http://timestamp.digicert.com', 'http://timestamp.sectigo.com')
$CertificateWarnDays = 30

# GitHub refuses a release body longer than this. `gh release create` runs after the stamp commit is
# pushed, so a body over it would leave master naming a version that was never released. Step 3 measures
# the body up front.
$ReleaseBodyLimit = 125000

# The changelog's rules. AGENTS.md (Changelog) states them for whoever writes an entry.
#
# The icons an entry may open with, in the order of the legend at the top of CHANGELOG.md; step 3 holds
# the two identical. The icons are written as themselves, and the self-test holds each one to its code
# points, so that an editor that drops a variation selector is caught. Do not build them from numbers
# while the script runs: scripts that hide text do that, and the build VM's antivirus refused to load this
# one in a version that did (ScriptContainedMaliciousContent).
$ChangelogPalette = @(
    [pscustomobject]@{ Icon = '✨'; Means = 'new capability' },
    [pscustomobject]@{ Icon = '🐛'; Means = 'fix' },
    [pscustomobject]@{ Icon = '🔧'; Means = 'behaviour or configuration change' },
    [pscustomobject]@{ Icon = '🔒'; Means = 'security or permissions' },
    [pscustomobject]@{ Icon = '🗑️'; Means = 'removal or deprecation' },
    [pscustomobject]@{ Icon = '💥'; Means = 'breaking, or the reader must act' },
    [pscustomobject]@{ Icon = '📝'; Means = 'documentation' },
    [pscustomobject]@{ Icon = '✅'; Means = 'tests and the gate' },
    [pscustomobject]@{ Icon = '📦'; Means = 'packaging, installer, release pipeline' },
    [pscustomobject]@{ Icon = '⚡'; Means = 'performance' },
    [pscustomobject]@{ Icon = '♻️'; Means = 'refactor with no behaviour change' },
    [pscustomobject]@{ Icon = '⬆️'; Means = 'dependency move' }
)
# Keep a Changelog's groups, in the order that format fixes them; each at most once in a section.
$ChangelogGroups = @('Added', 'Changed', 'Deprecated', 'Removed', 'Fixed', 'Security')
# The longest a headline may be, its full stop included: about the width of the bold line a reader scans
# on a release page. Chosen, not measured.
$HeadlineBudget = 100
# How many of its headline's opening words an entry's detail may repeat. An entry about a named thing
# opens with that name; five words in a row is the headline said twice.
$RestatementBudget = 4
# Characters that a person typing into a text box does not produce, refused in everything the release page
# shows: the preamble, every headline, the legend and the body's own words. A backticked code span is
# exempt, because it quotes something that exists. They are written as [char] numbers, because
# PowerShell's parser reads a curly quote as a quote and a dash as a hyphen.
$UntypedCharacters = @(
    [pscustomobject]@{ Character = [char]0x2014; Says = 'an em dash (U+2014); write a hyphen, a comma or two sentences' },
    [pscustomobject]@{ Character = [char]0x2013; Says = 'an en dash (U+2013); write a hyphen or the word "to"' },
    [pscustomobject]@{ Character = [char]0x2018; Says = 'a curly opening quote (U+2018); write a straight apostrophe' },
    [pscustomobject]@{ Character = [char]0x2019; Says = 'a curly closing quote (U+2019); write a straight apostrophe' },
    [pscustomobject]@{ Character = [char]0x201C; Says = 'a curly opening double quote (U+201C); write a straight double quote' },
    [pscustomobject]@{ Character = [char]0x201D; Says = 'a curly closing double quote (U+201D); write a straight double quote' },
    [pscustomobject]@{ Character = [char]0x2026; Says = 'an ellipsis character (U+2026); write three full stops' },
    [pscustomobject]@{ Character = [char]0x00A0; Says = 'a non-breaking space (U+00A0); write an ordinary space' }
)
# Where -CheckChangelog writes the body it would publish.
$ChangelogCheckDirectory = 'changelog-check'

# The check every installed copy's updater makes of an installer before it runs it: WinVerifyTrust
# answers 0 or CERT_E_UNTRUSTEDROOT, and the signer is the pinned one. The certificate is self-signed
# (CN=OutlookAI), so a good signature ends in an untrusted root. Step 9 compiles the updater's own source
# with Add-Type, so it asks exactly what every installed copy will ask.
$InstallerSignatureSource = 'McpServer\OutlookAI.Core.AddIn\InstallerSignature.cs'
$InstallerSignatureType = 'OutlookAI.Core.AddIn.InstallerSignature'

# The guards, and the two scripts that compare their stand-ins with Visual Studio's targets.
$GuardDirectory = 'Tools\Checks'
$GuardPattern = 'check-*.ps1'
$ExpectedGuardCount = 6
$PinnedConstantsGuard = 'check-pinned-constants.ps1'
$StandInComparisons = @('Testbed\host\Publish-AddInPayload.ps1', 'Tools\Switch-AddInBuild.ps1')
$CompareSwitch = 'CompareInstalledTargets'
$BuildScript = 'Testbed\host\Publish-AddInPayload.ps1'
$TestRunner = 'Testbed\host\Invoke-TestsOnBuildVm.ps1'

# What a live run proves nothing about, as paths for git: a change in these leaves its verdict as good as it was.
$NotProvenLive = @('Testbed', 'Tools', 'Docs', '*.md', 'McpServer/OutlookAI.McpServer.Tests/T1', 'McpServer/OutlookAI.McpServer.Tests/T3', 'McpServer/OutlookAI.RemediationTools', 'McpServer/OutlookAI.AuditLogStress')

# Step 7. It takes -OutDir, so its record lands with the release's.
$VulnerablePackagesScript = 'Tools\Test-VulnerablePackages.ps1'

# Every program call goes through Invoke-NativeCommand (ScriptHelpers.ps1), so that Windows PowerShell
# 5.1 cannot end the script on a program's first stderr line.
. (Join-Path $PSScriptRoot '..\Testbed\guest\ScriptHelpers.ps1')
# Get-RunRoots: where the runs of every checkout are.
. (Join-Path $PSScriptRoot '..\Testbed\host\RunCopies.ps1')

# =============================================================================================
# Pure decisions: what -SelfTest checks.
# =============================================================================================

# What is wrong with a version bump, or $null when it is acceptable.
function Test-VersionBumpText {
    param([string] $Bump)
    if (-not $Bump) { return '-VersionBump is required: major.minor.patch, e.g. 0.0.1 for a patch, 0.1.0 for a minor, 1.0.0 for a major release.' }
    if ($Bump -notmatch '^\d+\.\d+\.\d+$') { return "Invalid -VersionBump '$Bump'. It must be major.minor.patch (e.g. 1.0.0, 0.1.0, 0.0.1)." }
    if ($Bump -eq '0.0.0') { return 'A -VersionBump of 0.0.0 is not valid: every release must bump at least the patch version (e.g. 0.0.1).' }
    return $null
}

# The base version a release tag carries: v3.1.0.325 -> 3.1.0. A tag that is not one, or no release at
# all, is 0.0.0.
function Get-BaseVersionFromTag {
    param([string] $Tag)
    if ($Tag -match '^v?(\d+\.\d+\.\d+)') { return $Matches[1] }
    return '0.0.0'
}

# A major bump resets minor and patch, a minor bump resets patch, a patch bump adds.
function Get-NextBaseVersion {
    param([string] $Current, [string] $Bump)
    $cv = $Current -split '\.'
    $b = $Bump -split '\.'
    $bumpMajor = [int]$b[0]
    $bumpMinor = [int]$b[1]
    $bumpPatch = [int]$b[2]
    $newMajor = [int]$cv[0] + $bumpMajor
    if ($bumpMajor -gt 0) { $newMinor = $bumpMinor } else { $newMinor = [int]$cv[1] + $bumpMinor }
    if ($bumpMajor -gt 0 -or $bumpMinor -gt 0) { $newPatch = $bumpPatch } else { $newPatch = [int]$cv[2] + $bumpPatch }
    return "$newMajor.$newMinor.$newPatch"
}

# The full version: the base plus HEAD's commit count plus one, for the stamp commit this run makes. An
# assembly version holds no part over 65535, and the build would cut one off.
function Get-FullVersion {
    param([string] $Base, [int] $CommitCount)
    $full = "$Base.$($CommitCount + 1)"
    foreach ($part in ($full -split '\.')) {
        if ([long]$part -gt 65535) { throw "Version $full has a part over 65535, which no assembly version can hold." }
    }
    return $full
}


# A body GitHub would refuse. New-ReleaseBody has already dropped the per-entry links, so here the
# headlines alone do not fit. Publishing refuses it; a dry run notes it and goes on.
function Get-NotesLengthVerdict {
    param([string] $Notes, [int] $Limit, [bool] $Publishing)
    if ($Notes.Length -le $Limit) { return [pscustomobject]@{ Problem = $null; Note = $null } }
    $text = "the release body is $($Notes.Length) characters with every per-entry link dropped, and GitHub refuses a release body over $Limit ('body is too long'). gh release create would fail after the stamp commit had been pushed. Release before the section grows this large, or shorten its headlines."
    if ($Publishing) { return [pscustomobject]@{ Problem = $text; Note = $null } }
    return [pscustomobject]@{ Problem = $null; Note = $text + ' -Execute would refuse; the dry run goes on.' }
}

# A release page opens with the section's preamble: the prose above its first group, for somebody who has
# never seen OutlookAI. Publishing refuses a section without one; a dry run notes it and goes on.
function Get-PreambleVerdict {
    param([string] $Preamble, [bool] $Publishing)
    if ($Preamble -and $Preamble.Trim()) { return [pscustomobject]@{ Problem = $null; Note = $null } }
    $text = "the Unreleased section has no preamble, so the release page would open with its first entry. Write a few short paragraphs above its first group - what OutlookAI is and what this release changes, for somebody who has never seen it (AGENTS.md, Changelog)."
    if ($Publishing) { return [pscustomobject]@{ Problem = $text; Note = $null } }
    return [pscustomobject]@{ Problem = $null; Note = $text + ' -Execute would refuse; the dry run goes on.' }
}

# "## Unreleased" stays, empty, and the entries under it become the new version's. Only the first such
# heading, only at the start of a line, and in the file's own line ends. $null when there is none.
function Set-ChangelogStamp {
    param([string] $ChangelogText, [string] $Version, [string] $Date)
    $m = [regex]::Match($ChangelogText, '(?m)^## Unreleased(?<eol>\r?)$')
    if (-not $m.Success) { return $null }
    $nl = $m.Groups['eol'].Value + "`n"
    $insert = $nl + $nl + "## v$Version - $Date"
    return $ChangelogText.Substring(0, $m.Index + '## Unreleased'.Length) + $insert + $ChangelogText.Substring($m.Index + '## Unreleased'.Length)
}

# The stamp commit must differ from HEAD in CHANGELOG.md alone, by two added lines: the blank line and the
# version heading. Takes the lines of `git diff --numstat`, returns what is wrong, or $null.
function Test-StampDiff {
    param([string[]] $NumstatLines)
    $lines = @($NumstatLines | Where-Object { $_ -and $_.Trim() })
    if ($lines.Count -ne 1) { return "the stamp commit changes $($lines.Count) file(s); it must change CHANGELOG.md alone." }
    if ($lines[0] -notmatch '^2\t0\tCHANGELOG\.md$') { return "the stamp commit's change is '$($lines[0])'; it must be two lines added to CHANGELOG.md and none removed." }
    return $null
}

# ---------------------------------------------------------------------------------------------
# The changelog and the release body.
# ---------------------------------------------------------------------------------------------
# CHANGELOG.md is the record: every entry an icon, a bold one-sentence headline and the whole of what
# happened. The GitHub release body is made from it: the section's preamble, each entry's icon and headline
# with a "read more" link to that entry's own lines in the tagged file, the legend, and a link to the whole
# section. It points at the record and does not copy it, so it stays a page however much a release holds.

# The text with LF line ends, so line i of its split is line i+1 of the file whatever its endings.
function ConvertTo-LfText {
    param([string] $Text)
    return ($Text -replace "`r`n", "`n")
}

# The legend: the last block above the first "## " heading in which every line is a table row. A block, and
# not single lines, because the prose above it may mention a pipe. $null when there is none. Rows are the
# body rows' cells, Pairs the icon-and-meaning pairs in reading order, Table the block as written.
function Get-ChangelogLegend {
    param([string] $ChangelogText)
    $text = ConvertTo-LfText $ChangelogText
    $first = [regex]::Match($text, '(?m)^## ')
    $head = $text
    if ($first.Success) { $head = $text.Substring(0, $first.Index) }
    $block = $null
    foreach ($paragraph in ($head -split "`n`n")) {
        $rows = @(($paragraph -split "`n") | Where-Object { $_.Trim().Length -gt 0 })
        $prose = @($rows | Where-Object { -not $_.TrimStart().StartsWith('|') })
        if ($rows.Count -ge 3 -and $prose.Count -eq 0) { $block = $rows }
    }
    if ($null -eq $block) { return $null }
    $cells = New-Object System.Collections.ArrayList
    $pairs = New-Object System.Collections.ArrayList
    foreach ($row in @($block | Select-Object -Skip 2)) {
        $c = @($row.Trim().Trim('|').Split('|') | ForEach-Object { $_.Trim() })
        $null = $cells.Add($c)
        for ($i = 0; $i + 1 -lt $c.Count; $i += 2) {
            if ($c[$i]) { $null = $pairs.Add($c[$i] + ' ' + $c[$i + 1]) }
        }
    }
    return [pscustomobject]@{ Table = (@($block | ForEach-Object { $_.Trim() }) -join "`n"); Rows = $cells.ToArray(); Pairs = $pairs.ToArray() }
}

# What is wrong with the legend: nothing when it is the palette, in its order, as a table of six rows with
# two icon-and-meaning pairs each. The release body ends with this table as written.
function Get-LegendProblems {
    param([string] $ChangelogText)
    $legend = Get-ChangelogLegend $ChangelogText
    if ($null -eq $legend) {
        return @("CHANGELOG.md has no icon legend above its first '## ' heading: a Markdown table - a heading row, a delimiter row and one row per two icons - which every release body ends with.")
    }
    $problems = @()
    $expected = @($ChangelogPalette | ForEach-Object { $_.Icon + ' ' + $_.Means }) -join ' | '
    $published = @($legend.Pairs) -join ' | '
    if (-not [string]::Equals($expected, $published, [StringComparison]::Ordinal)) {
        $problems += "CHANGELOG.md's legend is not the approved palette in its order (`$ChangelogPalette in Tools/Publish-Release.ps1). It lists: $published"
    }
    $rows = @($legend.Rows)
    $short = @($rows | Where-Object { @($_).Count -ne 4 })
    if ($rows.Count -ne 6 -or $short.Count -gt 0) {
        $problems += "CHANGELOG.md's legend is not six rows of two icon-and-meaning pairs each."
    }
    return $problems
}

# One section of the changelog, read the way a release body is made from it: its heading, the prose above
# its first group (the preamble), its groups in order, and every entry with the numbers of its first and
# last line in the file. An entry is a line starting "- " and every following line that is blank or
# indented. It ends on its last line with text, so that a range never highlights the blank line before the
# next entry. An entry above the first group, and a paragraph under a group that is not an entry, are
# Problems: the body is made group by group, and has no place for either. $null when no line matches
# $HeadingPattern.
function Read-ChangelogSection {
    param([string] $ChangelogText, [string] $HeadingPattern)
    $lines = (ConvertTo-LfText $ChangelogText) -split "`n"
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $HeadingPattern) { $start = $i; break }
    }
    if ($start -lt 0) { return $null }
    $preamble = New-Object System.Collections.ArrayList
    $groups = New-Object System.Collections.ArrayList
    $entries = New-Object System.Collections.ArrayList
    $problems = New-Object System.Collections.ArrayList
    $group = $null
    $entry = $null
    for ($i = $start + 1; $i -le $lines.Count; $i++) {
        $line = $null
        if ($i -lt $lines.Count) { $line = $lines[$i] }
        $isEnd = ($null -eq $line) -or $line.StartsWith('## ')
        $groupMatch = $null
        if (-not $isEnd) { $groupMatch = [regex]::Match($line, '^### +(\S.*?)\s*$') }
        $isGroup = ($null -ne $groupMatch) -and $groupMatch.Success
        $isEntry = (-not $isEnd) -and ($line.StartsWith('- ') -or $line.StartsWith("-`t"))
        $continues = ($null -ne $entry) -and -not ($isEnd -or $isGroup -or $isEntry)
        if ($continues -and ($line.Trim().Length -eq 0 -or $line.StartsWith(' ') -or $line.StartsWith("`t"))) {
            $null = $entry.Lines.Add($line)
            if ($line.Trim().Length -gt 0) { $entry.Last = $i + 1 }
            continue
        }
        if ($null -ne $entry) {
            if ($null -eq $entry.Group) {
                $null = $problems.Add("CHANGELOG.md:$($entry.First): an entry above the first group heading of '$($lines[$start])'. Every entry sits under one of $($ChangelogGroups -join ', ').")
            }
            $null = $entries.Add($entry)
            $entry = $null
        }
        if ($isEnd) { break }
        if ($isGroup) {
            $group = $groupMatch.Groups[1].Value
            $null = $groups.Add([pscustomobject]@{ Name = $group; Line = $i + 1 })
            continue
        }
        if ($isEntry) {
            $entry = [pscustomobject]@{ First = $i + 1; Last = $i + 1; Group = $group; Lines = (New-Object System.Collections.ArrayList) }
            $null = $entry.Lines.Add($line)
            continue
        }
        if ($null -eq $group) {
            $null = $preamble.Add($line)
            continue
        }
        if ($line.Trim().Length -gt 0) {
            $null = $problems.Add("CHANGELOG.md:$($i + 1): a paragraph under '### $group' that is not an entry. A group holds entries and nothing else; prose belongs in the preamble, above the first group.")
        }
    }
    return [pscustomobject]@{
        Heading     = $lines[$start]
        HeadingLine = $start + 1
        Preamble    = ((@($preamble.ToArray()) -join "`n").Trim())
        Groups      = $groups.ToArray()
        Entries     = $entries.ToArray()
        Problems    = $problems.ToArray()
    }
}

# An entry's lines as one line with its white space collapsed, because the file wraps an entry.
function Join-ChangelogEntry {
    param($Entry)
    return ((@($Entry.Lines) -join ' ') -replace '\s+', ' ').Trim()
}

# An entry's icon, headline and detail, or $null when it is not "- <icon> **Headline.** the detail".
function Split-ChangelogEntry {
    param([string] $Joined)
    $m = [regex]::Match($Joined, '^-\s+(?<icon>\S+)\s+\*\*(?<headline>.+?)\*\*\s*(?<detail>.*)$')
    if (-not $m.Success) { return $null }
    return [pscustomobject]@{ Icon = $m.Groups['icon'].Value; Headline = $m.Groups['headline'].Value.Trim(); Detail = $m.Groups['detail'].Value }
}

# How many words in a row a detail's opening shares with its headline's, case and markup aside.
function Get-SharedOpeningWords {
    param([string] $Headline, [string] $Detail)
    $left = @([regex]::Matches(($Headline -replace '[`*]', ''), "[A-Za-z0-9']+") | ForEach-Object { $_.Value.ToUpperInvariant() })
    $right = @([regex]::Matches(($Detail -replace '[`*]', ''), "[A-Za-z0-9']+") | ForEach-Object { $_.Value.ToUpperInvariant() })
    $n = 0
    while ($n -lt $left.Count -and $n -lt $right.Count -and [string]::Equals($left[$n], $right[$n], [StringComparison]::Ordinal)) { $n++ }
    return $n
}

# What is wrong with one entry, given its joined text and the line it starts on. The icon is compared
# ordinally: a culture comparison ignores the variation selector that three of the icons carry.
function Get-EntryProblems {
    param([string] $Joined, [int] $Line)
    $where = "CHANGELOG.md:$Line"
    $excerpt = $Joined
    if ($excerpt.Length -gt 90) { $excerpt = $excerpt.Substring(0, 90) + '...' }
    $e = Split-ChangelogEntry $Joined
    if ($null -eq $e) { return @("${where}: not in the shape '- <icon> **One-sentence headline.** the detail' - $excerpt") }
    $problems = @()
    $known = @($ChangelogPalette | Where-Object { [string]::Equals($_.Icon, $e.Icon, [StringComparison]::Ordinal) })
    if ($known.Count -eq 0) { $problems += "${where}: '$($e.Icon)' is not one of the legend's twelve icons - $excerpt" }
    $h = $e.Headline
    if (-not $h.EndsWith('.')) { $problems += "${where}: the headline does not end in a full stop - $h" }
    elseif ($h.Substring(0, $h.Length - 1) -match '[.!?]\s') { $problems += "${where}: the headline is more than one sentence - $h" }
    if ($h.Length -gt $HeadlineBudget) { $problems += "${where}: the headline is $($h.Length) characters, over the $HeadlineBudget a headline may be - $h" }
    $shared = Get-SharedOpeningWords $h $e.Detail
    if ($shared -gt $RestatementBudget) { $problems += "${where}: the detail opens with $shared of the headline's own words in a row, which is the headline said twice - $excerpt" }
    return $problems
}

# Group headings that are not Keep a Changelog's, appear twice, or run out of its order.
function Get-GroupProblems {
    param($Groups, [string] $Heading)
    $problems = @()
    $seen = New-Object System.Collections.ArrayList
    foreach ($g in @($Groups)) {
        $name = [string]$g.Name
        $index = [array]::IndexOf($ChangelogGroups, $name)
        if ($index -lt 0) { $problems += "CHANGELOG.md:$($g.Line): '### $name' is not a Keep a Changelog group: $($ChangelogGroups -join ', ')."; continue }
        if ($seen.Contains($name)) { $problems += "CHANGELOG.md:$($g.Line): '### $name' appears twice under '$Heading'; its entries belong in one list."; continue }
        if ($seen.Count -gt 0) {
            $previous = [string]$seen[$seen.Count - 1]
            if ($index -lt [array]::IndexOf($ChangelogGroups, $previous)) { $problems += "CHANGELOG.md:$($g.Line): '### $name' comes after '### $previous', out of Keep a Changelog's order: $($ChangelogGroups -join ', ')." }
        }
        $null = $seen.Add($name)
    }
    return $problems
}

# Every character of $UntypedCharacters in $Text, outside its code spans, as sentences naming $Where.
function Get-UntypedCharacterProblems {
    param([string] $Text, [string] $Where)
    $plain = [regex]::Replace($Text, '`[^`]*`', '')
    $problems = @()
    foreach ($u in $UntypedCharacters) {
        if ($plain.IndexOf([string]$u.Character, [StringComparison]::Ordinal) -ge 0) { $problems += "$Where carries $($u.Says)." }
    }
    return $problems
}

# Everything step 3 refuses about the Unreleased section, as sentences, with the number of entries and the
# preamble. The preamble and the headlines are what the release page shows, so they are held to the
# untyped-character rule too. A detail never reaches the page, and is not.
function Test-UnreleasedSection {
    param([string] $ChangelogText)
    $problems = @(Get-LegendProblems $ChangelogText)
    $section = Read-ChangelogSection $ChangelogText '^## Unreleased\s*$'
    if ($null -eq $section) {
        return [pscustomobject]@{ Problems = @($problems + "CHANGELOG.md has no '## Unreleased' heading."); Entries = 0; Preamble = '' }
    }
    $problems += @($section.Problems)
    $problems += @(Get-GroupProblems $section.Groups $section.Heading)
    foreach ($e in @($section.Entries)) {
        $joined = Join-ChangelogEntry $e
        $problems += @(Get-EntryProblems -Joined $joined -Line $e.First)
        $parts = Split-ChangelogEntry $joined
        if ($null -ne $parts) { $problems += @(Get-UntypedCharacterProblems $parts.Headline "The headline at CHANGELOG.md:$($e.First)") }
    }
    if ($section.Preamble) { $problems += @(Get-UntypedCharacterProblems $section.Preamble "The Unreleased section's preamble") }
    return [pscustomobject]@{ Problems = $problems; Entries = @($section.Entries).Count; Preamble = $section.Preamble }
}

# The anchor GitHub gives a heading: code spans lose their angle brackets, a link becomes its text, inline
# HTML goes, and so do code and emphasis marks; then letters, digits, hyphens and underscores stay, in
# lower case, a space becomes a hyphen, and the rest goes.
function Get-GitHubAnchor {
    param([string] $Heading)
    $text = $Heading
    $spans = [regex]::Matches($text, '`([^`]*)`')
    for ($k = $spans.Count - 1; $k -ge 0; $k--) {
        $s = $spans[$k]
        $text = $text.Substring(0, $s.Index) + ($s.Groups[1].Value -replace '[<>]', '') + $text.Substring($s.Index + $s.Length)
    }
    $text = [regex]::Replace($text, '\[([^\]]*)\]\([^)]*\)', '$1')
    $text = [regex]::Replace($text, '<[^>]*>', '')
    $text = [regex]::Replace($text, '[`*]', '')
    $slug = New-Object System.Text.StringBuilder
    foreach ($ch in $text.Trim().ToCharArray()) {
        if ([char]::IsLetterOrDigit($ch) -or $ch -eq [char]'-' -or $ch -eq [char]'_') { $null = $slug.Append([char]::ToLowerInvariant($ch)) }
        elseif ($ch -eq [char]' ' -or $ch -eq [char]"`t") { $null = $slug.Append('-') }
        else {
            $category = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
            if ($category -eq [System.Globalization.UnicodeCategory]::NonSpacingMark -or
                $category -eq [System.Globalization.UnicodeCategory]::SpacingCombiningMark -or
                $category -eq [System.Globalization.UnicodeCategory]::EnclosingMark) { $null = $slug.Append($ch) }
        }
    }
    return $slug.ToString()
}

# The GitHub release body for $Version, made from the stamped changelog - the text the stamp commit carries
# and the tag will point at - so that every line range is true of the file a reader opens. It holds the
# preamble, then each group's entries as icon, headline and a "read more" link to that entry's own lines
# (CHANGELOG.md?plain=1#L<first>-L<last>, the source view, which highlights exactly those lines), then the
# legend and a link to the whole section. Over $Limit the links go and the headlines stay. Shape says
# which of the two bodies this is.
function New-ReleaseBody {
    param([string] $StampedText, [string] $Version, [string] $RepositoryUrl, [int] $Limit)
    $result = [pscustomobject]@{ Body = ''; Shape = ''; Entries = 0; Groups = 0; LinkedLength = 0; Problems = @() }
    $section = Read-ChangelogSection $StampedText ('^## v' + [regex]::Escape($Version) + ' - ')
    if ($null -eq $section) {
        $result.Problems = @("the stamped CHANGELOG.md has no '## v$Version - ' section to make a release body from.")
        return $result
    }
    $problems = @($section.Problems)
    $legend = Get-ChangelogLegend $StampedText
    if ($null -eq $legend) { $problems += 'CHANGELOG.md has no icon legend table for the release body to end with.' }
    $items = New-Object System.Collections.ArrayList
    foreach ($e in @($section.Entries)) {
        $parts = Split-ChangelogEntry (Join-ChangelogEntry $e)
        if ($null -eq $parts) { $problems += "CHANGELOG.md:$($e.First): not in the shape '- <icon> **One-sentence headline.** the detail'."; continue }
        $null = $items.Add([pscustomobject]@{ Group = $e.Group; Icon = $parts.Icon; Headline = $parts.Headline; First = $e.First; Last = $e.Last })
    }
    if ($problems.Count -gt 0) {
        $result.Problems = $problems
        return $result
    }
    $file = $RepositoryUrl + '/blob/v' + $Version + '/CHANGELOG.md'
    $anchor = Get-GitHubAnchor ($section.Heading -replace '^##\s+', '')
    $paragraphs = @()
    if ($section.Preamble) {
        $paragraphs = @(($section.Preamble -split "\n[ \t]*\n") | ForEach-Object { ($_ -replace '\s+', ' ').Trim() } | Where-Object { $_.Length -gt 0 })
    }
    $used = New-Object System.Collections.ArrayList
    foreach ($g in @($section.Groups)) {
        $name = [string]$g.Name
        if ($used.Contains($name)) { continue }
        if (@($items | Where-Object { [string]::Equals([string]$_.Group, $name, [StringComparison]::Ordinal) }).Count -gt 0) { $null = $used.Add($name) }
    }
    $bodies = @{}
    foreach ($linked in @($true, $false)) {
        $out = New-Object System.Collections.ArrayList
        foreach ($p in $paragraphs) { $null = $out.Add($p); $null = $out.Add('') }
        foreach ($name in $used) {
            $null = $out.Add('### ' + $name)
            $null = $out.Add('')
            foreach ($it in @($items | Where-Object { [string]::Equals([string]$_.Group, $name, [StringComparison]::Ordinal) })) {
                $line = '- ' + $it.Icon + ' **' + $it.Headline + '**'
                if ($linked) { $line += ' [read more](' + $file + '?plain=1#L' + $it.First + '-L' + $it.Last + ')' }
                $null = $out.Add($line)
            }
            $null = $out.Add('')
        }
        $null = $out.Add('---')
        $null = $out.Add('')
        $null = $out.Add($legend.Table)
        $null = $out.Add('')
        $null = $out.Add('The full changelog for this release: [CHANGELOG.md](' + $file + '#' + $anchor + ')')
        $bodies[$linked] = ((@($out.ToArray()) -join "`n") -replace "`n{3,}", "`n`n").Trim() + "`n"
    }
    $result.Body = $bodies[$true]
    $result.Shape = 'linked'
    if ($result.Body.Length -gt $Limit) {
        $result.Body = $bodies[$false]
        $result.Shape = 'headlines'
    }
    $result.Entries = $items.Count
    $result.Groups = $used.Count
    $result.LinkedLength = $bodies[$true].Length
    return $result
}

# Everything from the first released heading ("## v") to the end of the file, which nothing may change.
function Get-ReleasedChangelog {
    param([string] $ChangelogText)
    $text = ConvertTo-LfText $ChangelogText
    $m = [regex]::Match($text, '(?m)^## v')
    if (-not $m.Success) { return '' }
    return $text.Substring($m.Index).TrimEnd()
}

# $null when the released sections are exactly what the latest release's tag carries, and otherwise a
# sentence that names the section where they part.
function Test-ReleasedSectionsUnchanged {
    param([string] $ChangelogText, [string] $TaggedText, [string] $Tag)
    $now = Get-ReleasedChangelog $ChangelogText
    $then = Get-ReleasedChangelog $TaggedText
    if ([string]::Equals($now, $then, [StringComparison]::Ordinal)) { return $null }
    $a = @($now -split '(?m)^(?=## )')
    $b = @($then -split '(?m)^(?=## )')
    $where = ''
    for ($k = 0; $k -lt [Math]::Max($a.Count, $b.Count); $k++) {
        $x = ''
        $y = ''
        if ($k -lt $a.Count) { $x = $a[$k].TrimEnd() }
        if ($k -lt $b.Count) { $y = $b[$k].TrimEnd() }
        if (-not [string]::Equals($x, $y, [StringComparison]::Ordinal)) {
            $where = ($x -split "`n")[0]
            if (-not $where) { $where = ($y -split "`n")[0] }
            break
        }
    }
    return "CHANGELOG.md's released sections differ from what $Tag carries, from '$where' on. A released section is a record and is never rewritten: put it back as $Tag has it (git diff $Tag -- CHANGELOG.md)."
}

# owner/name from the origin URL, https or ssh.
function Get-GitHubRepository {
    param([string] $RemoteUrl)
    if ($RemoteUrl -match 'github\.com[:/](?<repo>[^/\s]+/[^/\s]+?)(?:\.git)?/?$') { return $Matches['repo'] }
    return $null
}

# HEAD against origin/master. Publishing needs them equal; a dry run only notes the difference.
function Get-HeadVerdict {
    param([string] $Head, [string] $RemoteTip, [bool] $Publishing)
    if ($Head -eq $RemoteTip) { return [pscustomobject]@{ Problem = $null; Note = $null } }
    $text = "HEAD $Head is not $Remote/$ReleaseBranch ($RemoteTip). A release is master's tip, and its stamp commit goes onto master as a fast-forward."
    if ($Publishing) { return [pscustomobject]@{ Problem = $text; Note = $null } }
    return [pscustomobject]@{ Problem = $null; Note = $text + ' -Execute would refuse; the dry run goes on.' }
}

# The certificate's remaining life: expired refuses, under $CertificateWarnDays warns.
function Get-CertificateVerdict {
    param([datetime] $NotAfter, [datetime] $Now)
    $days = [int][math]::Floor(($NotAfter - $Now).TotalDays)
    if ($NotAfter -le $Now) { return [pscustomobject]@{ Problem = "the signing certificate EXPIRED on $($NotAfter.ToString('yyyy-MM-dd')). Renew it - and ship the new thumbprint in an update first - before releasing."; Warning = $null; Days = $days } }
    if ($days -lt $CertificateWarnDays) { return [pscustomobject]@{ Problem = $null; Warning = "the signing certificate expires in $days day(s), on $($NotAfter.ToString('yyyy-MM-dd'))."; Days = $days } }
    return [pscustomobject]@{ Problem = $null; Warning = $null; Days = $days }
}

function Test-InstallerSize {
    param([long] $Bytes, [int] $CapMB)
    if ($Bytes -gt ([long]$CapMB * 1MB)) {
        return "the installer is $([math]::Round($Bytes / 1MB, 2)) MB, over the auto-updater's $CapMB MB download cap: a PC with version 3.1.0.325 would never get it."
    }
    return $null
}

# The updater's check, compiled from the updater's own source: Core's InstallerSignature, which the add-in
# calls. Compiled once in a process. Windows PowerShell 5.1's Add-Type is the .NET Framework's C# 5
# compiler, so that file must stay C# 5.
function Get-InstallerSignatureType {
    param([string] $Root)
    $type = $InstallerSignatureType -as [type]
    if (-not $type) {
        Add-Type -TypeDefinition ([System.IO.File]::ReadAllText((Join-Path $Root $InstallerSignatureSource))) -Language CSharp
        $type = $InstallerSignatureType -as [type]
    }
    return $type
}

# What the updater answers for the installer ('' when it would run it), and whether there is a timestamp,
# without which the signature dies with the certificate. $null when every installed copy would accept it.
function Get-SignatureVerdict {
    param([string] $UpdaterRefusal, [bool] $Timestamped)
    if ($UpdaterRefusal) { return "every installed copy would refuse this installer: $UpdaterRefusal" }
    if (-not $Timestamped) { return 'the signature carries no timestamp, so it would stop being valid when the certificate expires.' }
    return $null
}

# signtool, by thumbprint. Never /a, which picks any certificate in the store that it finds fit.
function Get-SignToolArgumentList {
    param([string] $Thumbprint, [string] $TimestampUrl, [string] $File)
    return @('sign', '/sha1', $Thumbprint, '/fd', 'SHA256', '/tr', $TimestampUrl, '/td', 'SHA256', (Format-Argument $File))
}

function Get-GhReleaseArgumentList {
    param([string] $Repository, [string] $Tag, [string] $Asset, [string] $Target, [string] $NotesFile)
    return @('release', 'create', $Tag, $Asset, '--repo', $Repository, '--target', $Target,
        '--title', "OutlookAI $Tag", '--notes-file', $NotesFile)
}

# The pinned thumbprint, as OutlookAI.csproj holds it. check-pinned-constants.ps1 holds the updater's copy
# equal to it.
function Get-PinnedThumbprint {
    param([string] $ProjectText)
    $m = [regex]::Match($ProjectText, '<ManifestCertificateThumbprint>\s*([0-9A-Fa-f]{40})\s*</ManifestCertificateThumbprint>')
    if (-not $m.Success) { return $null }
    return $m.Groups[1].Value.ToUpperInvariant()
}

# The type of a script's parameter, read from its param() block by the parser without running the script.
# The self-test proves with it that a step can be started where the step itself cannot run. $null when the
# script does not parse or declares no such parameter.
function Get-ScriptParameterType {
    param([string] $Path, [string] $Name)
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
    if (@($errors).Count -gt 0 -or -not $ast.ParamBlock) { return $null }
    foreach ($p in $ast.ParamBlock.Parameters) {
        if ($p.Name.VariablePath.UserPath -eq $Name) { return $p.StaticType.Name }
    }
    return $null
}

# An empty folder for this run. One that an earlier run of the same version left goes aside, whole, and its
# new path is returned; '' when there was none.
function New-ReleaseDirectory {
    param([string] $Path, [DateTime] $Now)
    $aside = ''
    if (Test-Path -LiteralPath $Path) {
        $aside = "$Path-before-$($Now.ToString('yyyyMMdd-HHmmss'))"
        Rename-Item -LiteralPath $Path -NewName ([System.IO.Path]::GetFileName($aside))
    }
    [void](New-Item -ItemType Directory -Force -Path $Path)
    return $aside
}

# The results folder Invoke-TestsOnBuildVm.ps1 names in its log ("results   <dir>").
function Get-TestRunDirectory {
    param([string[]] $LogLines)
    foreach ($l in @($LogLines)) {
        if ($l -match '\]\s+results\s+(?<dir>\S.*)$') { return $Matches['dir'].Trim() }
    }
    return $null
}

# The newest run in -Roots whose folder's name matches -Pattern and whose record -Accept takes: what its
# summary.json says, or $null when there is none. A folder's name starts with the time its run started.
function Find-NewestRun {
    param([string[]] $Roots, [string] $Pattern, [scriptblock] $Accept)
    $folders = @($Roots | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Get-ChildItem -LiteralPath $_ -Directory } | Where-Object { $_.Name -cmatch $Pattern })
    foreach ($folder in @($folders | Sort-Object Name -Descending)) {
        $file = Join-Path $folder.FullName 'summary.json'
        if (-not (Test-Path -LiteralPath $file)) { continue }
        try { $said = [System.IO.File]::ReadAllText($file) | ConvertFrom-Json } catch { continue }
        if (& $Accept $said) { return $said }
    }
    return $null
}

# A live run or a rehearsal that says something of the whole: it left nothing out, and came to its end.
$WholeRunWithVerdict = { param($Said) $Said.narrowed -eq $false -and @('PASS', 'FAIL') -ccontains $Said.verdict }

# How much ran in a run on the build VM, from its summary.json. Nothing at all gives zeros.
function Get-TestCounts {
    param([object] $Said)
    return [ordered]@{ suite = [int]$Said.suite.passed; secondTimeZone = [int]$Said.zonePass.suite.passed; selfTests = [int]$Said.selfTests.run; skipped = [int]$Said.suite.skipped }
}

# The part of that run in which nothing ran, as a refusal, or $null.
function Get-EmptyCountProblem {
    param([System.Collections.IDictionary] $Counts)
    $empty = @()
    if ($Counts['suite'] -eq 0) { $empty += 'no test of the suite' }
    if ($Counts['secondTimeZone'] -eq 0) { $empty += 'no test in the second time zone' }
    if ($Counts['selfTests'] -eq 0) { $empty += 'no self-test' }
    if ($empty.Count -eq 0) { return $null }
    return "the build VM's run passed, and $($empty -join ' and ') ran in it, so it shows nothing of them."
}

# Those counts in one line, each beside that of -Before, the last passed run of an earlier commit.
function Get-TestCountWords {
    param([System.Collections.IDictionary] $Counts, [System.Collections.IDictionary] $Before, [string] $BeforeCommit)
    $names = [ordered]@{ suite = 'in the suite'; secondTimeZone = 'in the second time zone'; selfTests = 'self-tests'; skipped = 'skipped' }
    $words = @($names.Keys | ForEach-Object { "$($Counts[$_]) $($names[$_])$(if ($null -ne $Before) { " (was $($Before[$_]))" })" }) -join ', '
    if ($null -eq $Before) { return "$words; no passed run of an earlier commit is kept to set beside it" }
    $words += "; before: the last passed run of an earlier commit, $($BeforeCommit.Substring(0, 12))"
    if (@('suite', 'secondTimeZone', 'selfTests' | Where-Object { $Counts[$_] -lt $Before[$_] }).Count -gt 0) { return "FEWER THAN BEFORE: $words" }
    return $words
}

# One line on a live run or a rehearsal: how it ended, when, and how far its commit is from this release's.
# -FilesChanged is the number of files it proves something about that differ, $null when git cannot say.
function Get-RunWords {
    param([object] $Said, [string] $Head, [object] $FilesChanged)
    if ($null -eq $Said) { return 'NONE FOUND: no record of a whole one is kept on this PC' }
    $sha = [string]$Said.revision.sha
    $words = "$($Said.verdict) on $(([string]$Said.runId) -replace '^(\d{4})(\d\d)(\d\d)-.*$', '$1-$2-$3')"
    if ($null -ne $Said.suite) { $words += ", $([int]$Said.suite.passed) passed, $([int]$Said.suite.failed) failed" }
    if ($sha -ceq $Head) { return "$words, of this commit" }
    if (-not $sha -or $null -eq $FilesChanged) { return "$words, of another commit, and git cannot say how far it is from this one" }
    $words += ", of $($sha.Substring(0, 12)); "
    if ($FilesChanged -eq 0) { return $words + 'nothing it proves something about has changed since' }
    return $words + "$FilesChanged file(s) of the product or the live tests have changed since"
}

# =============================================================================================
# Self-test.
# =============================================================================================
function Invoke-SelfTest {
    Start-SelfTest

    Write-Host "Tools/Publish-Release.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    Write-Host ''
    Write-Host '== the version bump =='
    Assert-SelfTestEqual 'a patch bump is accepted' $true ($null -eq (Test-VersionBumpText '0.0.1'))
    Assert-SelfTestEqual 'a major bump is accepted' $true ($null -eq (Test-VersionBumpText '1.0.0'))
    Assert-SelfTestEqual 'no bump is refused' $true ([string](Test-VersionBumpText '')).Contains('required')
    Assert-SelfTestEqual '0.0.0 is refused' $true ([string](Test-VersionBumpText '0.0.0')).Contains('at least the patch')
    Assert-SelfTestEqual 'two parts are refused' $true ([string](Test-VersionBumpText '0.1')).Contains('major.minor.patch')
    Assert-SelfTestEqual 'four parts are refused' $true ([string](Test-VersionBumpText '0.0.1.0')).Contains('major.minor.patch')
    Assert-SelfTestEqual 'a v prefix is refused' $true ([string](Test-VersionBumpText 'v0.0.1')).Contains('major.minor.patch')

    Write-Host ''
    Write-Host '== the version =='
    Assert-SelfTestEqual 'the base of the latest tag' '3.1.0' (Get-BaseVersionFromTag 'v3.1.0.325')
    Assert-SelfTestEqual 'a tag without the v' '2.3.4' (Get-BaseVersionFromTag '2.3.4.145')
    Assert-SelfTestEqual 'no release at all is 0.0.0' '0.0.0' (Get-BaseVersionFromTag '')
    Assert-SelfTestEqual 'a tag that is not a version is 0.0.0' '0.0.0' (Get-BaseVersionFromTag 'nightly')
    Assert-SelfTestEqual 'a patch adds to the patch' '3.1.1' (Get-NextBaseVersion '3.1.0' '0.0.1')
    Assert-SelfTestEqual 'two patches add two' '3.1.7' (Get-NextBaseVersion '3.1.5' '0.0.2')
    Assert-SelfTestEqual 'a minor resets the patch' '3.2.0' (Get-NextBaseVersion '3.1.5' '0.1.0')
    Assert-SelfTestEqual 'a minor bump keeps its own patch' '3.2.1' (Get-NextBaseVersion '3.1.5' '0.1.1')
    Assert-SelfTestEqual 'a major resets minor and patch' '4.0.0' (Get-NextBaseVersion '3.1.5' '1.0.0')
    Assert-SelfTestEqual 'a major bump keeps its own minor and patch' '4.2.3' (Get-NextBaseVersion '3.1.5' '1.2.3')
    Assert-SelfTestEqual 'the fourth part is the commit count plus the stamp commit' '3.1.1.325' (Get-FullVersion '3.1.1' 324)
    $threw = $false
    try { $null = Get-FullVersion '3.1.1' 65535 } catch { $threw = $true }
    Assert-SelfTestEqual 'a fourth part over 65535 is refused' $true $threw

    Write-Host ''
    Write-Host '== the changelog: the stamp =='
    $log = "# Changelog`n`n## Unreleased`n`n- Fix one thing`n- Add another`n`n### Notes`n`ndetail`n`n## v3.1.0.325 - 2026-08-15`n`n- Older`n"

    Assert-SelfTestEqual 'GitHub''s release body limit' 125000 $ReleaseBodyLimit
    $v = Get-NotesLengthVerdict -Notes ('x' * 125000) -Limit 125000 -Publishing $true
    Assert-SelfTestEqual 'notes at the limit may publish' $true ($null -eq $v.Problem -and $null -eq $v.Note)
    $v = Get-NotesLengthVerdict -Notes ('x' * 125001) -Limit 125000 -Publishing $true
    Assert-SelfTestEqual 'one character over refuses to publish' $true ([string]$v.Problem).Contains('125001 characters')
    $v = Get-NotesLengthVerdict -Notes ('x' * 125001) -Limit 125000 -Publishing $false
    Assert-SelfTestEqual 'and a dry run of it goes on, noted' $true ($null -eq $v.Problem -and ([string]$v.Note).Contains('dry run goes on'))
    $stamped = Set-ChangelogStamp $log '3.1.1.325' '2026-10-03'
    Assert-SelfTestEqual 'the stamp leaves Unreleased empty and heads the entries with the version' $true ($stamped.StartsWith("# Changelog`n`n## Unreleased`n`n## v3.1.1.325 - 2026-10-03`n`n- Fix one thing`n"))
    Assert-SelfTestEqual 'and changes nothing else' $log ($stamped.Replace("`n`n## v3.1.1.325 - 2026-10-03", ''))

    $crlf = $log.Replace("`n", "`r`n")
    Assert-SelfTestEqual 'a CRLF file is stamped in CRLF' $true ((Set-ChangelogStamp $crlf '1.2.3.4' '2026-10-03').Contains("## Unreleased`r`n`r`n## v1.2.3.4 - 2026-10-03`r`n"))
    Assert-SelfTestEqual 'only the first Unreleased heading is stamped' 1 ([regex]::Matches((Set-ChangelogStamp ($log + "## Unreleased`n") '1.2.3.4' 'd'), '## v1\.2\.3\.4').Count)
    Assert-SelfTestEqual 'a heading that merely contains it is not it' $true ($null -eq (Set-ChangelogStamp "### Unreleased`n- x`n" '1.2.3.4' 'd'))
    Assert-SelfTestEqual 'the stamp diff that is right' $true ($null -eq (Test-StampDiff @("2`t0`tCHANGELOG.md")))
    Assert-SelfTestEqual 'a stamp that touches another file is refused' $true ([string](Test-StampDiff @("2`t0`tCHANGELOG.md", "1`t1`tProperties/AssemblyInfo.cs"))).Contains('2 file(s)')
    Assert-SelfTestEqual 'a stamp that removes a line is refused' $true ([string](Test-StampDiff @("2`t1`tCHANGELOG.md"))).Contains('none removed')
    Assert-SelfTestEqual 'no change at all is refused' $true ([string](Test-StampDiff @())).Contains('0 file(s)')

    Write-Host ''
    Write-Host '== the changelog''s rules and the release body =='
    # Code points, because a culture comparison ignores the variation selector that three icons carry.
    function Get-CodePointText([string] $Text) {
        $points = @()
        for ($n = 0; $n -lt $Text.Length; $n++) {
            $point = [char]::ConvertToUtf32($Text, $n)
            if ($point -gt 0xFFFF) { $n++ }
            $points += ('{0:X}' -f $point)
        }
        return ($points -join ' ')
    }
    $palette = @($ChangelogPalette)
    Assert-SelfTestEqual 'the palette is twelve icons' 12 $palette.Count
    Assert-SelfTestEqual 'exactly these code points, in the approved order' '2728|1F41B|1F527|1F512|1F5D1 FE0F|1F4A5|1F4DD|2705|1F4E6|26A1|267B FE0F|2B06 FE0F' (@($palette | ForEach-Object { Get-CodePointText $_.Icon }) -join '|')
    Assert-SelfTestEqual 'each with its meaning, the first and the last' 'new capability|dependency move' ($palette[0].Means + '|' + $palette[11].Means)
    $icon = @{}
    foreach ($p in $palette) { $icon[$p.Means] = $p.Icon }
    $newIcon = $icon['new capability']
    $fixIcon = $icon['fix']
    $testIcon = $icon['tests and the gate']
    $legendLines = @('| Icon | Meaning | Icon | Meaning |', '|---|---|---|---|')
    for ($k = 0; $k -lt $palette.Count; $k += 2) { $legendLines += ('| ' + $palette[$k].Icon + ' | ' + $palette[$k].Means + ' | ' + $palette[$k + 1].Icon + ' | ' + $palette[$k + 1].Means + ' |') }
    $legendText = $legendLines -join "`n"
    $fixture = @('# Changelog', '', 'Prose above the legend that mentions a | pipe.', '', $legendText, '', '## Unreleased', '',
        'This release does two things.', 'It wraps.', '', 'A second paragraph.', '',
        '### Added', '', "- $newIcon **A new thing.**", '  The detail of it,', '  over two lines.', '',
        "- $testIcon **A test of it.** Detail on the headline's own line.", '',
        '### Fixed', '', "- $fixIcon **A fixed thing.**", '',
        '## v1.0.0.1 - 2026-01-01', '', '- Older, in the old shape.', '') -join "`n"
    $clean = Test-UnreleasedSection $fixture
    Assert-SelfTestEqual 'a changelog in the shape breaks no rule' '' (@($clean.Problems) -join ' | ')
    Assert-SelfTestEqual 'its entries are counted' 3 $clean.Entries
    Assert-SelfTestEqual 'and its preamble is the prose above the first group' "This release does two things.`nIt wraps.`n`nA second paragraph." $clean.Preamble
    $broken = @(
        @('an entry with no icon', "- $fixIcon **A fixed thing.**", '- **A fixed thing.**', 'not in the shape'),
        @('an icon the palette does not have', "- $fixIcon **A fixed thing.**", '- 🎉 **A fixed thing.**', 'twelve icons'),
        @('a headline nobody made bold', "- $fixIcon **A fixed thing.**", "- $fixIcon A fixed thing.", 'not in the shape'),
        @('a headline of two sentences', "- $fixIcon **A fixed thing.**", "- $fixIcon **Two sentences. That is one too many.**", 'more than one sentence'),
        @('a headline with no full stop', "- $fixIcon **A fixed thing.**", "- $fixIcon **A fixed thing**", 'full stop'),
        @('a headline one character over budget', "- $fixIcon **A fixed thing.**", ("- $fixIcon **" + ('x' * $HeadlineBudget) + '.**'), 'over the 100'),
        @('a detail that opens with its headline', "- $fixIcon **A fixed thing.**", "- $fixIcon **The packer's own asset list no longer disagrees.** The packer's own asset list no longer disagrees, because it is written once.", 'the headline said twice'),
        @('a group Keep a Changelog does not have', '### Fixed', '### Improved', 'not a Keep a Changelog group'),
        @('a group out of its order', '### Added', '### Security', 'out of Keep a Changelog''s order'),
        @('the same group twice', "- $fixIcon **A fixed thing.**", "- $fixIcon **A fixed thing.**`n`n### Fixed`n`n- $fixIcon **Fixed again.**", 'appears twice'),
        @('an entry above the first group', 'A second paragraph.', "A second paragraph.`n`n- $newIcon **Above every group.**", 'above the first group heading'),
        @('a paragraph under a group', "  over two lines.`n", "  over two lines.`n`nA paragraph nobody indented.`n", 'a paragraph under'),
        @('an em dash in a headline', '**A fixed thing.**', ('**A fixed ' + [char]0x2014 + ' thing.**'), 'an em dash'),
        @('a curly quote in the preamble', 'It wraps.', ('It' + [char]0x2019 + 's wrapped.'), 'curly closing quote'),
        @('a legend on one line', $legendText, (@($palette | ForEach-Object { $_.Icon + ' ' + $_.Means }) -join ' - '), 'no icon legend'),
        @('a legend missing an icon', ('| ' + $palette[10].Icon + ' | ' + $palette[10].Means + ' | ' + $palette[11].Icon + ' | ' + $palette[11].Means + ' |'), ('| ' + $palette[10].Icon + ' | ' + $palette[10].Means + ' | | |'), 'not the approved palette')
    )
    foreach ($b in $broken) {
        $found = @((Test-UnreleasedSection ($fixture.Replace($b[1], $b[2]))).Problems) -join ' | '
        Assert-SelfTestEqual "refused: $($b[0])" $true ($found.Contains($b[3]))
    }
    Assert-SelfTestEqual 'a headline of exactly 100 characters is allowed' '' (@((Test-UnreleasedSection ($fixture.Replace('**A fixed thing.**', ('**' + ('x' * ($HeadlineBudget - 1)) + '.**')))).Problems) -join ' | ')
    Assert-SelfTestEqual 'a short subject shared with the headline is ordinary English' 3 (Get-SharedOpeningWords 'The upload set is data.' ' The upload set was a judgement until today.')
    Assert-SelfTestEqual 'a dash in a detail is not refused: no detail reaches the release page' '' (@((Test-UnreleasedSection ($fixture.Replace('  over two lines.', ('  over two lines ' + [char]0x2014 + ' and on.')))).Problems) -join ' | ')
    Assert-SelfTestEqual 'nor one inside a code span in a headline' '' (@((Test-UnreleasedSection ($fixture.Replace('**A fixed thing.**', ('**A fixed `a' + [char]0x2014 + 'b` thing.**')))).Problems) -join ' | ')
    $emptied = "# Changelog`n`n$legendText`n`n## Unreleased`n`nA preamble alone.`n`n### Added`n`n## v1.0.0.1 - 2026-01-01`n`n- Older.`n"
    Assert-SelfTestEqual 'a preamble and a group heading with no entry under it is no entries' 0 (Test-UnreleasedSection $emptied).Entries
    $v = Get-PreambleVerdict -Preamble '' -Publishing $true
    Assert-SelfTestEqual 'no preamble refuses to publish' $true ([string]$v.Problem).Contains('no preamble')
    $v = Get-PreambleVerdict -Preamble '' -Publishing $false
    Assert-SelfTestEqual 'and a dry run of it goes on, noted' $true ($null -eq $v.Problem -and ([string]$v.Note).Contains('dry run goes on'))
    $v = Get-PreambleVerdict -Preamble 'What this release is.' -Publishing $true
    Assert-SelfTestEqual 'a preamble may publish' $true ($null -eq $v.Problem -and $null -eq $v.Note)
    $stampedFixture = Set-ChangelogStamp $fixture '1.2.3.4' '2026-10-03'
    $made = New-ReleaseBody -StampedText $stampedFixture -Version '1.2.3.4' -RepositoryUrl 'https://github.com/o/r' -Limit 125000
    $file = 'https://github.com/o/r/blob/v1.2.3.4/CHANGELOG.md'
    $expectedBody = (@('This release does two things. It wraps.', '', 'A second paragraph.', '', '### Added', '',
            ('- ' + $newIcon + ' **A new thing.** [read more](' + $file + '?plain=1#L25-L27)'),
            ('- ' + $testIcon + ' **A test of it.** [read more](' + $file + '?plain=1#L29-L29)'),
            '', '### Fixed', '',
            ('- ' + $fixIcon + ' **A fixed thing.** [read more](' + $file + '?plain=1#L33-L33)'),
            '', '---', '', $legendText, '',
            ('The full changelog for this release: [CHANGELOG.md](' + $file + '#v1234---2026-10-03)')) -join "`n") + "`n"
    Assert-SelfTestEqual 'the body: preamble unwrapped, each headline with its own lines, the legend, the section' $expectedBody $made.Body
    Assert-SelfTestEqual 'the same, compared ordinally' $true ([string]::Equals($expectedBody, $made.Body, [StringComparison]::Ordinal))
    Assert-SelfTestEqual 'linked, three entries, two groups' 'linked 3 2' "$($made.Shape) $($made.Entries) $($made.Groups)"
    $stampedLines = (ConvertTo-LfText $stampedFixture) -split "`n"
    Assert-SelfTestEqual 'a range starts on its entry''s first line' ('- ' + $newIcon + ' **A new thing.**') $stampedLines[24]
    Assert-SelfTestEqual 'and ends on its last line with text, not the blank after it' '  over two lines.' $stampedLines[26]
    $tight = New-ReleaseBody -StampedText $stampedFixture -Version '1.2.3.4' -RepositoryUrl 'https://github.com/o/r' -Limit ($made.Body.Length - 1)
    Assert-SelfTestEqual 'a body over the limit drops every link and keeps the headlines' 'headlines False 3' "$($tight.Shape) $($tight.Body.Contains('[read more]')) $($tight.Entries)"
    Assert-SelfTestEqual 'and says how long the linked one would have been' $made.Body.Length $tight.LinkedLength
    $none = New-ReleaseBody -StampedText $fixture -Version '9.9.9.9' -RepositoryUrl 'https://github.com/o/r' -Limit 125000
    Assert-SelfTestEqual 'a version with no section is refused, not given an empty body' $true ((@($none.Problems) -join ' ').Contains("no '## v9.9.9.9 - ' section") -and $none.Body -eq '')
    Assert-SelfTestEqual 'the anchor GitHub gives a release heading' 'v310325---2026-08-15' (Get-GitHubAnchor 'v3.1.0.325 - 2026-08-15')
    Assert-SelfTestEqual 'and one with a code span, a link and emphasis' 'a-x-link-b' (Get-GitHubAnchor 'A `<x>` [link](u) *b*')
    Assert-SelfTestEqual 'released sections as the tag has them pass' $true ($null -eq (Test-ReleasedSectionsUnchanged -ChangelogText $fixture -TaggedText $fixture -Tag 'v1.0.0.1'))
    Assert-SelfTestEqual 'a new entry under Unreleased is no released section' $true ($null -eq (Test-ReleasedSectionsUnchanged -ChangelogText ($fixture.Replace('### Fixed', "### Fixed`n`n- $fixIcon **Another.**")) -TaggedText $fixture -Tag 'v1.0.0.1'))
    $rewritten = Test-ReleasedSectionsUnchanged -ChangelogText ($fixture.Replace('- Older, in the old shape.', '- Older, quietly reworded.')) -TaggedText $fixture -Tag 'v1.0.0.1'
    Assert-SelfTestEqual 'a released section rewritten is refused, by its heading' $true ([string]$rewritten).Contains("from '## v1.0.0.1 - 2026-01-01' on")
    Assert-SelfTestEqual 'and CRLF against LF is no rewrite' $true ($null -eq (Test-ReleasedSectionsUnchanged -ChangelogText ($fixture.Replace("`n", "`r`n")) -TaggedText $fixture -Tag 'v1.0.0.1'))

    Write-Host ''
    Write-Host '== publishing =='
    Assert-SelfTestEqual 'the repository from an https remote' 'SixFive7/OutlookAI' (Get-GitHubRepository 'https://github.com/SixFive7/OutlookAI.git')
    Assert-SelfTestEqual 'from an ssh remote' 'SixFive7/OutlookAI' (Get-GitHubRepository 'git@github.com:SixFive7/OutlookAI.git')
    Assert-SelfTestEqual 'without .git' 'SixFive7/OutlookAI' (Get-GitHubRepository 'https://github.com/SixFive7/OutlookAI')
    Assert-SelfTestEqual 'not GitHub is nothing' $true ($null -eq (Get-GitHubRepository 'https://example.com/a/b.git'))
    $v = Get-HeadVerdict -Head 'aaa' -RemoteTip 'aaa' -Publishing $true
    Assert-SelfTestEqual 'HEAD on origin/master may publish' $true ($null -eq $v.Problem -and $null -eq $v.Note)
    $v = Get-HeadVerdict -Head 'aaa' -RemoteTip 'bbb' -Publishing $true
    Assert-SelfTestEqual 'HEAD off origin/master may not publish' $true ([string]$v.Problem).Contains('fast-forward')
    $v = Get-HeadVerdict -Head 'aaa' -RemoteTip 'bbb' -Publishing $false
    Assert-SelfTestEqual 'but a dry run of it goes on, noted' $true ($null -eq $v.Problem -and ([string]$v.Note).Contains('dry run goes on'))
    $now = [datetime]'2026-10-03'
    Assert-SelfTestEqual 'a certificate valid for years passes quietly' $true ($null -eq (Get-CertificateVerdict ([datetime]'2031-03-24') $now).Problem -and $null -eq (Get-CertificateVerdict ([datetime]'2031-03-24') $now).Warning)
    Assert-SelfTestEqual 'one expiring within 30 days warns' $true ([string](Get-CertificateVerdict ([datetime]'2026-10-20') $now).Warning).Contains('expires in 17 day')
    Assert-SelfTestEqual 'an expired one refuses' $true ([string](Get-CertificateVerdict ([datetime]'2026-10-01') $now).Problem).Contains('EXPIRED')
    Assert-SelfTestEqual 'an installer at the cap passes' $true ($null -eq (Test-InstallerSize (50MB) 50))
    Assert-SelfTestEqual 'one byte over it refuses' $true ([string](Test-InstallerSize (50MB + 1) 50)).Contains('over the auto-updater')
    $signature = Get-InstallerSignatureType $RepoRoot
    Assert-SelfTestEqual 'the updater''s check compiles here, from its own source' $InstallerSignatureType ([string]$signature)
    $pin = '2578F7B869383572E751DD6B61B5374C55C6E995'
    Assert-SelfTestEqual 'it refuses this unsigned script, and so does the release' $true ([string](Get-SignatureVerdict ($signature::Refusal($PSCommandPath, $pin)) $true)).StartsWith('every installed copy would refuse this installer: Installer signature is invalid or missing (0x')
    Assert-SelfTestEqual 'it accepts WinVerifyTrust 0 and the self-signed key''s untrusted root, 0x800B0109' '|' (($signature::TrustRefusal(0)) + '|' + ($signature::TrustRefusal([int]-2146762487)))
    Assert-SelfTestEqual 'and refuses a bad digest, 0x80096010, in the words the update line shows' 'Installer signature is invalid or missing (0x80096010).' ($signature::TrustRefusal([int]-2146869232))
    Assert-SelfTestEqual 'it takes the pinned signer in either case, and refuses another' '|Installer was not signed by the expected OutlookAI certificate.' (($signature::SignerRefusal($pin.ToLowerInvariant(), $pin)) + '|' + ($signature::SignerRefusal(('A' * 40), $pin)))
    Assert-SelfTestEqual 'an installer every installed copy accepts, timestamped, passes' $true ($null -eq (Get-SignatureVerdict '' $true))
    Assert-SelfTestEqual 'no timestamp is refused' $true ([string](Get-SignatureVerdict '' $false)).Contains('no timestamp')
    $sign = Get-SignToolArgumentList -Thumbprint 'ABCDEF' -TimestampUrl 'http://ts' -File 'C:\r\.work\release\v1\OutlookAI-v1.exe'
    Assert-SelfTestEqual 'signtool signs by thumbprint, SHA-256, RFC 3161' 'sign /sha1 ABCDEF /fd SHA256 /tr http://ts /td SHA256 C:\r\.work\release\v1\OutlookAI-v1.exe' ($sign -join ' ')
    Assert-SelfTestEqual 'and never with /a' $false ($sign -contains '/a')
    Assert-SelfTestEqual 'a file with a space is quoted' '"C:\a b\x.exe"' (Get-SignToolArgumentList 'A' 'http://ts' 'C:\a b\x.exe')[-1]
    $gh = Get-GhReleaseArgumentList -Repository 'SixFive7/OutlookAI' -Tag 'v3.1.1.325' -Asset 'C:\r\OutlookAI-v3.1.1.325.exe' -Target ('a' * 40) -NotesFile 'C:\r\notes.md'
    Assert-SelfTestEqual 'gh release create, the tag, the asset' 'release create v3.1.1.325 C:\r\OutlookAI-v3.1.1.325.exe' (($gh[0..3]) -join ' ')
    Assert-SelfTestEqual 'targeting the stamp commit, in this repository' $true ((($gh -join ' ').Contains("--repo SixFive7/OutlookAI --target $('a' * 40)")))
    Assert-SelfTestEqual 'titled OutlookAI and the tag' 'OutlookAI v3.1.1.325' $gh[([array]::IndexOf($gh, '--title') + 1)]
    Assert-SelfTestEqual 'the pinned thumbprint is read from the project' '2578F7B869383572E751DD6B61B5374C55C6E995' (Get-PinnedThumbprint '<PropertyGroup><ManifestCertificateThumbprint>2578f7b869383572e751dd6b61b5374c55c6e995</ManifestCertificateThumbprint></PropertyGroup>')
    Assert-SelfTestEqual 'a project without one gives nothing' $true ($null -eq (Get-PinnedThumbprint '<Project />'))
    Assert-SelfTestEqual 'the build VM run directory is read from its log' 'C:\r\.work\build-vm-runs\20261003-1' (Get-TestRunDirectory @('[12:00:00] == Invoke-TestsOnBuildVm: run x ==', '[12:00:01]   results   C:\r\.work\build-vm-runs\20261003-1'))
    Assert-SelfTestEqual 'a log without one gives nothing' $true ($null -eq (Get-TestRunDirectory @('nothing')))
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('release-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        $now = [DateTime]'2027-01-02T10:20:30'
        $folder = Join-Path $scratch 'v1.2.3.4'
        Assert-SelfTestEqual 'the first run of a version makes its folder' '' (New-ReleaseDirectory -Path $folder -Now $now)
        [System.IO.File]::WriteAllText((Join-Path $folder 'release.json'), 'the first run')
        $aside = New-ReleaseDirectory -Path $folder -Now $now
        Assert-SelfTestEqual 'the next one keeps the record of the one before it, aside' "$folder-before-20270102-102030 the first run" "$aside $([System.IO.File]::ReadAllText((Join-Path $aside 'release.json')))"
        Assert-SelfTestEqual 'and starts with an empty folder' 0 @(Get-ChildItem -LiteralPath $folder -Force).Count
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue }

    Write-Host ''
    Write-Host '== what the release says of the tests =='
    $all = '{"runId":"20270102-101500-aaaaaaaaaaaa","verdict":"PASS","revision":{"sha":"aaaaaaaaaaaabbbbbbbbbbbbbbbbbbbbbbbbbbbb"},"suite":{"total":12,"passed":10,"failed":0,"skipped":2},"zonePass":{"suite":{"passed":3}},"selfTests":{"run":5}}' | ConvertFrom-Json
    $counts = Get-TestCounts $all
    Assert-SelfTestEqual 'the counts of a run' '10 3 5 2' ($counts.Values -join ' ')
    Assert-SelfTestEqual 'a run in which each part ran is no problem' $true ($null -eq (Get-EmptyCountProblem $counts))
    Assert-SelfTestEqual 'a passed run that left no record refuses, each part named' $true ([string](Get-EmptyCountProblem (Get-TestCounts $null))).Contains('no test of the suite and no test in the second time zone and no self-test ran')
    Assert-SelfTestEqual 'and so does one in which every test was skipped' $true ([string](Get-EmptyCountProblem (Get-TestCounts ('{"suite":{"total":12,"passed":0,"skipped":12},"zonePass":{"suite":{"passed":3}},"selfTests":{"run":5}}' | ConvertFrom-Json)))).Contains('and no test of the suite ran')
    Assert-SelfTestEqual 'with no earlier run there is nothing to compare' '10 in the suite, 3 in the second time zone, 5 self-tests, 2 skipped; no passed run of an earlier commit is kept to set beside it' (Get-TestCountWords $counts $null '')
    Assert-SelfTestEqual 'as many as before' '10 in the suite (was 10), 3 in the second time zone (was 3), 5 self-tests (was 5), 2 skipped (was 2); before: the last passed run of an earlier commit, cccccccccccc' (Get-TestCountWords $counts $counts ('c' * 40))
    $more = Get-TestCounts $all
    $more['selfTests'] = 6
    Assert-SelfTestEqual 'one self-test fewer is said first' $true (Get-TestCountWords $counts $more ('c' * 40)).StartsWith('FEWER THAN BEFORE: 10 in the suite (was 10)')
    Assert-SelfTestEqual 'no live run is said, not passed over' $true (Get-RunWords $null ('a' * 40) $null).StartsWith('NONE FOUND')
    $live = '{"runId":"20261231-125646-indexed-dddddddddddd","verdict":"FAIL","narrowed":false,"revision":{"sha":"dddddddddddddddddddddddddddddddddddddddd"},"suite":{"passed":340,"failed":4}}' | ConvertFrom-Json
    Assert-SelfTestEqual 'a live run of this commit' 'FAIL on 2026-12-31, 340 passed, 4 failed, of this commit' (Get-RunWords $live ('d' * 40) 0)
    Assert-SelfTestEqual 'one of another commit, with what changed since' 'FAIL on 2026-12-31, 340 passed, 4 failed, of dddddddddddd; 7 file(s) of the product or the live tests have changed since' (Get-RunWords $live ('a' * 40) 7)
    Assert-SelfTestEqual 'or that nothing did' $true (Get-RunWords $live ('a' * 40) 0).EndsWith('nothing it proves something about has changed since')
    Assert-SelfTestEqual 'or that git cannot say' $true (Get-RunWords $live ('a' * 40) $null).EndsWith('git cannot say how far it is from this one')
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('release-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        foreach ($run in @(
                @('a', '20261230-080000-indexed-dddddddddddd', '{"runId":"oldest","verdict":"PASS","narrowed":false}'),
                @('b', '20261231-080000-indexed-dddddddddddd', '{"runId":"wanted","verdict":"PASS","narrowed":false}'),
                @('a', '20261231-090000-indexed-dddddddddddd', '{"runId":"narrowed","verdict":"PASS","narrowed":true}'),
                @('a', '20261231-100000-unindexed-dddddddddddd', '{"runId":"other kind","verdict":"PASS","narrowed":false}'),
                @('a', '20261231-110000-indexed-dddddddddddd', 'not json'),
                @('a', '20261231-120000-indexed-dddddddddddd', $null))) {
            $folder = New-Item -ItemType Directory -Force -Path (Join-Path $scratch "$($run[0])\$($run[1])")
            if ($null -ne $run[2]) { [System.IO.File]::WriteAllText((Join-Path $folder.FullName 'summary.json'), $run[2]) }
        }
        $found = Find-NewestRun -Roots @((Join-Path $scratch 'a'), (Join-Path $scratch 'b'), (Join-Path $scratch 'none')) -Pattern '^\d{8}-\d{6}-indexed-' -Accept $WholeRunWithVerdict
        Assert-SelfTestEqual 'the newest whole run of a kind is taken, over every checkout, past one that went unfinished' 'wanted' $found.runId
        Assert-SelfTestEqual 'and no run of a kind is nothing' $true ($null -eq (Find-NewestRun -Roots @($scratch) -Pattern '^\d{8}-\d{6}-exchange-' -Accept $WholeRunWithVerdict))
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue }

    Write-Host ''
    Write-Host '== the wiring: what the release runs exists, read and never run =='
    $projectPath = Join-Path $RepoRoot 'OutlookAI.csproj'
    Assert-SelfTestEqual 'OutlookAI.csproj pins a thumbprint this script can read' $true ($null -ne (Get-PinnedThumbprint ([System.IO.File]::ReadAllText($projectPath))))
    $guards = @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot $GuardDirectory) -Filter $GuardPattern -File)
    Assert-SelfTestEqual "the guards: $ExpectedGuardCount under $GuardDirectory" $ExpectedGuardCount $guards.Count
    Assert-SelfTestEqual 'check-pinned-constants.ps1 is one of them' $true (@($guards | Where-Object { $_.Name -eq $PinnedConstantsGuard }).Count -eq 1)
    Assert-SelfTestEqual 'and it takes the certificate the release signs with' 'String' (Get-ScriptParameterType -Path (Join-Path $RepoRoot "$GuardDirectory\$PinnedConstantsGuard") -Name 'ExpectedSigningThumbprint')
    foreach ($rel in $StandInComparisons) {
        Assert-SelfTestEqual "$($rel.Replace('\', '/')) declares the switch -$CompareSwitch" 'SwitchParameter' (Get-ScriptParameterType -Path (Join-Path $RepoRoot $rel) -Name $CompareSwitch)
    }
    Assert-SelfTestEqual 'the build script takes the release certificate' 'String' (Get-ScriptParameterType -Path (Join-Path $RepoRoot $BuildScript) -Name 'ReleaseSigningThumbprint')
    Assert-SelfTestEqual 'the build VM runner takes a revision' 'String' (Get-ScriptParameterType -Path (Join-Path $RepoRoot $TestRunner) -Name 'Ref')
    Assert-SelfTestEqual 'step 7: the vulnerable-package check takes an output folder' 'String' (Get-ScriptParameterType -Path (Join-Path $RepoRoot $VulnerablePackagesScript) -Name 'OutDir')
    Assert-SelfTestEqual 'a parameter nobody declares is nothing' $true ($null -eq (Get-ScriptParameterType -Path (Join-Path $RepoRoot $BuildScript) -Name 'NoSuchParameter'))
    Write-Host '  SKIP the comparison with Visual Studio''s targets itself: it needs Visual Studio, so it runs in a release, on the workstation (AGENTS.md).'

    Write-Host ''
    Write-Host '== the wiring: this repository''s own CHANGELOG.md, held to the same rules =='
    $realText = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'CHANGELOG.md'))
    Assert-SelfTestEqual 'its legend is the approved palette, as a table' '' (@(Get-LegendProblems $realText) -join ' | ')
    $real = Test-UnreleasedSection $realText
    Assert-SelfTestEqual 'every Unreleased entry keeps the rules (-CheckChangelog lists any that do not)' '' (@($real.Problems) -join ' | ')
    if ($real.Entries -gt 0) {
        $realStamped = Set-ChangelogStamp $realText '0.0.0.0' '2000-01-01'
        $realBody = New-ReleaseBody -StampedText $realStamped -Version '0.0.0.0' -RepositoryUrl 'https://github.com/SixFive7/OutlookAI' -Limit $ReleaseBodyLimit
        Assert-SelfTestEqual "a body made from its $($real.Entries) entries is linked, within GitHub's limit" 'linked' $realBody.Shape
        $realLines = (ConvertTo-LfText $realStamped) -split "`n"
        $ranges = @([regex]::Matches($realBody.Body, '\?plain=1#L(\d+)-L(\d+)\)'))
        $astray = @($ranges | Where-Object { -not $realLines[[int]$_.Groups[1].Value - 1].StartsWith('- ') -or $realLines[[int]$_.Groups[2].Value - 1].Trim().Length -eq 0 })
        Assert-SelfTestEqual 'one range per entry, each from its entry''s first line to its last with text' "$($real.Entries) 0" "$($ranges.Count) $($astray.Count)"
    }
    else { Write-Host '  SKIP no entries under ## Unreleased, as right after a release - a release refuses that itself' }

    Write-Host ''
    Write-Host 'NOT COVERED HERE. Only a run on the workstation can settle these - its dry run does, all but the last:'
    Write-Host '  * that gh, git, signtool, the certificate and the build VM answer as assumed'
    Write-Host '  * that nuget.org answers step 7''s package check'
    Write-Host '  * that the build''s stand-ins match the targets of the Visual Studio installed there'
    Write-Host '  * that GitHub renders release-notes.md as written, and highlights each read-more range on github.com'
    Write-Host '  * that the push and gh release create succeed - which only -Execute does'
    return (Complete-SelfTest)
}

# =============================================================================================
# Starting programs.
# =============================================================================================
function Invoke-Git {
    param([Parameter(Mandatory = $true)] [string[]] $Arguments, [switch] $AllowFailure)
    $out = @(Invoke-NativeCommand { & git -C $RepoRoot @Arguments 2>&1 })
    $code = $LASTEXITCODE
    if ($code -ne 0 -and -not $AllowFailure) { throw "git $($Arguments -join ' ') failed (exit $code): $(($out | Out-String).Trim())" }
    return [pscustomobject]@{ ExitCode = $code; Lines = $out; Text = (($out | Out-String).Trim()) }
}

function Invoke-Gh {
    param([Parameter(Mandatory = $true)] [string[]] $Arguments)
    $out = @(Invoke-NativeCommand { & gh @Arguments 2>&1 })
    return [pscustomobject]@{ ExitCode = $LASTEXITCODE; Lines = $out; Text = (($out | Out-String).Trim()) }
}

# One file as a revision holds it, read as UTF-8, or $null when git cannot produce it. Not through
# Invoke-Git: a PowerShell pipe decodes a program's output in the console's code page, and the emoji in
# CHANGELOG.md would arrive garbled. Invoke-Logged gives git a file for its output, so the bytes land as git
# wrote them.
function Get-GitFileText {
    param([string] $Revision, [string] $Path, [string] $ScratchDirectory)
    New-Item -ItemType Directory -Force -Path $ScratchDirectory | Out-Null
    $stem = Join-Path $ScratchDirectory ('git-show-' + ($Revision -replace '[^A-Za-z0-9.]', '_'))
    $r = Invoke-Logged -FilePath 'git' -ArgumentList @('-C', (Format-Argument $RepoRoot), 'show', ($Revision + ':' + $Path)) -LogStem $stem -TimeoutMinutes 2
    if ($r.TimedOut -or $r.ExitCode -ne 0) { return $null }
    return [System.IO.File]::ReadAllText($r.Out, (New-Object System.Text.UTF8Encoding($false))).TrimStart([char]0xFEFF)
}

function Resolve-ShellExe([string] $Edition) {
    if ($Edition -eq 'Desktop') {
        $p = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if (Test-Path -LiteralPath $p) { return $p }
        throw 'REFUSING: Windows PowerShell 5.1 (powershell.exe) was not found, and the guards must pass under it.'
    }
    if ($PSVersionTable.PSEdition -eq 'Core') { return (Join-Path $PSHOME 'pwsh.exe') }
    $onPath = @(Get-Command pwsh.exe -CommandType Application -ErrorAction SilentlyContinue)
    if ($onPath.Count -gt 0) { return $onPath[0].Source }
    throw 'REFUSING: PowerShell 7 (pwsh.exe) was not found, and the guards must pass under it as well as under 5.1.'
}

function Resolve-SignTool {
    $root = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\bin'
    $found = @(Get-ChildItem -LiteralPath $root -Recurse -Filter 'signtool.exe' -File -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -match '\\x64\\' } | Sort-Object FullName -Descending)
    if ($found.Count -eq 0) { throw "REFUSING: signtool.exe (x64) was not found under $root - it comes with the Windows SDK, which Visual Studio installs." }
    return $found[0].FullName
}

# A child PowerShell running one script with -File, logged, judged by its exit code.
function Invoke-ScriptStep {
    param([string] $ShellExe, [string] $ScriptPath, [string[]] $ScriptArguments, [string] $LogStem, [int] $TimeoutMinutes = 20)
    $argList = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', (Format-Argument $ScriptPath)) + @($ScriptArguments)
    return Invoke-Logged -FilePath $ShellExe -ArgumentList $argList -LogStem $LogStem -TimeoutMinutes $TimeoutMinutes -WorkingDirectory $RepoRoot
}

# -CheckChangelog: step 3's checks on the working tree's CHANGELOG.md, its released sections against the
# newest release tag HEAD descends from, and the body the next release would get, written to a file.
# Version 0.0.0.0 stands in for the one a release derives: it changes the links' tag and no line range.
function Invoke-ChangelogCheck {
    $path = Join-Path $RepoRoot 'CHANGELOG.md'
    $text = [System.IO.File]::ReadAllText($path)
    $check = Test-UnreleasedSection $text
    $problems = @($check.Problems)
    Write-Host "Tools/Publish-Release.ps1 -CheckChangelog: $path"
    Write-Host "  $($check.Entries) entr(y/ies) under ## Unreleased"
    if ($check.Entries -eq 0) { Write-Host '  NOTE no entries: a release refuses until there are some. Right after a release that is expected.' }
    if ($check.Entries -gt 0 -and -not $check.Preamble) { Write-Host '  NOTE no preamble yet: a release with -Execute refuses until the section opens with one.' }
    $tag = Invoke-Git -Arguments @('describe', '--tags', '--abbrev=0', '--match', 'v*', 'HEAD') -AllowFailure
    if ($tag.ExitCode -eq 0 -and $tag.Text) {
        $tagged = Get-GitFileText -Revision $tag.Text -Path 'CHANGELOG.md' -ScratchDirectory (Join-Path $WorkRoot $ChangelogCheckDirectory)
        if ($null -eq $tagged) { $problems += "git could not read CHANGELOG.md at $($tag.Text)." }
        else {
            $moved = Test-ReleasedSectionsUnchanged -ChangelogText $text -TaggedText $tagged -Tag $tag.Text
            if ($moved) { $problems += $moved } else { Write-Host "  the released sections are exactly what $($tag.Text) carries" }
        }
    }
    else { Write-Host '  NOTE no release tag is reachable from HEAD, so the released sections were not compared with one.' }
    if ($check.Entries -gt 0 -and $problems.Count -eq 0) {
        $repository = $null
        $remoteUrl = Invoke-Git -Arguments @('remote', 'get-url', $Remote) -AllowFailure
        if ($remoteUrl.ExitCode -eq 0) { $repository = Get-GitHubRepository $remoteUrl.Text }
        if (-not $repository) { $repository = 'SixFive7/OutlookAI' }
        $version = '0.0.0.0'
        $stamped = Set-ChangelogStamp -ChangelogText $text -Version $version -Date (Get-Date -Format 'yyyy-MM-dd')
        $made = New-ReleaseBody -StampedText $stamped -Version $version -RepositoryUrl "https://github.com/$repository" -Limit $ReleaseBodyLimit
        $problems += @($made.Problems)
        if ($made.Body) {
            $problems += @(Get-UntypedCharacterProblems $made.Body 'The release body')
            $lengthVerdict = Get-NotesLengthVerdict -Notes $made.Body -Limit $ReleaseBodyLimit -Publishing $true
            if ($lengthVerdict.Problem) { $problems += $lengthVerdict.Problem }
            $directory = Join-Path $WorkRoot $ChangelogCheckDirectory
            New-Item -ItemType Directory -Force -Path $directory | Out-Null
            $bodyFile = Join-Path $directory 'release-body.md'
            [System.IO.File]::WriteAllText($bodyFile, $made.Body, (New-Object System.Text.UTF8Encoding($false)))
            Write-Host "  release body $($made.Shape.ToUpperInvariant()): $($made.Body.Length) characters of the $ReleaseBodyLimit GitHub accepts, $($made.Entries) entries in $($made.Groups) group(s) -> $bodyFile"
            Write-Host "  (v$version stands in for the version a release derives; no line range depends on it)"
        }
    }
    if ($problems.Count -gt 0) {
        Write-Host ''
        Write-Host "$($problems.Count) problem(s). AGENTS.md (Changelog) says what each rule is:"
        foreach ($p in $problems) { Write-Host "  $p" }
        return 1
    }
    Write-Host 'The changelog keeps every rule.'
    return 0
}

# =============================================================================================
# The run.
# =============================================================================================
if ($SelfTest) { exit (Invoke-SelfTest) }
if ($CheckChangelog) { exit (Invoke-ChangelogCheck) }

$bumpProblem = Test-VersionBumpText $VersionBump
if ($bumpProblem) { throw $bumpProblem }
if (Test-IsElevated) {
    throw 'REFUSING TO RUN ELEVATED. An elevated process can carry another account''s HKCU, and this build runs beside your own Outlook. Run it from an ordinary, unelevated shell.'
}
# From PowerShell's own folder: .NET would take the one the process started in.
$RepoRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RepoRoot)
$WorkRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WorkRoot)
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$started = Get-Date
$record = [ordered]@{ schema = 1; producedBy = 'Tools/Publish-Release.ps1'; mode = ''; started = $started.ToString('o') }
if ($Execute) { $record.mode = 'publish' } else { $record.mode = 'dry run' }

$modeText = 'DRY RUN - the whole release except publishing'
if ($Execute) { $modeText = 'PUBLISH' }
Say "== Tools/Publish-Release.ps1 - $modeText =="
Say "  repository $RepoRoot"

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 1. Preconditions =='
$dirty = Invoke-Git -Arguments @('status', '--porcelain')
if (@($dirty.Lines | Where-Object { $_ }).Count -gt 0) {
    throw "REFUSING: the working tree has uncommitted changes. The guards read the working tree and the build archives the commit, so they must be the same:`n$($dirty.Text)"
}
$head = (Invoke-Git -Arguments @('rev-parse', '--verify', 'HEAD^{commit}')).Text
$headSubject = (Invoke-Git -Arguments @('log', '-1', '--format=%s', $head)).Text
Say "  HEAD       $head - $headSubject"
$null = Invoke-Git -Arguments @('fetch', '--quiet', $Remote, $ReleaseBranch)
$remoteTip = (Invoke-Git -Arguments @('rev-parse', '--verify', "refs/remotes/$Remote/$ReleaseBranch^{commit}")).Text
Say "  $Remote/$ReleaseBranch $remoteTip"
$verdict = Get-HeadVerdict -Head $head -RemoteTip $remoteTip -Publishing ([bool]$Execute)
if ($verdict.Problem) { throw "REFUSING: $($verdict.Problem)" }
if ($verdict.Note) { Say "  NOTE $($verdict.Note)" }
$repository = Get-GitHubRepository (Invoke-Git -Arguments @('remote', 'get-url', $Remote)).Text
if (-not $repository) { throw "REFUSING: $Remote is not a GitHub repository, so there is nowhere to publish." }
$auth = Invoke-Gh -Arguments @('auth', 'status', '--hostname', 'github.com')
if ($auth.ExitCode -ne 0) { throw "REFUSING: gh is not logged in to github.com (gh auth status, exit $($auth.ExitCode)):`n$($auth.Text)" }
Say "  GitHub     $repository, gh logged in"
$record.head = $head
$record.remoteTip = $remoteTip
$record.repository = $repository

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 2. Version =='
$latest = Invoke-Gh -Arguments @('release', 'view', '--repo', $repository, '--json', 'tagName', '-q', '.tagName')
if ($latest.ExitCode -ne 0) {
    # Only "there is no release yet" may count as 0.0.0: a network failure read that way would release
    # 0.0.1.<n>.
    if ($latest.Text -match 'release not found') { $latestTag = '' }
    else { throw "REFUSING: gh could not read the latest release (exit $($latest.ExitCode)): $($latest.Text)" }
}
else { $latestTag = $latest.Text }
$currentBase = Get-BaseVersionFromTag $latestTag
$base = Get-NextBaseVersion -Current $currentBase -Bump $VersionBump
$count = [int](Invoke-Git -Arguments @('rev-list', '--count', $head)).Text
$version = Get-FullVersion -Base $base -CommitCount $count
$tag = "v$version"
Say "  latest release $latestTag; $currentBase + $VersionBump = $base; HEAD is commit $count, the stamp commit $($count + 1)"
Say "  VERSION    $version"
$tagOnRemote = Invoke-Git -Arguments @('ls-remote', '--tags', $Remote, "refs/tags/$tag")
if ($tagOnRemote.Text) { throw "REFUSING: the tag $tag already exists on $Remote." }
$existing = Invoke-Gh -Arguments @('release', 'view', $tag, '--repo', $repository, '--json', 'tagName')
if ($existing.ExitCode -eq 0) { throw "REFUSING: a release $tag already exists on GitHub." }
$record.latestRelease = $latestTag
$record.versionBump = $VersionBump
$record.version = $version

$outDir = Join-Path $WorkRoot $tag
$earlierRun = New-ReleaseDirectory -Path $outDir -Now $started
$logDir = New-Item -ItemType Directory -Force -Path (Join-Path $outDir 'logs')
Say "  output     $outDir"
if ($earlierRun) { Say "  an earlier run of $version stands in $earlierRun now" }

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 3. Release notes =='
$changelogPath = Join-Path $RepoRoot 'CHANGELOG.md'
$changelogBytes = [System.IO.File]::ReadAllBytes($changelogPath)
$changelogHasBom = ($changelogBytes.Length -ge 3 -and $changelogBytes[0] -eq 0xEF -and $changelogBytes[1] -eq 0xBB -and $changelogBytes[2] -eq 0xBF)
$changelogText = [System.IO.File]::ReadAllText($changelogPath)

# Empty means no entries: a section with nothing but group headings, or only a preamble, is a changelog
# nobody wrote.
$check = Test-UnreleasedSection $changelogText
if ($check.Entries -eq 0) { throw "REFUSING: no entries under '## Unreleased' in CHANGELOG.md. Add release notes before creating a release." }
if (@($check.Problems).Count -gt 0) {
    throw ("REFUSING: CHANGELOG.md breaks the changelog's rules (AGENTS.md, Changelog) in $(@($check.Problems).Count) place(s); pwsh -File Tools/Publish-Release.ps1 -CheckChangelog lists them without a release:`n  " + (@($check.Problems) -join "`n  "))
}
Say "  $($check.Entries) entr(y/ies) under ## Unreleased, every one an icon from the legend, a one-sentence headline and its detail, in Keep a Changelog's groups and order"
$preambleVerdict = Get-PreambleVerdict -Preamble $check.Preamble -Publishing ([bool]$Execute)
if ($preambleVerdict.Problem) { throw "REFUSING: $($preambleVerdict.Problem)" }
if ($preambleVerdict.Note) { Say "  NOTE $($preambleVerdict.Note)" }
if ($latestTag) {
    $null = Invoke-Git -Arguments @('fetch', '--quiet', '--no-tags', $Remote, "+refs/tags/${latestTag}:refs/tags/${latestTag}")
    $taggedChangelog = Get-GitFileText -Revision "refs/tags/$latestTag" -Path 'CHANGELOG.md' -ScratchDirectory $logDir
    if ($null -eq $taggedChangelog) { throw "REFUSING: git could not read CHANGELOG.md at $latestTag, the latest release, so nothing shows its released sections are unchanged." }
    $moved = Test-ReleasedSectionsUnchanged -ChangelogText $changelogText -TaggedText $taggedChangelog -Tag $latestTag
    if ($moved) { throw "REFUSING: $moved" }
    Say "  the released sections are exactly what $latestTag carries"
}
else { Say '  no release yet, so no released section to hold unchanged' }
# The stamped text is worked out here, and step 11 commits this very text: every line range in the body is
# a line of the stamped file, and true of no other. The date is the day this step runs, also when the run
# ends after midnight.
$date = Get-Date -Format 'yyyy-MM-dd'
$stampedText = Set-ChangelogStamp -ChangelogText $changelogText -Version $version -Date $date
if ($null -eq $stampedText) { throw "CHANGELOG.md has no '## Unreleased' heading at the start of a line to stamp." }
$made = New-ReleaseBody -StampedText $stampedText -Version $version -RepositoryUrl "https://github.com/$repository" -Limit $ReleaseBodyLimit
if (@($made.Problems).Count -gt 0) { throw ("REFUSING: the release body cannot be made:`n  " + (@($made.Problems) -join "`n  ")) }
$untyped = @(Get-UntypedCharacterProblems $made.Body 'The release body')
if ($untyped.Count -gt 0) { throw ('REFUSING: ' + ($untyped -join ' ')) }
$notesFile = Join-Path $outDir 'release-notes.md'
[System.IO.File]::WriteAllText($notesFile, $made.Body, (New-Object System.Text.UTF8Encoding($false)))
if ($made.Shape -eq 'linked') {
    Say "  release body LINKED: $($made.Body.Length) characters of the $ReleaseBodyLimit GitHub accepts; $($made.Entries) entries in $($made.Groups) group(s), each its headline and its lines in CHANGELOG.md at $tag -> $notesFile"
}
else {
    Say "  NOTE the linked body would be $($made.LinkedLength) characters, over the $ReleaseBodyLimit GitHub accepts, so this one is HEADLINES ONLY: $($made.Body.Length) characters, $($made.Entries) entries, no per-entry links - the footer's link to the section is the only way into the detail -> $notesFile"
}
$notesVerdict = Get-NotesLengthVerdict -Notes $made.Body -Limit $ReleaseBodyLimit -Publishing ([bool]$Execute)
if ($notesVerdict.Problem) { throw "REFUSING: $($notesVerdict.Problem)" }
if ($notesVerdict.Note) { Say "  NOTE $($notesVerdict.Note)" }

$record.releaseBody = [ordered]@{ shape = $made.Shape; characters = $made.Body.Length; linkedCharacters = $made.LinkedLength; limit = $ReleaseBodyLimit; entries = $made.Entries; groups = $made.Groups; preamble = [bool]$check.Preamble }

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 4. The signing certificate =='
$thumb = Get-PinnedThumbprint ([System.IO.File]::ReadAllText((Join-Path $RepoRoot 'OutlookAI.csproj')))
if (-not $thumb) { throw 'REFUSING: OutlookAI.csproj pins no ManifestCertificateThumbprint this script can read.' }
$cert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$thumb" -ErrorAction SilentlyContinue
if (-not $cert) { throw "REFUSING: the release certificate $thumb, which OutlookAI.csproj and the updater pin, is not in Cert:\CurrentUser\My." }
if (-not $cert.HasPrivateKey) { throw "REFUSING: Cert:\CurrentUser\My\$thumb has no private key on this machine, so it cannot sign." }
$certVerdict = Get-CertificateVerdict -NotAfter $cert.NotAfter -Now (Get-Date)
if ($certVerdict.Problem) { throw "REFUSING: $($certVerdict.Problem)" }
if ($certVerdict.Warning) { Say "  WARNING $($certVerdict.Warning)" }
Say "  $thumb  $($cert.Subject), private key here, valid $($certVerdict.Days) more day(s), until $($cert.NotAfter.ToString('yyyy-MM-dd'))"
$record.signingThumbprint = $thumb

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 5. Guards, under PowerShell 7 and Windows PowerShell 5.1 =='
$pwshExe = Resolve-ShellExe 'Core'
$desktopExe = Resolve-ShellExe 'Desktop'
$guards = @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot $GuardDirectory) -Filter $GuardPattern -File | Sort-Object Name)
if ($guards.Count -ne $ExpectedGuardCount) { throw "REFUSING: found $($guards.Count) guard(s) under $GuardDirectory, expected $ExpectedGuardCount - a guard that went missing proves nothing." }
$guardResults = @()
foreach ($shell in @(@{ Name = 'pwsh'; Exe = $pwshExe }, @{ Name = 'powershell'; Exe = $desktopExe })) {
    foreach ($g in $guards) {
        $r = Invoke-ScriptStep -ShellExe $shell.Exe -ScriptPath $g.FullName -ScriptArguments @() -LogStem (Join-Path $logDir "guard-$($g.BaseName)-$($shell.Name)")
        $guardResults += [ordered]@{ guard = $g.Name; shell = $shell.Name; exitCode = $r.ExitCode }
        if ($r.TimedOut -or $r.ExitCode -ne 0) {
            Show-LogTail $r.Out 25
            throw "REFUSING: $($g.Name) failed under $($shell.Name) (exit $($r.ExitCode)). Log: $($r.Out)"
        }
        Say "  OK  $($g.Name) under $($shell.Name)"
    }
}
$r = Invoke-ScriptStep -ShellExe $pwshExe -ScriptPath (Join-Path $RepoRoot "$GuardDirectory\$PinnedConstantsGuard") -ScriptArguments @('-ExpectedSigningThumbprint', $thumb) -LogStem (Join-Path $logDir 'guard-pinned-constants-certificate')
if ($r.TimedOut -or $r.ExitCode -ne 0) {
    Show-LogTail $r.Out 25
    throw "REFUSING: $PinnedConstantsGuard -ExpectedSigningThumbprint $thumb failed (exit $($r.ExitCode)): the certificate that would sign is not the one the updater pins."
}
Say "  OK  $PinnedConstantsGuard -ExpectedSigningThumbprint $thumb"
$record.guards = $guardResults

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 6. The build''s stand-ins against Visual Studio''s real VSTO targets =='
$standInResults = @()
foreach ($rel in $StandInComparisons) {
    $name = [System.IO.Path]::GetFileNameWithoutExtension($rel)
    $r = Invoke-ScriptStep -ShellExe $pwshExe -ScriptPath (Join-Path $RepoRoot $rel) -ScriptArguments @("-$CompareSwitch") -LogStem (Join-Path $logDir "stand-ins-$name")
    $summary = @(Get-Content -LiteralPath $r.Out -ErrorAction SilentlyContinue | Where-Object { $_ -match 'assertion\(s\) across' })
    $standInResults += [ordered]@{ script = $rel.Replace('\', '/'); exitCode = $r.ExitCode; summary = ($summary -join ' ') }
    if ($r.TimedOut -or $r.ExitCode -ne 0) {
        Show-LogTail $r.Out 25
        throw "REFUSING TO RELEASE: $($rel.Replace('\', '/')) -$CompareSwitch failed (exit $($r.ExitCode)). The stand-ins that keep a build from registering the add-in in this Outlook no longer match Visual Studio's targets. Log: $($r.Out)"
    }
    Say "  OK  $($rel.Replace('\', '/')) -$CompareSwitch : $($summary -join ' ')"
}
$record.standIns = $standInResults

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 7. Security: known-vulnerable packages =='
$vulnDir = Join-Path $outDir 'vulnerable-packages'
$r = Invoke-ScriptStep -ShellExe $pwshExe -ScriptPath (Join-Path $RepoRoot $VulnerablePackagesScript) -ScriptArguments @('-OutDir', (Format-Argument $vulnDir)) -LogStem (Join-Path $logDir 'vulnerable-packages') -TimeoutMinutes 30
$record.vulnerablePackages = [ordered]@{ exitCode = $r.ExitCode; timedOut = $r.TimedOut; summary = (Join-Path $vulnDir 'summary.txt') }
if ($r.TimedOut -or $r.ExitCode -ne 0) {
    Show-LogTail $r.Out 25
    throw "REFUSING TO RELEASE: $($VulnerablePackagesScript.Replace('\', '/')) exit $($r.ExitCode) (timed out: $($r.TimedOut)) - 1 a NuGet package with a known vulnerability or a security release of .NET after the pinned one, 3 not checked, 4 refused. Log: $($r.Out)"
}
Say '  OK  no known vulnerability in any NuGet package of the MCP server''s projects (nuget.org''s advisories)'

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 8. Build (Testbed/host/Publish-AddInPayload.ps1, the release build) =='
$vsto = $VstoRuntimePath
if (-not $vsto) {
    foreach ($c in @((Join-Path $RepoRoot '.work\media\vstor_redist.exe'), (Join-Path $RepoRoot 'Redist\vstor_redist.exe'))) {
        if (Test-Path -LiteralPath $c) { $vsto = $c; break }
    }
}
if (-not $vsto -or -not (Test-Path -LiteralPath $vsto)) {
    throw 'REFUSING: the VSTO runtime redistributable is not staged - not at .work\media\vstor_redist.exe, not at Redist\vstor_redist.exe. Testbed/MEDIA.md says where it comes from; pass -VstoRuntimePath if it is elsewhere.'
}
$registerAi = $RegisterAiPath
if (-not $registerAi) { $registerAi = Join-Path $RepoRoot '.work\media\RegisterAI.exe' }
if (-not (Test-Path -LiteralPath $registerAi)) {
    throw "REFUSING: RegisterAI is not staged at $registerAi. Testbed/MEDIA.md says where it comes from; pass -RegisterAiPath if it is elsewhere."
}
$buildDir = Join-Path $outDir 'build'
$buildArgs = @('-RepoRoot', (Format-Argument $RepoRoot), '-Ref', $head, '-Version', $version, '-OutDir', (Format-Argument $buildDir),
    '-ReleaseSigningThumbprint', $thumb, '-VstoRuntimePath', (Format-Argument $vsto), '-RegisterAiPath', (Format-Argument $registerAi))
Say "  $($BuildScript.Replace('\', '/')) $($buildArgs -join ' ')"
$r = Invoke-ScriptStep -ShellExe $pwshExe -ScriptPath (Join-Path $RepoRoot $BuildScript) -ScriptArguments $buildArgs -LogStem (Join-Path $logDir 'build') -TimeoutMinutes 60
if ($r.TimedOut -or $r.ExitCode -ne 0) {
    Show-LogTail $r.Out 40
    throw "REFUSING: the release build failed (exit $($r.ExitCode), timed out: $($r.TimedOut)). Log: $($r.Out)"
}
foreach ($l in @(Get-Content -LiteralPath $r.Out | Where-Object { $_ -match 'UNCHANGED|WARN|stamped|carries|OutlookAI\.(McpServer|ComHost)\.exe|payload|RELEASE BUILD DONE|sha256' })) { Write-Host "      | $l" }
$unsigned = Join-Path $buildDir "installer\OutlookAI-$tag.exe"
if (-not (Test-Path -LiteralPath $unsigned)) { throw "The build reported success but left no installer at $unsigned." }

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 9. Sign the installer, read the signature back, hold it to the cap =='
$installer = Join-Path $outDir "OutlookAI-$tag.exe"
Copy-Item -LiteralPath $unsigned -Destination $installer -Force
$signtool = Resolve-SignTool
Say "  signtool   $signtool"
$signed = $false
$usedServer = $null
foreach ($ts in $TimestampServers) {
    $r = Invoke-Logged -FilePath $signtool -ArgumentList (Get-SignToolArgumentList -Thumbprint $thumb -TimestampUrl $ts -File $installer) -LogStem (Join-Path $logDir 'signtool') -TimeoutMinutes 5
    if (-not $r.TimedOut -and $r.ExitCode -eq 0) { $signed = $true; $usedServer = $ts; break }
    Show-LogTail $r.Out 10
    Show-LogTail $r.Err 10
    Say "  timestamp server $ts failed (exit $($r.ExitCode)); trying the next"
    Start-Sleep -Seconds 5
}
if (-not $signed) { throw 'REFUSING: signing failed with every timestamp server.' }
$signature = Get-InstallerSignatureType $RepoRoot
$sig = Get-AuthenticodeSignature -LiteralPath $installer
$signatureProblem = Get-SignatureVerdict -UpdaterRefusal ($signature::Refusal($installer, $thumb)) -Timestamped ($null -ne $sig.TimeStamperCertificate)
if ($signatureProblem) { throw "REFUSING: $signatureProblem" }
$trust = $signature::WinVerifyTrustFile($installer)
$signer = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 ([System.Security.Cryptography.X509Certificates.X509Certificate]::CreateFromSignedFile($installer))
$installerItem = Get-Item -LiteralPath $installer
$sizeProblem = Test-InstallerSize -Bytes $installerItem.Length -CapMB $InstallerCapMB
if ($sizeProblem) { throw "REFUSING: $sizeProblem" }
$installerHash = (Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash
Say "  $installer"
Say "  signed by $($signer.Subject) ($thumb), timestamped by $($sig.TimeStamperCertificate.Subject) via $usedServer"
Say ("  WinVerifyTrust 0x{0:X8}, the result the shipped updater accepts, and the signer it pins" -f $trust)
Say "  $([math]::Round($installerItem.Length / 1MB, 2)) MB of the $InstallerCapMB MB cap; sha256 $installerHash"
$record.installer = [ordered]@{ file = $installer; bytes = $installerItem.Length; sha256 = $installerHash; signer = $signer.Subject; winVerifyTrust = ('0x{0:X8}' -f $trust); timestampServer = $usedServer }

# ---------------------------------------------------------------------------------------------
Say ''
Say "== 10. Tests: the non-live suite and every self-test of $($head.Substring(0, 12)), on the build VM =="
$r = Invoke-ScriptStep -ShellExe $pwshExe -ScriptPath (Join-Path $RepoRoot $TestRunner) -ScriptArguments @($head) -LogStem (Join-Path $logDir 'build-vm') -TimeoutMinutes $TestTimeoutMinutes
$runDir = Get-TestRunDirectory @(Get-Content -LiteralPath $r.Out -ErrorAction SilentlyContinue)
$record.tests = [ordered]@{ exitCode = $r.ExitCode; timedOut = $r.TimedOut; runDirectory = $runDir }
if ($runDir -and (Test-Path -LiteralPath (Join-Path $runDir 'summary.txt'))) {
    foreach ($l in (Get-Content -LiteralPath (Join-Path $runDir 'summary.txt'))) { Write-Host "      | $l" }
}
else { Show-LogTail $r.Out 25 }
if ($r.TimedOut -or $r.ExitCode -ne 0) {
    throw "REFUSING TO RELEASE: the build VM's verdict on $head is exit $($r.ExitCode) (timed out: $($r.TimedOut)) - 1 a failure, 2 does not build, 3 not tested, 4 refused. Log: $($r.Out)"
}
Say '  exit 0: the whole non-live suite and every self-test passed'
$said = $null
if ($runDir -and (Test-Path -LiteralPath (Join-Path $runDir 'summary.json'))) { $said = [System.IO.File]::ReadAllText((Join-Path $runDir 'summary.json')) | ConvertFrom-Json }
$counts = Get-TestCounts $said
$emptyProblem = Get-EmptyCountProblem $counts
if ($emptyProblem) { throw "REFUSING TO RELEASE: $emptyProblem" }
# What follows is said, and refuses nothing.
$runRoots = @(Get-RunRoots -Repo $RepoRoot)
$before = Find-NewestRun -Roots $runRoots -Pattern '^\d{8}-\d{6}-[0-9a-f]{12}' -Accept {
    param($Said)
    return $Said.verdict -ceq 'PASS' -and $Said.filter -ceq 'Category!=Live' -and [int]$Said.selfTests.run -gt 0 -and $Said.revision.sha -cne $head -and
    (Invoke-Git -Arguments @('merge-base', '--is-ancestor', [string]$Said.revision.sha, $head) -AllowFailure).ExitCode -eq 0
}
$beforeCounts = $null
if ($null -ne $before) { $beforeCounts = Get-TestCounts $before }
$record.testCounts = [ordered]@{ now = $counts; before = $beforeCounts; beforeCommit = [string]$before.revision.sha; says = (Get-TestCountWords $counts $beforeCounts ([string]$before.revision.sha)) }
$testWords = @("tests           $($record.testCounts.says)")
$record.liveTests = [ordered]@{}
$rehearsalRoots = @($runRoots | ForEach-Object { Join-Path (Split-Path -Parent $_) 'release-rehearsals' } | Sort-Object -Unique)
foreach ($kind in @('indexed', 'unindexed', 'exchange', 'rehearsal')) {
    if ($kind -eq 'rehearsal') { $run = Find-NewestRun -Roots $rehearsalRoots -Pattern '^\d{8}-\d{6}-' -Accept $WholeRunWithVerdict }
    else { $run = Find-NewestRun -Roots $runRoots -Pattern "^\d{8}-\d{6}-$kind-" -Accept $WholeRunWithVerdict }
    $changed = $null
    if ($null -ne $run -and $run.revision.sha) {
        $diff = Invoke-Git -Arguments (@('diff', '--name-only', '--no-renames', [string]$run.revision.sha, $head, '--', '.') + @($NotProvenLive | ForEach-Object { ":(exclude)$_" })) -AllowFailure
        if ($diff.ExitCode -eq 0) { $changed = @($diff.Lines | Where-Object { $_ }).Count }
    }
    $words = Get-RunWords $run $head $changed
    $facts = [ordered]@{ says = $words; verdict = [string]$run.verdict; commit = [string]$run.revision.sha; filesChangedSince = $changed; folder = [string]$run.results }
    if ($kind -eq 'rehearsal') { $record.rehearsal = $facts; $testWords += "the rehearsal   $words" }
    else { $record.liveTests[$kind] = $facts; $testWords += "live, $($kind.PadRight(9)) $words" }
}
foreach ($l in $testWords) { Say "  $l" }

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 11. The stamp commit - made, not pushed =='
# $stampedText and $date are step 3's, because the release body was made from that very text.
$stampedPath = Join-Path $outDir 'CHANGELOG.stamped.md'
[System.IO.File]::WriteAllText($stampedPath, $stampedText, (New-Object System.Text.UTF8Encoding($changelogHasBom)))
$blob = (Invoke-Git -Arguments @('hash-object', '-w', '--path=CHANGELOG.md', $stampedPath)).Text
$entry = (Invoke-Git -Arguments @('ls-tree', $head, 'CHANGELOG.md')).Text
if ($entry -notmatch '^(?<mode>\d{6}) blob ') { throw "CHANGELOG.md is not a file in $head - ls-tree said '$entry'." }
$changelogMode = $Matches['mode']
$indexFile = Join-Path $outDir 'stamp.index'
$previousIndex = $env:GIT_INDEX_FILE
try {
    # A private index, so that the repository's own index, working tree and branches stay untouched.
    $env:GIT_INDEX_FILE = $indexFile
    $null = Invoke-Git -Arguments @('read-tree', $head)
    $null = Invoke-Git -Arguments @('update-index', '--cacheinfo', "$changelogMode,$blob,CHANGELOG.md")
    $tree = (Invoke-Git -Arguments @('write-tree')).Text
}
finally {
    $env:GIT_INDEX_FILE = $previousIndex
    if (Test-Path -LiteralPath $indexFile) { Remove-Item -LiteralPath $indexFile -Force }
}
$stampCommit = (Invoke-Git -Arguments @('commit-tree', $tree, '-p', $head, '-m', "Release $tag")).Text
$diffProblem = Test-StampDiff -NumstatLines @((Invoke-Git -Arguments @('diff', '--numstat', $head, $stampCommit)).Lines)
if ($diffProblem) { throw "REFUSING: $diffProblem" }
# Read back: the release body's line ranges were computed from $stampedText and are true of no other text.
$committedChangelog = Get-GitFileText -Revision $stampCommit -Path 'CHANGELOG.md' -ScratchDirectory $logDir
if ($null -eq $committedChangelog -or -not [string]::Equals((ConvertTo-LfText $committedChangelog), (ConvertTo-LfText $stampedText), [StringComparison]::Ordinal)) {
    throw "REFUSING: CHANGELOG.md in the stamp commit $stampCommit is not the text the release body's line ranges were computed from."
}
Say "  $stampCommit  Release $tag"
Say "  parent $head; CHANGELOG.md +2 lines (## v$version - $date), nothing else - read back, and the release body's line ranges are its lines"
$record.stampCommit = $stampCommit

$pushArgs = @('push', $Remote, "${stampCommit}:refs/heads/$ReleaseBranch")
$ghArgs = Get-GhReleaseArgumentList -Repository $repository -Tag $tag -Asset $installer -Target $stampCommit -NotesFile $notesFile
$recordPath = Join-Path $outDir 'release.json'

if (-not $Execute) {
    $record.finished = (Get-Date).ToString('o')
    $record.published = $false
    Set-Content -LiteralPath $recordPath -Value ($record | ConvertTo-Json -Depth 6) -Encoding UTF8
    Say ''
    Say "DRY RUN COMPLETE in $([int]((Get-Date) - $started).TotalMinutes) minute(s). Steps 1-11 ran for real; nothing was published. -Execute would now run:"
    Say "  git $($pushArgs -join ' ')"
    Say "  gh $($ghArgs -join ' ')"
    Say "  and fast-forward a local $ReleaseBranch that sits on $($head.Substring(0, 12))."
    foreach ($l in $testWords) { Say "  $l" }
    Say "  Record: $recordPath"
    exit 0
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== 12. PUBLISH =='
$null = Invoke-Git -Arguments @('fetch', '--quiet', $Remote, $ReleaseBranch)
$remoteNow = (Invoke-Git -Arguments @('rev-parse', '--verify', "refs/remotes/$Remote/$ReleaseBranch^{commit}")).Text
if ($remoteNow -ne $head) { throw "REFUSING: $Remote/$ReleaseBranch moved to $remoteNow while the release was built from $head. Nothing was published; run the release again." }
$push = Invoke-Git -Arguments $pushArgs -AllowFailure
if ($push.ExitCode -ne 0) { throw "REFUSING: the push of the stamp commit was rejected (exit $($push.ExitCode)); nothing was released:`n$($push.Text)" }
Say "  pushed $stampCommit to $Remote/$ReleaseBranch"
$create = Invoke-Gh -Arguments $ghArgs
if ($create.ExitCode -ne 0) {
    throw "The stamp commit is on $Remote/$ReleaseBranch but gh release create failed (exit $($create.ExitCode)):`n$($create.Text)`nRetry exactly this - the commit and the installer are both still right:`n  gh $($ghArgs -join ' ')"
}
Say "  $($create.Text)"
$view = Invoke-Gh -Arguments @('release', 'view', $tag, '--repo', $repository, '--json', 'tagName,assets')
if ($view.ExitCode -ne 0) { throw "gh release view $tag failed after the release was created (exit $($view.ExitCode)): $($view.Text)" }
$published = $view.Text | ConvertFrom-Json
$asset = @($published.assets | Where-Object { $_.name -eq [System.IO.Path]::GetFileName($installer) })
if ($asset.Count -ne 1 -or [long]$asset[0].size -ne $installerItem.Length) { throw "The release $tag exists, but its asset is not the $($installerItem.Length)-byte installer: $($view.Text)" }
Say "  $tag published with $($asset[0].name), $($asset[0].size) bytes"
$branch = (Invoke-Git -Arguments @('rev-parse', '--abbrev-ref', 'HEAD')).Text
if ($branch -eq $ReleaseBranch) {
    $null = Invoke-Git -Arguments @('merge', '--ff-only', '--quiet', $stampCommit)
    Say "  local $ReleaseBranch fast-forwarded to the stamp commit"
}
else { Say "  HEAD is on '$branch', not ${ReleaseBranch}: run 'git pull --rebase' on $ReleaseBranch before continuing work there." }
$record.finished = (Get-Date).ToString('o')
$record.published = $true
Set-Content -LiteralPath $recordPath -Value ($record | ConvertTo-Json -Depth 6) -Encoding UTF8
Say ''
Say "RELEASED $tag in $([int]((Get-Date) - $started).TotalMinutes) minute(s). Record: $recordPath"
foreach ($l in $testWords) { Say "  $l" }
exit 0
