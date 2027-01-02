# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Publish-Release.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions. Nothing is released, and no network is asked.
#>

# The type of a script's parameter, read from its param() block by the parser without running the script.
# It proves that a step can be started where the step itself cannot run. $null when the script does not parse or
# declares no such parameter.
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

# $ScriptPath is the script it tests. Returns 0 when every check held.
function Invoke-SelfTest([string] $ScriptPath) {
    Start-SelfTest

    Write-Host "Tools/Publish-Release.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    Write-Host ''
    Write-Host '== the version bump =='
    Assert-SelfTestEqual 'a patch bump is accepted' $true ($null -eq (Test-VersionBumpText '0.0.1'))
    Assert-SelfTestEqual 'a major bump is accepted' $true ($null -eq (Test-VersionBumpText '1.0.0'))
    Assert-SelfTestEqual 'no bump is refused' $true ([string](Test-VersionBumpText '')).Contains('required')
    foreach ($nothing in @('0.0.0', '00.0.0', '0.00.0', '0.0.00')) {
        Assert-SelfTestEqual "$nothing is refused" $true ([string](Test-VersionBumpText $nothing)).Contains('at least the patch')
    }
    Assert-SelfTestEqual 'two parts are refused' $true ([string](Test-VersionBumpText '0.1')).Contains('major.minor.patch')
    Assert-SelfTestEqual 'four parts are refused' $true ([string](Test-VersionBumpText '0.0.1.0')).Contains('major.minor.patch')
    Assert-SelfTestEqual 'a v prefix is refused' $true ([string](Test-VersionBumpText 'v0.0.1')).Contains('major.minor.patch')

    Write-Host ''
    Write-Host '== the version =='
    Assert-SelfTestEqual 'the base of the latest tag' '3.1.0' (Get-BaseVersionFromTag 'v3.1.0.325')
    Assert-SelfTestEqual 'a tag without the v' '2.3.4' (Get-BaseVersionFromTag '2.3.4.145')
    foreach ($odd in @('', 'nightly', 'v3.1.0', 'v3.1.0.325-beta')) {
        Assert-SelfTestEqual "'$odd' says no version, which the release refuses" $true ($null -eq (Get-BaseVersionFromTag $odd))
    }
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
    Assert-SelfTestEqual 'no date or number is written as another country writes it' '' ([System.Globalization.CultureInfo]::CurrentCulture.Name)
    # A body is right when every headline and the link to the whole section stand in it and it is within the
    # limit; a linked one has one range per entry besides, from the entry's first line to its last with text,
    # and one that leaves the links out has none. '' when it is right.
    function Get-BodyMismatch($Made, [string] $StampedText, [string] $Version, [int] $Entries, [int] $Limit) {
        $lines = (ConvertTo-LfText $StampedText) -split "`n"
        $section = Read-ChangelogSection $StampedText ('^## v' + [regex]::Escape($Version) + ' - ')
        $missing = @($section.Entries | Where-Object { -not $Made.Body.Contains((Split-ChangelogEntry (Join-ChangelogEntry $_)).Headline) })
        $ranges = @([regex]::Matches($Made.Body, '\?plain=1#L(\d+)-L(\d+)\)'))
        $astray = @($ranges | Where-Object { -not $lines[[int]$_.Groups[1].Value - 1].StartsWith('- ') -or $lines[[int]$_.Groups[2].Value - 1].Trim().Length -eq 0 })
        $wanted = $(if ($Made.Shape -ceq 'linked') { $Entries } else { 0 })
        if (@($section.Entries).Count -ne $Entries -or $missing.Count -gt 0) { return "$($missing.Count) of $Entries headlines missing" }
        if ($ranges.Count -ne $wanted -or $astray.Count -gt 0) { return "$($ranges.Count) ranges in a $($Made.Shape) body of $Entries entries, $($astray.Count) astray" }
        if (-not $Made.Body.Contains('/CHANGELOG.md#')) { return 'no link to the whole section' }
        if ($Made.Body.Length -gt $Limit) { return "$($Made.Body.Length) characters, over $Limit" }
        return ''
    }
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
        "- $testIcon **A test of it.**", '  Its one line.', '',
        '### Fixed', '', "- $fixIcon **A fixed thing.**", '  What was wrong.', '',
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
        @('a detail that opens with its headline', "- $fixIcon **A fixed thing.**", "- $fixIcon **The packer's own asset list no longer disagrees.**`n  The packer's own asset list no longer disagrees, because it is written once.", 'the headline said twice'),
        @('a headline with nothing under it', "`n  What was wrong.", '', 'a headline with no detail under it'),
        @('a detail that starts on the headline''s line', "**A fixed thing.**`n  What was wrong.", "**A fixed thing.** What was`n  wrong.", 'does not stand alone on the entry''s first line'),
        @('a line of a detail indented by three spaces', '  over two lines.', '   over two lines.', 'CHANGELOG.md:25: a line of a detail is indented by two spaces'),
        @('a line of a detail that Markdown reads as a list', '  over two lines.', '  - over two lines.', 'CHANGELOG.md:25: Markdown reads the start of this line'),
        @('as a numbered list', '  over two lines.', '  2. over two lines.', 'Markdown reads the start of this line'),
        @('as a heading', '  over two lines.', '  # over two lines.', 'Markdown reads the start of this line'),
        @('as a quote', '  over two lines.', '  >over two lines.', 'Markdown reads the start of this line'),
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
    Assert-SelfTestEqual 'nor a line of a detail that starts with a switch: no list starts without a space' '' (@((Test-UnreleasedSection ($fixture.Replace('  over two lines.', '  -Execute is over two lines.'))).Problems) -join ' | ')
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
            ('- ' + $testIcon + ' **A test of it.** [read more](' + $file + '?plain=1#L29-L30)'),
            '', '### Fixed', '',
            ('- ' + $fixIcon + ' **A fixed thing.** [read more](' + $file + '?plain=1#L34-L35)'),
            '', '---', '', $legendText, '',
            ('The full changelog for this release: [CHANGELOG.md](' + $file + '#v1234---2026-10-03)')) -join "`n") + "`n"
    Assert-SelfTestEqual 'the body: preamble unwrapped, each headline with its own lines, the legend, the section' $expectedBody $made.Body
    Assert-SelfTestEqual 'the same, compared ordinally' $true ([string]::Equals($expectedBody, $made.Body, [StringComparison]::Ordinal))
    Assert-SelfTestEqual 'linked, three entries, two groups' 'linked 3 2' "$($made.Shape) $($made.Entries) $($made.Groups)"
    $stampedLines = (ConvertTo-LfText $stampedFixture) -split "`n"
    Assert-SelfTestEqual 'a range starts on its entry''s first line' ('- ' + $newIcon + ' **A new thing.**') $stampedLines[24]
    Assert-SelfTestEqual 'and ends on its last line with text, not the blank after it' '  over two lines.' $stampedLines[26]
    Assert-SelfTestEqual 'and right by its shape' '' (Get-BodyMismatch $made $stampedFixture '1.2.3.4' 3 125000)
    $tight = New-ReleaseBody -StampedText $stampedFixture -Version '1.2.3.4' -RepositoryUrl 'https://github.com/o/r' -Limit ($made.Body.Length - 1)
    Assert-SelfTestEqual 'a body over the limit drops every link and keeps the headlines' 'headlines False 3' "$($tight.Shape) $($tight.Body.Contains('[read more]')) $($tight.Entries)"
    Assert-SelfTestEqual 'right by its shape too' '' (Get-BodyMismatch $tight $stampedFixture '1.2.3.4' 3 ($made.Body.Length - 1))
    Assert-SelfTestEqual 'and says how long the linked one would have been' $made.Body.Length $tight.LinkedLength
    $none = New-ReleaseBody -StampedText $fixture -Version '9.9.9.9' -RepositoryUrl 'https://github.com/o/r' -Limit 125000
    Assert-SelfTestEqual 'a version with no section is refused, not given an empty body' $true ((@($none.Problems) -join ' ').Contains("no '## v9.9.9.9 - ' section") -and $none.Body -eq '')
    Assert-SelfTestEqual 'the link to a whole section ends in the anchor GitHub gives its heading' $true ((New-ReleaseBody -StampedText (Set-ChangelogStamp $fixture '3.1.0.325' '2026-08-15') -Version '3.1.0.325' -RepositoryUrl 'https://github.com/o/r' -Limit 125000).Body.Contains('/blob/v3.1.0.325/CHANGELOG.md#v310325---2026-08-15)'))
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
    Assert-SelfTestEqual 'an installer at the cap passes' $true ($null -eq (Test-InstallerSize ($InstallerCapMB * 1MB) $InstallerCapMB))
    Assert-SelfTestEqual 'one byte over it refuses' $true ([string](Test-InstallerSize ($InstallerCapMB * 1MB + 1) $InstallerCapMB)).Contains('over the auto-updater')
    $signature = Get-InstallerSignatureType $RepoRoot
    Assert-SelfTestEqual 'the updater''s check compiles here, from its own source' $InstallerSignatureType ([string]$signature)
    $pin = '2578F7B869383572E751DD6B61B5374C55C6E995'
    Assert-SelfTestEqual 'it refuses this unsigned script, and so does the release' $true ([string](Get-SignatureVerdict ($signature::Refusal($ScriptPath, $pin)) $true)).StartsWith('every installed copy would refuse this installer: Installer signature is invalid or missing (0x')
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
    # The words PowerShell reads in a printed command, which has to be what the script would have run.
    $hard = @('gh', 'release', 'create', 'v1', 'C:\it''s a $(folder)\a;b.exe', '--target', ('a' * 40), '--title', 'OutlookAI v1', '', 'a"b', '@x', '{y}', 'a,b')
    $errors = $null
    $printed = @([System.Management.Automation.PSParser]::Tokenize((Format-Command $hard), [ref]$errors))
    Assert-SelfTestEqual 'a printed command pasted into PowerShell is the command, word for word' ($hard -join '|') (@($printed | ForEach-Object { $_.Content }) -join '|')
    Assert-SelfTestEqual 'and plain words stay as they are' 'git push origin abc:refs/heads/master' (Format-Command @('git', 'push', 'origin', 'abc:refs/heads/master'))
    $buildList = Get-BuildArgumentList -Root 'C:\r' -Commit 'abc' -Version '1.2.3.4' -OutDir 'C:\r\o' -Thumbprint 'AB'
    Assert-SelfTestEqual 'the build finds the staged media itself when nobody names them' '-RepoRoot C:\r -Ref abc -Version 1.2.3.4 -OutDir C:\r\o -ReleaseSigningThumbprint AB' ($buildList -join ' ')
    $buildList = Get-BuildArgumentList -Root 'C:\r' -Commit 'abc' -Version '1.2.3.4' -OutDir 'C:\r\o' -Thumbprint 'AB' -VstoRuntime 'media\v.exe' -RegisterAi 'C:\m\r.exe'
    Assert-SelfTestEqual 'media somebody names are named to it in full, because it runs in another folder' "-VstoRuntimePath $(Format-Argument (Join-Path (Get-Location -PSProvider FileSystem).ProviderPath 'media\v.exe')) -RegisterAiPath C:\m\r.exe" (($buildList | Select-Object -Last 4) -join ' ')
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
        $held = Lock-RunFolder $folder
        try { Assert-SelfTestThrows 'while a run still goes, a second one of its version refuses' { New-ReleaseDirectory -Path $folder -Now $now.AddMinutes(1) } 'another run of this version still goes' }
        finally { $held.Dispose() }
        Assert-SelfTestEqual 'and leaves its folder where it is' $true (Test-Path -LiteralPath (Join-Path $folder $RunLockName))
        $released = [ordered]@{ version = '1.2.3.4' }
        $recordFile = Join-Path $folder 'release.json'
        Save-ReleaseRecord $released $recordFile $false 'the stamp commit is pushed'
        $said = [System.IO.File]::ReadAllText($recordFile) | ConvertFrom-Json
        Assert-SelfTestEqual 'the record of a release that stopped after the push says so' '1.2.3.4 False the stamp commit is pushed' "$($said.version) $($said.published) $($said.publication)"
        Save-ReleaseRecord $released $recordFile $true 'the release is made'
        $said = [System.IO.File]::ReadAllText($recordFile) | ConvertFrom-Json
        Assert-SelfTestEqual 'and the next step writes over it' '1.2.3.4 True the release is made' "$($said.version) $($said.published) $($said.publication)"
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue }
    # Which steps of publishing leave a record, in their order: the script's own text, because nothing is published here.
    $publishing = [System.IO.File]::ReadAllText($ScriptPath)
    $publishing = $publishing.Substring($publishing.IndexOf("Say '== 12. PUBLISH =='"))
    $steps = @([regex]::Matches($publishing, '(?m)^(Save-ReleaseRecord \$record \$recordPath \$(?:true|false)|\$push = |\$create = |\$view = )') | ForEach-Object { $_.Value.Trim() -replace '^Save-ReleaseRecord .*\$', 'record ' })
    Assert-SelfTestEqual 'the release holds the lock of its folder from the moment it has one' $true ([System.IO.File]::ReadAllText($ScriptPath) -match '(?m)^\$earlierRun = New-ReleaseDirectory .*\n(?:#.*\n)*\$releaseLock = Lock-RunFolder \$outDir\r?$')
    Assert-SelfTestEqual 'a record before the push, after it, after the release is made and after it is read back' 'record false, $push =, record false, $create =, record true, $view =, record true' ($steps -join ', ')

    Write-Host ''
    Write-Host '== what the release says of the tests =='
    $all = '{"runId":"20270102-101500-aaaaaaaaaaaa","verdict":"PASS","revision":{"sha":"aaaaaaaaaaaabbbbbbbbbbbbbbbbbbbbbbbbbbbb"},"suite":{"total":10,"passed":10,"failed":0,"skipped":0},"zonePass":{"suite":{"passed":3}},"selfTests":{"run":5}}' | ConvertFrom-Json
    $counts = Get-TestCounts $all
    Assert-SelfTestEqual 'the counts of a run' '10 3 5' ($counts.Values -join ' ')
    Assert-SelfTestEqual 'a run in which each part ran is no problem' $true ($null -eq (Get-EmptyCountProblem $counts))
    Assert-SelfTestEqual 'a passed run that left no record refuses, each part named' $true ([string](Get-EmptyCountProblem (Get-TestCounts $null))).Contains('no test of the suite and no test in the second time zone and no self-test ran')
    Assert-SelfTestEqual 'and so does one in which one part had nothing to run' $true ([string](Get-EmptyCountProblem (Get-TestCounts ('{"suite":{"total":0,"passed":0,"skipped":0},"zonePass":{"suite":{"passed":3}},"selfTests":{"run":5}}' | ConvertFrom-Json)))).Contains('and no test of the suite ran')
    Assert-SelfTestEqual 'with no earlier run there is nothing to compare' '10 in the suite, 3 in the second time zone, 5 self-tests; no passed run of an earlier commit is kept to set beside it' (Get-TestCountWords $counts $null '')
    Assert-SelfTestEqual 'as many as before' '10 in the suite (was 10), 3 in the second time zone (was 3), 5 self-tests (was 5); before: the last passed run of an earlier commit, cccccccccccc' (Get-TestCountWords $counts $counts ('c' * 40))
    $more = Get-TestCounts $all
    $more['selfTests'] = 6
    Assert-SelfTestEqual 'one self-test fewer is said first' $true (Get-TestCountWords $counts $more ('c' * 40)).StartsWith('FEWER THAN BEFORE: 10 in the suite (was 10)')
    Assert-SelfTestEqual 'no live run is said, not passed over' $true (Get-RunWords $null ('a' * 40) $null).StartsWith('NONE FOUND')
    $live = '{"runId":"20261231-125646-indexed-dddddddddddd","verdict":"FAIL","narrowed":false,"revision":{"sha":"dddddddddddddddddddddddddddddddddddddddd"},"suite":{"passed":340,"failed":4}}' | ConvertFrom-Json
    Assert-SelfTestEqual 'a live run of this commit' 'FAIL on 2026-12-31, 340 passed, 4 failed, of this commit' (Get-RunWords $live ('d' * 40) 0)
    Assert-SelfTestEqual 'one of another commit, with what changed since' 'FAIL on 2026-12-31, 340 passed, 4 failed, of dddddddddddd; 7 file(s) of the product or the live tests have changed since' (Get-RunWords $live ('a' * 40) 7)
    Assert-SelfTestEqual 'or that nothing did' $true (Get-RunWords $live ('a' * 40) 0).EndsWith('no file of the product or the live tests has changed since')
    Assert-SelfTestEqual 'or that git cannot say' $true (Get-RunWords $live ('a' * 40) $null).EndsWith('git cannot say how far it is from this one')
    Assert-SelfTestEqual 'a file that a shipped project compiles from another folder is one of them' '' (@(Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'McpServer') -Filter '*.csproj' -Recurse -File | Where-Object { $_.FullName -notmatch '\\(bin|obj|OutlookAI\.(McpServer\.Tests|RemediationTools|AuditLogStress))\\' } | ForEach-Object {
                $projectFolder = $_.DirectoryName
                [regex]::Matches([System.IO.File]::ReadAllText($_.FullName), 'Include="(\.\.[^"]+\.cs)"') | ForEach-Object {
                    $linked = [System.IO.Path]::GetFullPath((Join-Path $projectFolder $_.Groups[1].Value)).Substring($RepoRoot.TrimEnd('\').Length + 1).Replace('\', '/')
                    if (@($NotProvenLive | Where-Object { $linked -like $_ -or $linked -like "$_/*" }).Count -gt 0) { $linked }
                }
            }) -join ', ')
    Assert-SelfTestEqual 'where the rehearsals of every checkout are, one without a live run included' 'C:\r\.work\release-rehearsals|C:\r\.claude\worktrees\a b\.work\release-rehearsals' (@(Get-RehearsalRoots @('worktree C:/r', 'HEAD abc', 'branch refs/heads/master', '', 'worktree C:/r/.claude/worktrees/a b', 'HEAD abc', 'detached', '')) -join '|')
    foreach ($case in @(@('a whole passed run counts as the one before', 'False', 'True'), @('one of some self-tests does not', 'True', 'False'), @('nor one that does not say', '', 'False'))) {
        $one = [pscustomobject]@{ verdict = 'PASS'; filter = 'Category!=Live'; selfTests = [pscustomobject]@{ run = 5; narrowed = $(if ($case[1]) { [bool]::Parse($case[1]) } else { $null }) } }
        Assert-SelfTestEqual $case[0] $case[2] ([string](& $WholePassedRun $one))
    }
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
        # Either shape is a release's: the links go when the body would be over GitHub's limit.
        $realStamped = Set-ChangelogStamp $realText '0.0.0.0' '2000-01-01'
        $realBody = New-ReleaseBody -StampedText $realStamped -Version '0.0.0.0' -RepositoryUrl 'https://github.com/SixFive7/OutlookAI' -Limit $ReleaseBodyLimit
        Assert-SelfTestEqual "a body made from its $($real.Entries) entries is right ($($realBody.Shape))" '' (Get-BodyMismatch $realBody $realStamped '0.0.0.0' $real.Entries $ReleaseBodyLimit)
        $realTight = New-ReleaseBody -StampedText $realStamped -Version '0.0.0.0' -RepositoryUrl 'https://github.com/SixFive7/OutlookAI' -Limit ($realBody.LinkedLength - 1)
        Assert-SelfTestEqual 'and so is one that has to leave its links out' 'headlines ' "$($realTight.Shape) $(Get-BodyMismatch $realTight $realStamped '0.0.0.0' $real.Entries ($realBody.LinkedLength - 1))"
    }
    else { Write-Host '  SKIP no entries under ## Unreleased, as right after a release - a release refuses that itself' }

    Write-Host ''
    Write-Host 'NOT COVERED HERE. A dry run on the workstation settles the first three, and only a published release the last two:'
    Write-Host '  * that gh, git, signtool, the certificate and the build VM answer as assumed'
    Write-Host '  * that nuget.org answers step 7''s package check'
    Write-Host '  * that the build''s stand-ins match the targets of the Visual Studio installed there'
    Write-Host '  * that GitHub renders release-notes.md as written, and highlights each read-more range on github.com'
    Write-Host '  * that the push and gh release create succeed - which only -Execute does'
    return (Complete-SelfTest)
}
