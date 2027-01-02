# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of New-LiveTestSettings.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions on made-up values, the committed template and testbed.json. Writes only a scratch
    directory under .work\ and removes it again. No guest, no COM, no registry.
#>

# Returns 0 when every check held.
function Invoke-SelfTest {
    Start-SelfTest

    # Assertions compare with -ceq and search with String.Contains, never with -like: a bracket in a -like
    # pattern is a character class, and such an assertion passes for the wrong reason.

    function Test-Refused {
        param([string] $What, $Message, [string] $Needle)
        # Case ignored for the needle only: some needles are paths, and Windows reports a path in the
        # case it is stored in, not the case it was typed in.
        $refused = ($null -ne $Message -and ([string]$Message).StartsWith('REFUSING') -and
            ([string]$Message).IndexOf($Needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
        if (-not $refused -and $null -ne $Message) { Write-Host ("       (message was: {0})" -f $Message) }
        Assert-SelfTestTrue $What $refused
    }

    # $Count is how many problems the change gives in all, so that a rule that fires where it should not is seen too.
    # 0 leaves the number open.
    function Test-HasProblem {
        param([string] $What, [string[]] $Problems, [string] $Needle, [int] $Count = 0)
        $hit = @($Problems | Where-Object { $_.Contains($Needle) }).Count -gt 0 -and ($Count -eq 0 -or @($Problems).Count -eq $Count)
        if (-not $hit) { Write-Host ("       ({0} problem(s): {1})" -f @($Problems).Count, ($Problems -join ' | ')) }
        Assert-SelfTestEqual $What $true $hit
    }

    $repoFull = [System.IO.Path]::GetFullPath($RepoRoot).TrimEnd('\')
    $vm = 'OutlookAI-Synthetic'

    # The made-up guest is a committed file, which T1/LiveTestSettingsTemplateTests renders the template with too.
    $guestPath = Join-Path $repoFull 'Testbed\live-test-settings.synthetic.json'
    if (-not (Test-Path -LiteralPath $guestPath)) { throw "the synthetic guest's values are missing: $guestPath" }
    $guestText = [System.IO.File]::ReadAllText($guestPath)
    $conventionText = '{ "assigned": [ { "corpusId": "vm-synthetic", "guest": "OutlookAI-Synthetic", "indexed": true, "seed": 4242, "anchor": "2026-08-01", "itemCount": 1000, "minimumItemCount": 1000 }, { "corpusId": "vm-other", "guest": "OutlookAI-Other", "indexed": false, "seed": null, "anchor": null, "itemCount": null }, { "corpusId": "vm-unknown", "guest": "OutlookAI-Unknown", "seed": null, "anchor": null, "itemCount": null } ], "populations": { "assigned": [ { "corpusId": "hub-synthetic", "guest": "OutlookAI-Synthetic", "population": "hub", "seed": 8181 }, { "corpusId": "bystander-synthetic", "guest": "OutlookAI-Synthetic", "population": "bystander", "seed": 8282 }, { "corpusId": "hub-other", "guest": "OutlookAI-Other", "population": "hub", "seed": 8181 }, { "corpusId": "hub-unknown", "guest": "OutlookAI-Unknown", "population": "hub", "seed": 8181 }, { "corpusId": "hub-twice-a", "guest": "OutlookAI-Twice", "population": "hub", "seed": 1 }, { "corpusId": "hub-twice-b", "guest": "OutlookAI-Twice", "population": "hub", "seed": 2 } ] } }'
    $convention = ConvertFrom-JsonText -Text $conventionText -What 'the synthetic convention'
    $assigned = $convention.assigned
    $populations = $convention.populations.assigned

    function New-Guest { return (ConvertFrom-JsonText -Text $guestText -What 'the synthetic guest') }

    Write-Host 'New-LiveTestSettings self-test. No guest, no COM, no registry; the only thing written is a'
    Write-Host 'scratch directory under .work\, removed at the end.'

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== the live-fixtures refusal, on the text alone =='
    $real = Join-Path $repoFull 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'
    Test-Refused 'the settings file''s own path is refused' (Get-OutputPathProblem -Path $real) 'inside a directory called live-fixtures'
    Test-Refused 'and the refusal says nothing was read or written' (Get-OutputPathProblem -Path $real) 'Nothing was read and nothing was written'
    Test-Refused 'forward slashes are refused' (Get-OutputPathProblem -Path ($real -replace '\\', '/')) 'inside a directory called live-fixtures'
    Test-Refused 'upper case is refused' (Get-OutputPathProblem -Path ($real -replace 'live-fixtures', 'LIVE-FIXTURES')) 'inside a directory called live-fixtures'
    Test-Refused 'a .. walk back into it is refused' (Get-OutputPathProblem -Path (Join-Path $repoFull '.work\..\McpServer\OutlookAI.McpServer.Tests\live-fixtures\x.json')) 'inside a directory called live-fixtures'
    Test-Refused 'a trailing dot on the directory is refused' (Get-OutputPathProblem -Path ($real -replace 'live-fixtures', 'live-fixtures.')) 'inside a directory called live-fixtures'
    Test-Refused 'a trailing space on the directory is refused' (Get-OutputPathProblem -Path ($real -replace 'live-fixtures', 'live-fixtures ')) 'inside a directory called live-fixtures'
    Test-Refused 'a subdirectory of it is refused' (Get-OutputPathProblem -Path (Join-Path $repoFull 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\sub\x.json')) 'inside a directory called live-fixtures'
    Test-Refused 'a live-fixtures directory anywhere is refused, not only under McpServer' (Get-OutputPathProblem -Path 'C:\elsewhere\live-fixtures\x.json') 'inside a directory called live-fixtures'
    Test-Refused 'an admin-share spelling is refused before any network access' (Get-OutputPathProblem -Path ('\\localhost\C$' + $real.Substring(2))) 'inside a directory called live-fixtures'
    Test-Refused 'a stream suffix on the directory is refused' (Get-OutputPathProblem -Path (Join-Path $repoFull 'McpServer\OutlookAI.McpServer.Tests\live-fixtures:x')) 'REFUSING'
    Test-Refused 'a \\?\ spelling is refused' (Get-OutputPathProblem -Path ('\\?\' + $real)) 'REFUSING'
    Test-Refused 'a registry path is refused' (Get-OutputPathProblem -Path 'HKCU:\Software\OutlookAI\x.json') 'not a file-system path'
    Test-Refused 'an empty path is refused' (Get-OutputPathProblem -Path ' ') 'no output path'

    $scratchRoot = Join-Path $repoFull '.work'
    if (-not [System.IO.Directory]::Exists($scratchRoot)) { [void][System.IO.Directory]::CreateDirectory($scratchRoot) }
    Push-Location -LiteralPath $scratchRoot
    try {
        Test-Refused 'a relative .. path is resolved from where you stand, and refused' (Get-OutputPathProblem -Path '..\McpServer\OutlookAI.McpServer.Tests\live-fixtures\x.json') 'inside a directory called live-fixtures'
    }
    finally { Pop-Location }

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== where a file may land =='
    $default = Join-Path $repoFull '.work\live-test-settings\OutlookAI-Indexed\live-test-settings.json'
    Assert-SelfTestEqual 'the default under .work\ is allowed' $null (Get-OutputPathProblem -Path $default)
    Test-Refused 'a tracked directory of this working tree is refused' (Get-OutputPathProblem -Path (Join-Path $repoFull 'Testbed\live-test-settings.json')) 'outside that tree''s gitignored scratch'
    Test-Refused 'the repository root is refused' (Get-OutputPathProblem -Path (Join-Path $repoFull 'rendered.json')) 'gitignored scratch'
    Test-Refused 'a path naming a directory is refused' (Get-OutputPathProblem -Path ($scratchRoot + '\')) 'names a directory'
    $outside = [System.IO.Path]::Combine([System.IO.Path]::GetPathRoot($repoFull), 'new-live-test-settings-selftest-' + [guid]::NewGuid().ToString('N'), 'x.json')
    Assert-SelfTestEqual 'a path outside every working tree is allowed (nothing there is created)' $null (Get-OutputPathProblem -Path $outside)

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== links, short names and existing files - on a synthetic directory in .work\ =='
    $sandbox = Join-Path $scratchRoot ('new-live-test-settings-selftest-' + [guid]::NewGuid().ToString('N'))
    $fixtures = Join-Path $sandbox 'live-fixtures'
    $junction = Join-Path $sandbox 'through-a-junction'
    try {
        [void][System.IO.Directory]::CreateDirectory($fixtures)
        [void](New-Item -ItemType Junction -Path $junction -Target $fixtures)
        Test-Refused 'a junction into a live-fixtures directory is refused' (Get-OutputPathProblem -Path (Join-Path $junction 'x.json')) 'really is'
        Test-Refused 'and the refusal names the directory it really leads to' (Get-OutputPathProblem -Path (Join-Path $junction 'x.json')) $fixtures
        Test-Refused 'a path that does not exist yet, below the junction, is refused too' (Get-OutputPathProblem -Path (Join-Path $junction 'new\deeper\x.json')) 'really is'

        $short = [OutlookAI.Testbed.LiveSettingsPathProbe]::ShortPath($fixtures)
        if ($null -ne $short -and -not ($short -split '\\' | Where-Object { $_ -ieq 'live-fixtures' })) {
            # Either layer may catch this one: .NET Core's GetFullPath expands a short name itself, so on
            # PowerShell 7 the text check refuses it; on Windows PowerShell only the final-path check can.
            Test-Refused 'an 8.3 short name for it is refused' (Get-OutputPathProblem -Path (Join-Path $short 'x.json')) 'inside a directory called live-fixtures'
        }
        else {
            Write-Host '  SKIP an 8.3 short name for it - this volume keeps no short name for that directory, so there is none to try.'
        }

        $plain = Join-Path $sandbox 'plain'
        [void][System.IO.Directory]::CreateDirectory($plain)
        Assert-SelfTestEqual 'an ordinary directory in scratch is allowed' $null (Get-OutputPathProblem -Path (Join-Path $plain 'x.json'))
        $canonical = Get-CanonicalPath -FullPath (Join-Path $plain 'x.json')
        Assert-SelfTestEqual 'and Windows reports it where it is' $true ([string]::Equals($canonical, (Join-Path $plain 'x.json'), [System.StringComparison]::OrdinalIgnoreCase))

        $existing = Join-Path $plain 'existing.json'
        [System.IO.File]::WriteAllText($existing, '{}')
        Assert-SelfTestEqual 'an earlier render inside a working tree may be replaced' $null (Get-OverwriteProblem -FullPath $existing -InsideWorkTree $true -Force $false)
        Test-Refused 'an existing file outside every working tree needs -Force' (Get-OverwriteProblem -FullPath $existing -InsideWorkTree $false -Force $false) '-Force'
        Assert-SelfTestEqual 'and -Force allows it' $null (Get-OverwriteProblem -FullPath $existing -InsideWorkTree $false -Force $true)
        Test-Refused 'a directory in the way is refused' (Get-OverwriteProblem -FullPath $plain -InsideWorkTree $true -Force $true) 'a directory is already there'

        $second = Join-Path $plain 'second-name.json'
        [void](New-Item -ItemType HardLink -Path $second -Target $existing)
        Assert-SelfTestEqual 'Windows counts two names for a hard-linked file' '2' ([string][OutlookAI.Testbed.LiveSettingsPathProbe]::LinkCount($existing))
        Test-Refused 'a hard link at the destination is refused even with -Force' (Get-OverwriteProblem -FullPath $second -InsideWorkTree $true -Force $true) 'hard links'

        $written = Join-Path $plain 'written.json'
        Write-RenderedFile -FullPath $written -Text "{`n}`n"
        Assert-SelfTestEqual 'a new file is written' "{`n}`n" ([System.IO.File]::ReadAllText($written))
        Write-RenderedFile -FullPath $written -Text "{ `"a`": 1 }`n"
        Assert-SelfTestEqual 'and replaced through the rename' "{ `"a`": 1 }`n" ([System.IO.File]::ReadAllText($written))
        Assert-SelfTestEqual 'with no temporary file left behind' 0 ([System.IO.Directory]::GetFiles($plain, '*.tmp').Count)
        $threw = $false
        try { Write-RenderedFile -FullPath $written -Text ('{ "a": "caf' + [char]0x00E9 + '" }') } catch { $threw = $true }
        Assert-SelfTestEqual 'text that is not pure ASCII is never written' $true $threw
        Assert-SelfTestEqual 'and the file it would have replaced is untouched' "{ `"a`": 1 }`n" ([System.IO.File]::ReadAllText($written))
    }
    finally {
        # The junction first, as a link: removing it recursively could follow it.
        if ([System.IO.Directory]::Exists($junction)) { [System.IO.Directory]::Delete($junction, $false) }
        if ([System.IO.Directory]::Exists($sandbox)) { Remove-Item -LiteralPath $sandbox -Recurse -Force }
    }
    Assert-SelfTestEqual 'the scratch directory is gone again' $false ([System.IO.Directory]::Exists($sandbox))

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== the committed template =='
    $templateFile = $TemplatePath
    if (-not $templateFile) { $templateFile = Join-Path $repoFull 'Testbed\live-test-settings.template.json' }
    $template = ConvertFrom-JsonText -Text (Read-TextFile $templateFile 'The template') -What 'the template'
    $shape = Get-TemplateFields -Template $template
    Assert-SelfTestEqual 'every value in it is the token for its own path' '' ($shape.Problems -join ' | ')
    Assert-SelfTestEqual 'it names exactly the fields this script has rules for' '' ((Get-TemplateDriftProblems -Fields $shape.Fields) -join ' | ')
    Assert-SelfTestEqual 'in order' 'machineProfile,testHubStoreDisplayName,hubPopulationManifestPath,expectedStoreDisplayNames,indexedStoreDisplayNames,expectedDelegateStoreDisplayNames,bystanderStoreDisplayNames,probeTerm,subjectOnlyProbe.storeDisplayName,subjectOnlyProbe.folderPath,subjectOnlyProbe.subjectTerm,subjectOnlyProbe.senderFragment,corpus.storeDisplayName,corpus.manifestPath,corpus.corpusId,corpus.seed,corpus.anchorUtc,corpus.itemCount,corpus.windowDays,mailSink.submitHost,mailSink.submitPort,mailSink.retrieveHost,mailSink.retrievePort,mailSink.connectTimeoutMs' ((@($shape.Fields | ForEach-Object { $_.Path })) -join ',')

    $bad = ConvertFrom-JsonText -Text '{ "machineProfile": "Portable", "corpus": { "seed": "{{corpus.itemCount}}", "deep": { "x": "{{corpus.deep.x}}" } } }' -What 'a bad template'
    $badShape = Get-TemplateFields -Template $bad
    Test-HasProblem 'a literal value in a template is refused' $badShape.Problems "'machineProfile' is not the token"
    Test-HasProblem 'a token in the wrong slot is refused' $badShape.Problems "'corpus.seed' is not the token"
    Test-HasProblem 'a block inside a block is refused' $badShape.Problems 'nests a block inside a block'
    Test-HasProblem 'and a template that lost a field is noticed' (Get-TemplateDriftProblems -Fields $badShape.Fields) "has no 'testHubStoreDisplayName'"

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== matching a guest''s values against the template =='
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest (New-Guest) -Where 'the synthetic guest'
    Assert-SelfTestEqual 'a complete guest has no problems' '' ($resolved.Problems -join ' | ')
    Assert-SelfTestEqual 'and no block left out' 0 $resolved.Omitted.Count
    Assert-SelfTestEqual 'and every field has a value' 24 $resolved.ByPath.Count

    $guest = New-Guest
    $guest.testHubStoreDisplayName = '<FILL: from the guest>'
    $guest.expectedStoreDisplayNames = @('hub@render.invalid', '<FILL: more>')
    $guest.corpus.seed = '<FILL: an integer>'
    $guest.mailSink = '<FILL: a block or null>'
    $guest.PSObject.Properties.Remove('bystanderStoreDisplayNames')
    $guest | Add-Member -NotePropertyName 'bystanderStoreDisplayName' -NotePropertyValue @('Synthetic Bystander')
    $guest.corpus.PSObject.Properties.Remove('windowDays')
    $guest.corpus | Add-Member -NotePropertyName 'windowsDays' -NotePropertyValue @(7)
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guest -Where 'the synthetic guest'
    Test-HasProblem 'a placeholder hub is named' $resolved.Problems 'testHubStoreDisplayName: still a placeholder'
    Test-HasProblem 'a placeholder inside a list is named' $resolved.Problems 'expectedStoreDisplayNames: still a placeholder'
    Test-HasProblem 'a placeholder inside a block is named by its path' $resolved.Problems 'corpus.seed: still a placeholder'
    Test-HasProblem 'a placeholder standing for a whole block is named' $resolved.Problems 'mailSink: still a placeholder'
    Test-HasProblem 'a missing field is named' $resolved.Problems 'bystanderStoreDisplayNames: missing'
    Test-HasProblem 'a misspelt field is named, not ignored' $resolved.Problems 'bystanderStoreDisplayName: not a field of the template'
    Test-HasProblem 'a field missing from a block is named' $resolved.Problems 'corpus.windowDays: missing'
    Test-HasProblem 'a misspelt field inside a block is named' $resolved.Problems 'corpus.windowsDays: not a field'
    Assert-SelfTestEqual 'and every one of them is reported at once' 8 $resolved.Problems.Count

    $guest = New-Guest
    $guest.PSObject.Properties.Remove('machineProfile')
    $guest | Add-Member -NotePropertyName 'MachineProfile' -NotePropertyValue 'Portable'
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guest -Where 'the synthetic guest'
    Test-HasProblem 'a field spelt in the wrong case is not accepted as the field' $resolved.Problems 'machineProfile: missing'

    $guest = New-Guest
    $guest.corpus = $null
    $guest.mailSink = $null
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guest -Where 'the synthetic guest'
    Assert-SelfTestEqual 'blocks declared null are no problem' '' ($resolved.Problems -join ' | ')
    Assert-SelfTestEqual 'and are left out' 'corpus,mailSink' ($resolved.Omitted -join ',')

    $guest = New-Guest
    $guest.corpus = 42
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guest -Where 'the synthetic guest'
    Test-HasProblem 'a block that is neither an object nor null is refused' $resolved.Problems 'corpus: must be an object carrying every field, or null'

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== the committed testbed.json =='
    $testbedFile = $TestbedJsonPath
    if (-not $testbedFile) { $testbedFile = Join-Path $repoFull 'Testbed\testbed.json' }
    $testbed = ConvertFrom-JsonText -Text (Read-TextFile $testbedFile 'testbed.json') -What 'testbed.json'
    $section = Get-ExactProperty $testbed 'liveTestSettings'
    Assert-SelfTestEqual 'it has a liveTestSettings section' $true ($null -ne $section)
    if ($null -ne $section) {
        foreach ($entry in $section.Value.PSObject.Properties) {
            if ($entry.Name.StartsWith('_')) { continue }
            $check = Resolve-GuestValues -Fields $shape.Fields -Guest $entry.Value -Where $entry.Name
            $structural = @($check.Problems | Where-Object { -not $_.Contains('still a placeholder') })
            Assert-SelfTestEqual "$($entry.Name) names exactly the template's fields" '' ($structural -join ' | ')
            $waiting = @($check.Problems | Where-Object { $_.Contains('still a placeholder') }).Count
            if ($waiting -gt 0) { Write-Host ("       ({0} still waits on {1} value(s) from the guest - a render refuses it, naming each)" -f $entry.Name, $waiting) }
            else { Write-Host ("       ({0} is filled in)" -f $entry.Name) }
        }
    }

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== writing JSON =='
    Assert-SelfTestEqual 'a quote and a backslash are escaped' '"a\"b\\c"' (ConvertTo-JsonString -Text 'a"b\c')
    Assert-SelfTestEqual 'a newline is escaped' '"a\u000ab"' (ConvertTo-JsonString -Text "a`nb")
    Assert-SelfTestEqual 'anything outside ASCII is escaped' '"caf\u00e9"' (ConvertTo-JsonString -Text ('caf' + [char]0x00E9))
    Assert-SelfTestEqual 'integers are written plainly' '7777' (ConvertTo-JsonLiteral -Value 7777)
    Assert-SelfTestEqual 'a large one too' '9007199254740993' (ConvertTo-JsonLiteral -Value ([long]9007199254740993))
    Assert-SelfTestEqual 'null is null' 'null' (ConvertTo-JsonLiteral -Value $null)
    Assert-SelfTestEqual 'true is true' 'true' (ConvertTo-JsonLiteral -Value $true)
    Assert-SelfTestEqual 'an empty list stays a list' '[]' (ConvertTo-JsonLiteral -Value @())
    Assert-SelfTestEqual 'a ONE-element list stays a list' '[ "only" ]' (ConvertTo-JsonLiteral -Value @('only'))
    Assert-SelfTestEqual 'a list of numbers is written on one line' '[ 7, 30, 60 ]' (ConvertTo-JsonLiteral -Value @(7, 30, 60))
    $nested = [ordered]@{ a = 1; b = [ordered]@{ c = @('x') } }
    Assert-SelfTestEqual 'a nested object is laid out and indented' "{`n  `"a`": 1,`n  `"b`": {`n    `"c`": [ `"x`" ]`n  }`n}" (ConvertTo-JsonLiteral -Value $nested)
    $threw = $false
    try { [void](ConvertTo-JsonLiteral -Value (New-Object System.Object)) } catch { $threw = $true }
    Assert-SelfTestEqual 'a type it does not know is refused, not stringified' $true $threw

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== dates, which PowerShell 7 would otherwise rewrite =='
    Assert-SelfTestEqual 'a UTC instant goes back to exactly the text it came from' '2026-08-19T00:00:00Z' (Repair-JsonDates -Node ([datetime]::SpecifyKind([datetime]'2026-08-19', [System.DateTimeKind]::Utc)) -Path 'x')
    $threw = $false
    try { [void](Repair-JsonDates -Node ([datetime]::SpecifyKind([datetime]'2026-08-19', [System.DateTimeKind]::Local)) -Path 'corpus.anchorUtc') } catch { $threw = $_.Exception.Message.Contains('corpus.anchorUtc') }
    Assert-SelfTestEqual 'a local time is refused, naming the field' $true $threw
    Assert-SelfTestEqual 'a string is left alone' '2026-08-19T00:00:00Z' (Repair-JsonDates -Node '2026-08-19T00:00:00Z')
    $parsedDate = ConvertFrom-JsonText -Text '{ "anchorUtc": "2026-08-19T00:00:00Z" }' -What 'a date'
    Assert-SelfTestEqual 'and on this PowerShell an anchor reads back as the same string' '2026-08-19T00:00:00Z|System.String' ('{0}|{1}' -f $parsedDate.anchorUtc, $parsedDate.anchorUtc.GetType().FullName)

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== a whole render, in memory =='
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest (New-Guest) -Where 'the synthetic guest'
    $document = New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $vm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow)
    $text = (ConvertTo-JsonLiteral -Value $document) + "`n"
    Assert-SelfTestEqual 'no token is left in it' 0 ([regex]::Matches($text, $script:TokenPattern)).Count
    Assert-SelfTestEqual 'it is pure ASCII' $false ($text -match '[^\x00-\x7F]')
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered text'
    Assert-SelfTestEqual 'it parses' $true (Test-IsJsonObject $parsed)
    Assert-SelfTestEqual 'the hub arrives' 'hub@render.invalid' $parsed.testHubStoreDisplayName
    Assert-SelfTestEqual 'and its population''s manifest' 'C:\OutlookAI-Q5\corpus-hub-synthetic.jsonl' $parsed.hubPopulationManifestPath
    Assert-SelfTestEqual 'the store list arrives whole, in order' 'hub@render.invalid|Synthetic Corpus|bystander@render.invalid|identity@render.invalid' ($parsed.expectedStoreDisplayNames -join '|')
    Assert-SelfTestEqual 'the indexed list arrives whole, in order' 'hub@render.invalid|bystander@render.invalid|Synthetic Corpus' ($parsed.indexedStoreDisplayNames -join '|')
    Assert-SelfTestEqual 'the probe term and the subject-only probe arrive' 'invoice|bulletin|noticebot' ('{0}|{1}|{2}' -f $parsed.probeTerm, $parsed.subjectOnlyProbe.subjectTerm, $parsed.subjectOnlyProbe.senderFragment)
    Assert-SelfTestEqual 'an empty list arrives as a list' $true ($parsed.expectedDelegateStoreDisplayNames -is [System.Array])
    Assert-SelfTestEqual 'the corpus arrives with its numbers as numbers' '4242|1000|7,30,60' ('{0}|{1}|{2}' -f $parsed.corpus.seed, $parsed.corpus.itemCount, ($parsed.corpus.windowDays -join ','))
    Assert-SelfTestEqual 'and its anchor as the string it was' '2026-08-01T00:00:00Z' $parsed.corpus.anchorUtc
    Assert-SelfTestEqual 'the sink arrives' '127.0.0.1:2525' ('{0}:{1}' -f $parsed.mailSink.submitHost, $parsed.mailSink.submitPort)
    Assert-SelfTestEqual 'the provenance note says where it came from' $true ($parsed._rendered.Contains('liveTestSettings.OutlookAI-Synthetic'))
    $problems = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $vm -Assigned $assigned -Populations $populations -Problems $problems
    Assert-SelfTestEqual 'and it breaks no rule' '' ($problems -join ' | ')
    Assert-SelfTestEqual 'the identity grant is the one store left out of the bystanders' 'identity@render.invalid' ((Get-IdentityGrant -Settings $parsed) -join ',')

    $guest = New-Guest
    $guest.corpus = $null
    $guest.mailSink = $null
    # A corpus that is not built is not indexed either, so it leaves the indexed list with its block.
    $guest.indexedStoreDisplayNames = @('hub@render.invalid', 'bystander@render.invalid')
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guest -Where 'the synthetic guest'
    $text = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $vm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow))) + "`n"
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered text'
    Assert-SelfTestEqual 'a block declared null is absent from the file, not null in it' 'False|False' ('{0}|{1}' -f ($null -ne (Get-ExactProperty $parsed 'corpus')), ($null -ne (Get-ExactProperty $parsed 'mailSink')))
    Assert-SelfTestEqual 'and a note says why the sink is absent' $true ($null -ne (Get-ExactProperty $parsed '_mailSink'))
    $problems = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $vm -Assigned $assigned -Populations $populations -Problems $problems
    Assert-SelfTestEqual 'a guest with neither block breaks no rule' '' ($problems -join ' | ')

    # The unindexed guest's shape: nothing indexed, no probe term, no subject-only probe. Rendered with the
    # probe block left out, and accepted for a guest the record calls unindexed.
    $guest = New-Guest
    $guest.corpus = $null
    $guest.indexedStoreDisplayNames = @()
    $guest.probeTerm = ''
    $guest.subjectOnlyProbe = $null
    $guest.hubPopulationManifestPath = 'C:\OutlookAI-Q5\corpus-hub-other.jsonl'
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guest -Where 'the synthetic guest'
    $text = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName 'OutlookAI-Other' -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow))) + "`n"
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered text'
    Assert-SelfTestEqual 'an unindexed guest''s probe block is absent from the file' $false ($null -ne (Get-ExactProperty $parsed 'subjectOnlyProbe'))
    Assert-SelfTestEqual 'and a note says why' $true ($null -ne (Get-ExactProperty $parsed '_subjectOnlyProbe'))
    Assert-SelfTestEqual 'and its indexed list is an empty LIST' $true ($parsed.indexedStoreDisplayNames -is [System.Array])
    $problems = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName 'OutlookAI-Other' -Assigned $assigned -Populations $populations -Problems $problems
    Assert-SelfTestEqual 'the unindexed guest''s shape breaks no rule' '' ($problems -join ' | ')

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== every rule fires =='
    function Get-RuleProblems {
        param([scriptblock] $Change, [string] $ForVm = $vm)
        $settings = New-Guest
        & $Change $settings
        $found = New-Object System.Collections.Generic.List[string]
        Add-SettingsProblems -Settings $settings -VMName $ForVm -Assigned $assigned -Populations $populations -Problems $found
        return , $found.ToArray()
    }

    Test-HasProblem 'Production is refused, and says why' (Get-RuleProblems { param($s) $s.machineProfile = 'Production' }) 'A test guest is Portable'
    Test-HasProblem 'a profile in the wrong case is refused' (Get-RuleProblems { param($s) $s.machineProfile = 'portable' }) "must be the string 'Portable'"
    Test-HasProblem 'a numeric profile is refused' (Get-RuleProblems { param($s) $s.machineProfile = 1 }) "must be the string 'Portable'"
    Test-HasProblem 'a missing profile is refused' (Get-RuleProblems { param($s) $s.PSObject.Properties.Remove('machineProfile') }) 'machineProfile: missing'

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== the Exchange VM (testbed.json exchangeVm), read-only =='
    $exchangeVm = 'OutlookAI-ExchangeSynthetic'
    $exchangeText = '{ "machineProfile": "ExchangeGuest", "testHubStoreDisplayName": "mailbox@example.test", "hubPopulationManifestPath": null, ' +
        '"expectedStoreDisplayNames": [ "mailbox@example.test" ], "indexedStoreDisplayNames": [ "mailbox@example.test" ], ' +
        '"expectedDelegateStoreDisplayNames": [], "bystanderStoreDisplayNames": [], "probeTerm": "", "subjectOnlyProbe": null, "corpus": null, "mailSink": null }'
    function Get-ExchangeProblems {
        param([scriptblock] $Change, [string] $ForVm = $exchangeVm, [string] $RecordedVm = $exchangeVm)
        $settings = ConvertFrom-JsonText -Text $exchangeText -What 'the synthetic Exchange VM'
        & $Change $settings
        $found = New-Object System.Collections.Generic.List[string]
        Add-SettingsProblems -Settings $settings -VMName $ForVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $RecordedVm
        return , $found.ToArray()
    }
    Assert-SelfTestEqual 'the Exchange VM''s shape breaks no rule - no population, corpus or sink record needed' '' ((Get-ExchangeProblems { param($s) }) -join ' | ')
    Assert-SelfTestEqual 'and its real address is not held to the .invalid domain' '' ((Get-ExchangeProblems { param($s) $s.testHubStoreDisplayName = 'mailbox@example.com'; $s.expectedStoreDisplayNames = @('mailbox@example.com'); $s.indexedStoreDisplayNames = @('mailbox@example.com') }) -join ' | ')
    Test-HasProblem 'Portable on the Exchange VM is refused' (Get-ExchangeProblems { param($s) $s.machineProfile = 'Portable' }) "its profile is the string 'ExchangeGuest'"
    Test-HasProblem 'no profile on the Exchange VM is refused' (Get-ExchangeProblems { param($s) $s.PSObject.Properties.Remove('machineProfile') }) "its profile is the string 'ExchangeGuest'"
    Test-HasProblem 'ExchangeGuest on another VM is refused' (Get-ExchangeProblems { param($s) } -ForVm $vm) "and '$vm' is not it"
    Test-HasProblem 'ExchangeGuest with no Exchange VM on record is refused' (Get-ExchangeProblems { param($s) } -RecordedVm '') 'is not it'
    Test-HasProblem 'a second store is refused' (Get-ExchangeProblems { param($s) $s.expectedStoreDisplayNames = @('mailbox@example.test', 'other@example.test') }) 'and nothing else - the Exchange VM holds that one mailbox'
    Test-HasProblem 'an indexed list without the hub is refused' (Get-ExchangeProblems { param($s) $s.indexedStoreDisplayNames = @() }) 'indexes its one mailbox'
    Test-HasProblem 'a delegate is refused' (Get-ExchangeProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('Shared Mailbox') }) 'must be empty in the profile that holds the test account'
    Test-HasProblem 'a bystander is refused' (Get-ExchangeProblems { param($s) $s.bystanderStoreDisplayNames = @('other@example.test') }) 'bystanderStoreDisplayNames: must be empty'
    Test-HasProblem 'a generated population is refused' (Get-ExchangeProblems { param($s) $s.hubPopulationManifestPath = 'C:\OutlookAI-Q5\corpus-hub-x.jsonl' }) 'must be null on the Exchange VM'
    Test-HasProblem 'a probe term is refused' (Get-ExchangeProblems { param($s) $s.probeTerm = 'invoice' }) 'must be empty on the Exchange VM'
    Test-HasProblem 'a sink is refused' (Get-ExchangeProblems { param($s) $s.mailSink = [pscustomobject]@{ submitHost = '127.0.0.1'; submitPort = 25; retrieveHost = '127.0.0.1'; retrievePort = 110; connectTimeoutMs = 2000 } }) 'mailSink: must be absent on the Exchange VM'
    Test-HasProblem 'a corpus is refused' (Get-ExchangeProblems { param($s) $s.corpus = [pscustomobject]@{ storeDisplayName = 'x' } }) 'corpus: must be absent on the Exchange VM'
    Test-HasProblem 'a hub that is not an address is refused' (Get-ExchangeProblems { param($s) $s.testHubStoreDisplayName = 'Mailbox'; $s.expectedStoreDisplayNames = @('Mailbox'); $s.indexedStoreDisplayNames = @('Mailbox') }) 'not shaped like an SMTP address'
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest (ConvertFrom-JsonText -Text $exchangeText -What 'the synthetic Exchange VM') -Where 'the synthetic Exchange VM'
    Assert-SelfTestEqual 'the Exchange VM''s section resolves with no problem' '' ($resolved.Problems -join ' | ')
    $text = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest)) + "`n"
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered Exchange text'
    Assert-SelfTestEqual 'it renders its profile' 'ExchangeGuest' $parsed.machineProfile
    Assert-SelfTestEqual 'its population path is null in the file' $true ($null -eq $parsed.hubPopulationManifestPath)
    Assert-SelfTestEqual 'its blocks are absent from the file' 'False|False|False' ('{0}|{1}|{2}' -f ($null -ne (Get-ExactProperty $parsed 'corpus')), ($null -ne (Get-ExactProperty $parsed 'mailSink')), ($null -ne (Get-ExactProperty $parsed 'subjectOnlyProbe')))
    Assert-SelfTestEqual 'a note says why it has no sink' $true ([string]$parsed._mailSink).Contains('the Exchange VM has no mail sink')
    $found = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $exchangeVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm
    Assert-SelfTestEqual 'and the rendered file breaks no rule' '' ($found -join ' | ')

    Write-Host ''
    Write-Host '== the Exchange VM with its test account as the hub =='
    $accounts = @([pscustomobject]@{ address = 'real@example.test'; role = 'bystander' }, [pscustomobject]@{ address = 'test-account@example.test'; role = 'hub' })
    $testAccountText = '{ "machineProfile": "ExchangeTestAccount", "testHubStoreDisplayName": "test-account@example.test", "hubPopulationManifestPath": null, ' +
        '"expectedStoreDisplayNames": [ "test-account@example.test", "real@example.test" ], "indexedStoreDisplayNames": [ "test-account@example.test", "real@example.test" ], ' +
        '"expectedDelegateStoreDisplayNames": [], "bystanderStoreDisplayNames": [ "real@example.test" ], "probeTerm": "", "subjectOnlyProbe": null, "corpus": null, "mailSink": null }'
    function Get-TestAccountProblems {
        param([scriptblock] $Change, [string] $ForVm = $exchangeVm, [object[]] $Accounts = $accounts)
        $settings = ConvertFrom-JsonText -Text $testAccountText -What 'the synthetic test-account VM'
        & $Change $settings
        $found = New-Object System.Collections.Generic.List[string]
        Add-SettingsProblems -Settings $settings -VMName $ForVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm -ExchangeAccounts $Accounts
        return , $found.ToArray()
    }
    Assert-SelfTestEqual 'the test-account shape breaks no rule' '' ((Get-TestAccountProblems { param($s) }) -join ' | ')
    Test-HasProblem 'the real mailbox as the hub is refused' (Get-TestAccountProblems { param($s) $s.testHubStoreDisplayName = 'real@example.test'; $s.indexedStoreDisplayNames = @('real@example.test', 'test-account@example.test') }) "is not the account testbed.json's exchangeVm.accounts records as the hub"
    Test-HasProblem 'a bystander left undeclared is refused' (Get-TestAccountProblems { param($s) $s.bystanderStoreDisplayNames = @() }) 'must name exactly the accounts testbed.json records as bystanders'
    Test-HasProblem 'a store the record does not name is refused' (Get-TestAccountProblems { param($s) $s.expectedStoreDisplayNames = @('test-account@example.test', 'real@example.test', 'Other') }) 'and nothing else'
    Test-HasProblem 'an indexed list that does not start with the hub is refused' (Get-TestAccountProblems { param($s) $s.indexedStoreDisplayNames = @('real@example.test', 'test-account@example.test') }) 'first'
    Test-HasProblem 'a delegate is refused' (Get-TestAccountProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('Shared Mailbox') }) 'must be empty in the profile that holds the test account'
    Test-HasProblem 'a sink is refused' (Get-TestAccountProblems { param($s) $s.mailSink = [pscustomobject]@{ submitHost = '127.0.0.1'; submitPort = 25; retrieveHost = '127.0.0.1'; retrievePort = 110; connectTimeoutMs = 2000 } }) 'mailSink: must be absent'
    Test-HasProblem 'no hub on record is refused' (Get-TestAccountProblems { param($s) } -Accounts @([pscustomobject]@{ address = 'real@example.test'; role = 'bystander' })) "exactly one account whose role is 'hub'"
    Test-HasProblem 'the profile on another VM is refused' (Get-TestAccountProblems { param($s) } -ForVm $vm) "and '$vm' is not it"
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest (ConvertFrom-JsonText -Text $testAccountText -What 'the synthetic test-account VM') -Where 'the synthetic test-account VM'
    $text = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest)) + "`n"
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered test-account text'
    Assert-SelfTestEqual 'it renders the test-account profile' 'ExchangeTestAccount' $parsed.machineProfile
    Assert-SelfTestEqual 'a note says the hub is the test account and the real mailbox a bystander' $true ([string]$parsed._exchangeTestAccount).Contains('read-only bystander')
    $found = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $exchangeVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm -ExchangeAccounts $accounts
    Assert-SelfTestEqual 'and the rendered test-account file breaks no rule' '' ($found -join ' | ')

    Write-Host ''
    Write-Host '== the Exchange VM''s second profile, the test account''s mailbox somebody else''s =='
    $sharedName = 'Test Mailbox'
    $sharedValues = New-OneAccountValues -Guest (ConvertFrom-JsonText -Text $testAccountText -What 'the synthetic test-account VM') -ExchangeAccounts $accounts -Role 'bystander' -Delegates $sharedName
    Assert-SelfTestEqual 'it is read-only, the real mailbox its one account and the test mailbox its one delegate' 'ExchangeGuest|real@example.test|real@example.test|real@example.test|Test Mailbox|0' (@($sharedValues.machineProfile, $sharedValues.testHubStoreDisplayName, ($sharedValues.expectedStoreDisplayNames -join '+'), ($sharedValues.indexedStoreDisplayNames -join '+'), ($sharedValues.expectedDelegateStoreDisplayNames -join '+'), @($sharedValues.bystanderStoreDisplayNames).Count) -join '|')
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $sharedValues -Where 'the synthetic second profile'
    Assert-SelfTestEqual 'and resolves with no problem' '' ($resolved.Problems -join ' | ')
    $document = New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest
    Add-SharedMailboxFields -Document $document -SharedMailboxName $sharedName
    $sharedText = (ConvertTo-JsonLiteral -Value $document) + "`n"
    function Get-SharedProblems {
        param([scriptblock] $Change, [string] $Name = $sharedName, [object[]] $Accounts = $accounts, [string] $ForVm = $exchangeVm)
        $settings = ConvertFrom-JsonText -Text $sharedText -What 'the rendered second profile'
        & $Change $settings
        $found = New-Object System.Collections.Generic.List[string]
        Add-SettingsProblems -Settings $settings -VMName $ForVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm -ExchangeAccounts $Accounts -SharedMailboxName $Name
        return , $found.ToArray()
    }
    $parsed = ConvertFrom-JsonText -Text $sharedText -What 'the rendered second profile'
    Assert-SelfTestEqual 'the rendered file names the folder in a folder of that mailbox' "Test Mailbox|$script:SharedNestedFolder|$script:SharedParentFolder" (@($parsed.delegateNestedFolderProbe.storeDisplayName, $parsed.delegateNestedFolderProbe.folderName, $parsed.delegateNestedFolderProbe.comParentPath) -join '|')
    Assert-SelfTestEqual 'a note says what it is' $true ([string]$parsed._sharedMailbox).Contains('somebody else')
    Assert-SelfTestEqual 'and it breaks no rule' '' ((Get-SharedProblems { param($s) }) -join ' | ')
    Test-HasProblem 'the same file without the name asked for is refused' (Get-SharedProblems { param($s) } -Name '') 'delegateNestedFolderProbe: not a field this script has a rule for'
    Test-HasProblem 'another mailbox than the one asked for is refused' (Get-SharedProblems { param($s) } -Name 'Another Mailbox') 'must name the mailbox given as -SharedMailboxName'
    Test-HasProblem 'an address in its place is refused' (Get-SharedProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('test-account@example.test') } -Name 'test-account@example.test') 'named by its display name'
    Test-HasProblem 'the test account as the profile''s own account is refused' (Get-SharedProblems { param($s) $s.testHubStoreDisplayName = 'test-account@example.test'; $s.expectedStoreDisplayNames = @('test-account@example.test'); $s.indexedStoreDisplayNames = @('test-account@example.test') }) 'is not the account on record as the bystander'
    Test-HasProblem 'a profile that may write is refused' (Get-SharedProblems { param($s) $s.machineProfile = 'ExchangeTestAccount' }) "its profile is the string 'ExchangeGuest'"
    Test-HasProblem 'a missing nested folder is refused' (Get-SharedProblems { param($s) $s.PSObject.Properties.Remove('delegateNestedFolderProbe') }) 'delegateNestedFolderProbe: must name'
    Test-HasProblem 'and so is the second profile on another VM' (Get-SharedProblems { param($s) } -ForVm $vm) "and '$vm' is not it"
    $threw = ''
    try { [void](New-OneAccountValues -Guest $sharedValues -ExchangeAccounts @($accounts[1]) -Role 'bystander') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'no bystander on record is refused' $true $threw.Contains("records 0 accounts whose role is 'bystander'")

    Write-Host ''
    Write-Host '== an Outlook profile of the Exchange VM with the test account alone =='
    $aloneValues = New-OneAccountValues -Guest (ConvertFrom-JsonText -Text $testAccountText -What 'the synthetic test-account VM') -ExchangeAccounts $accounts -Role 'hub'
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $aloneValues -Where 'the synthetic test account alone'
    $aloneText = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest)) + "`n"
    $parsed = ConvertFrom-JsonText -Text $aloneText -What 'the rendered test account alone'
    $found = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $exchangeVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm -ExchangeAccounts $accounts
    Assert-SelfTestEqual 'it is read-only, names the real mailbox nowhere, and breaks no rule' 'ExchangeGuest|test-account@example.test|False|' (@($parsed.machineProfile, $parsed.testHubStoreDisplayName, $aloneText.Contains('real@example.test'), ($found -join ' + ')) -join '|')

    Write-Host ''
    Write-Host '== the Exchange VM''s addresses, read at render time =='
    $fakeAddressOf = { param([string] $File) switch ($File) { 'exchange-credentials.json' { 'Real@example.test' } 'exchange-credentials-ai-test.json' { 'test-account@example.test' } default { throw "no $File" } } }
    $recorded = @(
        [pscustomobject]@{ address = 'bystander@exchange-vm.invalid'; credentialFile = 'exchange-credentials.json'; role = 'bystander' },
        [pscustomobject]@{ address = 'hub@exchange-vm.invalid'; credentialFile = 'exchange-credentials-ai-test.json'; role = 'hub' })
    $map = Get-ExchangeAddressMap -Accounts $recorded -AddressOf $fakeAddressOf
    Assert-SelfTestEqual 'each role''s address is its own credential file''s' 'Real@example.test|test-account@example.test' (@($map['bystander'], $map['hub']) -join '|')
    $placeholderProblems = New-Object System.Collections.Generic.List[string]
    Assert-SelfTestEqual 'a placeholder becomes its role''s address' 'test-account@example.test' (Resolve-ExchangeAddressPlaceholders -Value 'hub@exchange-vm.invalid' -Map $map -Problems $placeholderProblems -Where 'x')
    Assert-SelfTestEqual 'in a list too, in its order' 'test-account@example.test|Real@example.test' ((Resolve-ExchangeAddressPlaceholders -Value @('hub@exchange-vm.invalid', 'bystander@exchange-vm.invalid') -Map $map -Problems $placeholderProblems -Where 'x') -join '|')
    $single = Resolve-ExchangeAddressPlaceholders -Value @('bystander@exchange-vm.invalid') -Map $map -Problems $placeholderProblems -Where 'x'
    Assert-SelfTestEqual 'a one-entry list stays a list' $true ($single -is [System.Array])
    Assert-SelfTestEqual 'any other value is left alone' 'Synthetic Corpus' (Resolve-ExchangeAddressPlaceholders -Value 'Synthetic Corpus' -Map $map -Problems $placeholderProblems -Where 'x')
    Assert-SelfTestEqual 'and none of that was a problem' 0 $placeholderProblems.Count
    [void](Resolve-ExchangeAddressPlaceholders -Value 'delegate@exchange-vm.invalid' -Map $map -Problems $placeholderProblems -Where 'x')
    Assert-SelfTestEqual 'a placeholder for a role no account has is a problem' 1 $placeholderProblems.Count
    Assert-SelfTestEqual 'the placeholders are found wherever they are' 'bystander@exchange-vm.invalid|hub@exchange-vm.invalid' (@(Get-ExchangeAddressPlaceholders ([pscustomobject]@{ a = 'hub@exchange-vm.invalid'; b = @('x', 'bystander@exchange-vm.invalid', 'hub@exchange-vm.invalid'); c = $null })) -join '|')
    $accountsOnly = @([pscustomobject]@{ address = 'hub@exchange-vm.invalid'; credentialFile = 'exchange-credentials-ai-test.json'; role = 'hub' })
    Assert-SelfTestEqual 'another guest is not refused for the Exchange VM''s accounts' 0 @(Get-RenderPlaceholders ([pscustomobject]@{ testHubStoreDisplayName = 'tier@vm.invalid' }) $accountsOnly $false).Count
    Assert-SelfTestEqual 'but is for a placeholder in its own settings' 1 @(Get-RenderPlaceholders ([pscustomobject]@{ testHubStoreDisplayName = 'hub@exchange-vm.invalid' }) $accountsOnly $false).Count
    Assert-SelfTestEqual 'and the Exchange VM resolves its accounts'' too' 'hub@exchange-vm.invalid' (@(Get-RenderPlaceholders ([pscustomobject]@{ testHubStoreDisplayName = 'x@vm.invalid' }) $accountsOnly $true) -join '|')
    $threw = ''
    try { [void](Get-ExchangeAddressMap -Accounts @($recorded[0], [pscustomobject]@{ address = 'hub@exchange-vm.invalid'; credentialFile = 'exchange-credentials.json'; role = 'hub' }) -AddressOf $fakeAddressOf) } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'two roles naming one mailbox are refused' $true $threw.Contains('same address')
    $threw = ''
    try { [void](Get-ExchangeAddressMap -Accounts @($recorded[0], [pscustomobject]@{ address = 'hub@exchange-vm.invalid'; credentialFile = 'exchange-credentials-gone.json'; role = 'hub' }) -AddressOf $fakeAddressOf) } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a credential file that is not there is refused' $true $threw.Contains('exchange-credentials-gone.json')
    $exchangeRecordNow = Get-ExactProperty $testbed 'exchangeVm'
    if ($null -ne $exchangeRecordNow) {
        $exchangeName = [string]$exchangeRecordNow.Value.vmName
        Assert-SelfTestEqual 'the committed testbed.json names the Exchange VM''s accounts only by placeholder' 'bystander@exchange-vm.invalid|hub@exchange-vm.invalid' (@($exchangeRecordNow.Value.accounts | ForEach-Object { [string]$_.address }) -join '|')
        Assert-SelfTestEqual 'and its live-test settings too' 'bystander@exchange-vm.invalid|hub@exchange-vm.invalid' (@(Get-ExchangeAddressPlaceholders $testbed.liveTestSettings.$exchangeName) -join '|')
        $otherSections = @($testbed.liveTestSettings.PSObject.Properties | Where-Object { -not $_.Name.StartsWith('_') -and $_.Name -cne $exchangeName })
        Assert-SelfTestEqual 'and no other guest holds one' 0 @($otherSections | ForEach-Object { Get-ExchangeAddressPlaceholders $_.Value }).Count
    }

    Test-HasProblem 'a blank hub is refused' (Get-RuleProblems { param($s) $s.testHubStoreDisplayName = ' ' }) 'empty store name'
    Test-HasProblem 'a hub that is not an address is refused' (Get-RuleProblems { param($s) $s.testHubStoreDisplayName = 'Hub Store' }) 'not shaped like an SMTP address' -Count 1
    Test-HasProblem 'a hub with a trailing space is refused' (Get-RuleProblems { param($s) $s.testHubStoreDisplayName = 'hub@render.invalid ' }) 'leading or trailing whitespace'
    Test-HasProblem 'a hub missing from the census list is refused, there and as an indexed store nobody watches' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('Synthetic Corpus', 'bystander@render.invalid') }) 'does not name the hub' -Count 2
    Test-HasProblem 'an empty census list is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @() }) 'expectedStoreDisplayNames: is empty'
    Test-HasProblem 'a census list that is not a list is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = 'hub@render.invalid' }) 'must be a list'
    Test-HasProblem 'a store named twice is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus', 'synthetic corpus', 'bystander@render.invalid') }) 'twice' -Count 1
    Test-HasProblem 'a store name with a slash is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus', 'bystander@render.invalid', 'A/B') }) 'contains a slash' -Count 1
    Test-HasProblem 'a bystander missing from the census list is refused - the guest convention' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus') }) "'bystander@render.invalid' is not ALSO in expectedStoreDisplayNames"
    Test-HasProblem 'the hub declared a bystander is refused' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @('bystander@render.invalid', 'Synthetic Corpus', 'hub@render.invalid') }) 'names the hub' -Count 1
    Test-HasProblem 'no bystander at all is refused, in the tier''s own words' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @(); $s.corpus = $null }) 'NO STORE THIS CENSUS WATCHES CAN PRODUCE A FAILURE'
    Test-HasProblem 'a delegate that is also in the census list is refused' (Get-RuleProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('identity@render.invalid') }) 'inside the identity-draft grant'
    Test-HasProblem 'the hub declared a delegate is refused' (Get-RuleProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('hub@render.invalid') }) 'names the hub'
    Test-HasProblem 'a corpus store that is not a bystander is refused' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @('bystander@render.invalid') }) 'is not declared in bystanderStoreDisplayNames' -Count 1
    Test-HasProblem 'a corpus store outside the census list is refused, as the corpus and as a bystander' (Get-RuleProblems { param($s) $s.corpus.storeDisplayName = 'Elsewhere'; $s.bystanderStoreDisplayNames = @('bystander@render.invalid', 'Elsewhere'); $s.indexedStoreDisplayNames = @('hub@render.invalid', 'bystander@render.invalid') }) "corpus.storeDisplayName: 'Elsewhere' is not in expectedStoreDisplayNames" -Count 2
    Test-HasProblem 'a manifest not named after its corpus is refused' (Get-RuleProblems { param($s) $s.corpus.manifestPath = 'C:\OutlookAI-Q5\vm-synthetic.jsonl' }) 'must be named corpus-vm-synthetic.jsonl'
    Test-HasProblem 'a relative manifest path is refused' (Get-RuleProblems { param($s) $s.corpus.manifestPath = 'corpus-vm-synthetic.jsonl' }) 'must be an absolute path'
    Test-HasProblem 'a corpus id with a space is refused' (Get-RuleProblems { param($s) $s.corpus.corpusId = 'vm synthetic' }) 'ASCII letters, digits'
    Test-HasProblem 'a corpus id the record gives another guest is refused' (Get-RuleProblems { param($s) $s.corpus.corpusId = 'vm-other'; $s.corpus.manifestPath = 'C:\OutlookAI-Q5\corpus-vm-other.jsonl' }) "is not the id corpusIdConvention assigns"
    Test-HasProblem 'a corpus whose parameters the record does not hold is refused' (Get-RuleProblems -ForVm 'OutlookAI-Other' { param($s) $s.corpus.corpusId = 'vm-other'; $s.corpus.manifestPath = 'C:\OutlookAI-Q5\corpus-vm-other.jsonl' }) 'does not record the build parameters'
    Test-HasProblem 'a guest the record assigns nothing is refused' (Get-RuleProblems -ForVm 'OutlookAI-Nobody' { param($s) }) 'has 0 entries for guest'
    Test-HasProblem 'a seed that disagrees with the record is refused' (Get-RuleProblems { param($s) $s.corpus.seed = 7 }) 'where corpusIdConvention records 4242'
    Test-HasProblem 'an item count that disagrees with the record is refused' (Get-RuleProblems { param($s) $s.corpus.itemCount = 999 }) 'where corpusIdConvention records 1000'
    Test-HasProblem 'an anchor that disagrees with the record is refused' (Get-RuleProblems { param($s) $s.corpus.anchorUtc = '2026-08-02T00:00:00Z' }) 'where corpusIdConvention records 2026-08-01'
    Assert-SelfTestEqual 'the date-only spelling of the same anchor is accepted' '' ((Get-RuleProblems { param($s) $s.corpus.anchorUtc = '2026-08-01' }) -join ' | ')
    Test-HasProblem 'an anchor with an offset is refused' (Get-RuleProblems { param($s) $s.corpus.anchorUtc = '2026-08-01T00:00:00+02:00' }) 'corpus.anchorUtc: must be'
    Test-HasProblem 'a quoted seed is refused' (Get-RuleProblems { param($s) $s.corpus.seed = '4242' }) 'corpus.seed: must be an integer'
    Test-HasProblem 'a fractional seed is refused' (Get-RuleProblems { param($s) $s.corpus.seed = 4242.5 }) 'corpus.seed: must be an integer'
    Test-HasProblem 'an item count of zero is refused' (Get-RuleProblems { param($s) $s.corpus.itemCount = 0 }) 'corpus.itemCount: must be a whole number above zero'
    Test-HasProblem 'no measurement windows is refused' (Get-RuleProblems { param($s) $s.corpus.windowDays = @() }) 'forces a corpus rebuild every day'
    Test-HasProblem 'a window of zero days is refused' (Get-RuleProblems { param($s) $s.corpus.windowDays = @(0, 7) }) 'every entry must be a whole number of days'
    Test-HasProblem 'a window listed twice is refused' (Get-RuleProblems { param($s) $s.corpus.windowDays = @(7, 7) }) 'lists 7 twice'
    Test-HasProblem 'a partial corpus is refused' (Get-RuleProblems { param($s) $s.corpus.PSObject.Properties.Remove('manifestPath') }) 'corpus.manifestPath: missing'
    Test-HasProblem 'a corpus written as null is refused - absent means left out' (Get-RuleProblems { param($s) $s.corpus = $null }) 'never written as null'
    Test-HasProblem 'a sink that is not on loopback is refused' (Get-RuleProblems { param($s) $s.mailSink.submitHost = '0.0.0.0' }) 'must be loopback'
    Test-HasProblem 'a sink port of zero is refused' (Get-RuleProblems { param($s) $s.mailSink.retrievePort = 0 }) 'must be a port number'
    Test-HasProblem 'a sink port past 65535 is refused' (Get-RuleProblems { param($s) $s.mailSink.submitPort = 70000 }) 'must be a port number'
    Test-HasProblem 'a sink timeout of zero is refused' (Get-RuleProblems { param($s) $s.mailSink.connectTimeoutMs = 0 }) 'connectTimeoutMs'
    Test-HasProblem 'a field nobody wrote a rule for is refused' (Get-RuleProblems { param($s) $s | Add-Member -NotePropertyName 'delegateNestedFolderProbe' -NotePropertyValue 'x' }) 'delegateNestedFolderProbe: not a field this script has a rule for'
    Test-HasProblem 'one store spelt two ways is refused' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @('BYSTANDER@render.invalid', 'Synthetic Corpus') }) "where expectedStoreDisplayNames spells it 'bystander@render.invalid'"
    Assert-SelfTestEqual 'faults are all reported together' $true ((Get-RuleProblems { param($s) $s.machineProfile = 'Production'; $s.mailSink.submitHost = '10.0.0.1'; $s.corpus.itemCount = 0 }).Count -ge 3)

    # The indexed list, the probe values and the addresses.
    Test-HasProblem 'an indexed store the census does not watch is refused' (Get-RuleProblems { param($s) $s.indexedStoreDisplayNames = @('hub@render.invalid', 'nobody@render.invalid', 'Synthetic Corpus') }) 'in neither expectedStoreDisplayNames nor bystanderStoreDisplayNames'
    Test-HasProblem 'a delegate in the indexed list is refused' (Get-RuleProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('shared@render.invalid'); $s.indexedStoreDisplayNames = @('hub@render.invalid', 'shared@render.invalid', 'Synthetic Corpus') }) 'is a delegate mailbox'
    Test-HasProblem 'the hub must come first in the indexed list' (Get-RuleProblems { param($s) $s.indexedStoreDisplayNames = @('bystander@render.invalid', 'hub@render.invalid', 'Synthetic Corpus') }) 'must come FIRST'
    Test-HasProblem 'an indexed list without the hub is refused' (Get-RuleProblems { param($s) $s.indexedStoreDisplayNames = @('bystander@render.invalid', 'Synthetic Corpus') }) 'must come FIRST'
    Test-HasProblem 'the corpus must come last in the indexed list' (Get-RuleProblems { param($s) $s.indexedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus', 'bystander@render.invalid') }) 'must come LAST'
    Test-HasProblem 'a small indexed store not named as an address is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames += 'Plain Store'; $s.bystanderStoreDisplayNames += 'Plain Store'; $s.indexedStoreDisplayNames = @('hub@render.invalid', 'Plain Store', 'Synthetic Corpus') }) 'is not named as an address'
    Test-HasProblem 'an address outside .invalid is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames += 'mail@example.com'; $s.bystanderStoreDisplayNames += 'mail@example.com' }) 'outside the RFC 2606 .invalid domain'
    Test-HasProblem 'the indexed guest names indexed stores' (Get-RuleProblems { param($s) $s.indexedStoreDisplayNames = @() }) 'records as INDEXED'
    Test-HasProblem 'the unindexed guest names none' (Get-RuleProblems -ForVm 'OutlookAI-Other' { param($s) $s.corpus = $null; $s.PSObject.Properties.Remove('corpus'); $s.probeTerm = ''; $s.PSObject.Properties.Remove('subjectOnlyProbe') }) 'records as UNINDEXED'
    Test-HasProblem 'a record that does not say whether the guest is indexed is refused' (Get-RuleProblems -ForVm 'OutlookAI-Unknown' { param($s) $s.PSObject.Properties.Remove('corpus') }) "carries no true/false 'indexed'"
    Test-HasProblem 'a probe term of two words is refused' (Get-RuleProblems { param($s) $s.probeTerm = 'two words' }) 'is not one plain word'
    Test-HasProblem 'the indexed guest needs a probe term' (Get-RuleProblems { param($s) $s.probeTerm = '' }) 'empty on the INDEXED guest'
    Test-HasProblem 'the unindexed guest carries none' (Get-RuleProblems -ForVm 'OutlookAI-Other' { param($s) $s.PSObject.Properties.Remove('corpus'); $s.indexedStoreDisplayNames = @(); $s.PSObject.Properties.Remove('subjectOnlyProbe') }) 'on a guest with no index'
    Test-HasProblem 'the subject-only probe lives in the hub' (Get-RuleProblems { param($s) $s.subjectOnlyProbe.storeDisplayName = 'bystander@render.invalid' }) 'is not the hub'
    Test-HasProblem 'a partial subject-only probe is refused' (Get-RuleProblems { param($s) $s.subjectOnlyProbe.PSObject.Properties.Remove('subjectTerm') }) 'subjectOnlyProbe.subjectTerm: missing'
    Test-HasProblem 'a subject term too short to stem is refused' (Get-RuleProblems { param($s) $s.subjectOnlyProbe.subjectTerm = 'abc' }) 'at least five letters'
    Test-HasProblem 'a folder path with a leading slash is refused' (Get-RuleProblems { param($s) $s.subjectOnlyProbe.folderPath = '/Inbox/x' }) 'forward slashes and none at either end'
    Test-HasProblem 'the indexed guest needs the subject-only probe' (Get-RuleProblems { param($s) $s.PSObject.Properties.Remove('subjectOnlyProbe') }) 'absent on the INDEXED guest'
    Test-HasProblem 'a subject-only probe written as null is refused - absent means left out' (Get-RuleProblems { param($s) $s.subjectOnlyProbe = $null }) 'never written as null'
    Test-HasProblem 'a corpus below the recorded minimum size is refused' (Get-RuleProblems { param($s) $s.corpus.itemCount = 999 }) 'below the 1000 corpusIdConvention requires'

    # The hub population's manifest.
    Test-HasProblem 'a guest without the hub population manifest is refused' (Get-RuleProblems { param($s) $s.PSObject.Properties.Remove('hubPopulationManifestPath') }) 'hubPopulationManifestPath: missing'
    Test-HasProblem 'and the refusal names the script that rebuilds the hub' (Get-RuleProblems { param($s) $s.PSObject.Properties.Remove('hubPopulationManifestPath') }) 'Reset-HubPopulation.ps1'
    Test-HasProblem 'a relative hub manifest path is refused' (Get-RuleProblems { param($s) $s.hubPopulationManifestPath = 'corpus-hub-synthetic.jsonl' }) 'hubPopulationManifestPath: must be an absolute path'
    Test-HasProblem 'a blank one is refused' (Get-RuleProblems { param($s) $s.hubPopulationManifestPath = '' }) 'hubPopulationManifestPath: must be an absolute path'
    Test-HasProblem 'a hub manifest not named after the hub population''s id is refused' (Get-RuleProblems { param($s) $s.hubPopulationManifestPath = 'C:\OutlookAI-Q5\corpus-hub-other.jsonl' }) 'must be named corpus-hub-synthetic.jsonl'
    Test-HasProblem 'nor after the bystander''s, the other population on the same guest' (Get-RuleProblems { param($s) $s.hubPopulationManifestPath = 'C:\OutlookAI-Q5\corpus-bystander-synthetic.jsonl' }) 'must be named corpus-hub-synthetic.jsonl'
    Assert-SelfTestEqual 'the same name in another case is the same file, and accepted' '' ((Get-RuleProblems { param($s) $s.hubPopulationManifestPath = 'C:\OutlookAI-Q5\CORPUS-HUB-SYNTHETIC.jsonl' }) -join ' | ')
    Test-HasProblem 'the hub manifest and the corpus manifest being one file is refused' (Get-RuleProblems { param($s) $s.corpus.manifestPath = 'C:\OutlookAI-Q5\corpus-hub-synthetic.jsonl' }) 'is the same file as corpus.manifestPath'
    Test-HasProblem 'a guest the record gives no hub population is refused' (Get-RuleProblems -ForVm 'OutlookAI-Nobody' { param($s) }) 'has 0 hub entries for guest'
    Test-HasProblem 'and one it gives two is refused' (Get-RuleProblems -ForVm 'OutlookAI-Twice' { param($s) }) 'has 2 hub entries for guest'

    # ---------------------------------------------------------------------------------------
    Write-Host ''
    Write-Host '== the line that copies it into the guest =='
    Assert-SelfTestEqual 'is exact' 'pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName OutlookAI-Indexed -Path C:\x\live-test-settings.json -Destination C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json' (Format-CopyToGuestLine -VMName 'OutlookAI-Indexed' -RenderedPath 'C:\x\live-test-settings.json')
    Assert-SelfTestEqual 'and quotes a path with a space' $true ((Format-CopyToGuestLine -VMName 'OutlookAI-Indexed' -RenderedPath 'C:\a b\s.json').Contains('-Path "C:\a b\s.json"'))

    Write-Host ''
    Write-Host ''
    Write-Host 'NOT COVERED HERE. Only a guest can settle these, and nothing above stands in for them:'
    Write-Host '  * that the guest''s TIER profile mounts every declared store, under exactly those names'
    Write-Host '  * that the hub is an account''s delivery store and that account''s SmtpAddress is the hub''s name'
    Write-Host '  * that the corpus manifest is where the settings say, and the corpus still fresh'
    Write-Host '  * that the hub population manifest is where the settings say, and the hub rebuilt for the run'
    Write-Host '  * Copy-ToGuest.ps1 landing the file, and the live tier loading it and starting'
    Write-Host '  * SUBST and mapped drives resolving through GetFinalPathNameByHandle - documented, not exercised'

    return (Complete-SelfTest)
}
