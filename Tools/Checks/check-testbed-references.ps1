# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Fails when the testbed documentation points at something this repository does not contain.

.DESCRIPTION
    One question, asked of the tracked tree: does the thing the document names exist here? A
    document that points at a file nobody has is found out only by the person who needs the file.

    Nine checks:

    1. No dangling repository reference. Every repository-relative path named in a tracked
       document or testbed script exists, or is on the declared list below with a reason. A
       reference counts only when it starts with a real top-level directory of this repository:
       a wider match also takes `tools/call` and `now/at-anchor`, and a check that reports things
       that are not wrong is soon ignored.

    2. Declared-absent paths are still ignored by git. Entries that are absent because they hold
       one machine's data are checked with `git check-ignore`. An ignore rule that is deleted says
       nothing until such a file is committed to a public repository, and some of them are
       credentials.

    3. THE CORPUS PARAMETERS AGREE EVERYWHERE. corpusId, seed, anchor and item count exist in
       three places that cannot see each other: a JSON parameter file, a PowerShell script's
       defaults, and a prose document. Those four values reproduce the corpus every published
       sweep and frame measurement rests on, so a copy that drifts is a measurement nobody can
       reproduce.

    4. The index and the directory agree. Every script under Testbed/ is named by the table in
       Testbed/README.md, and every script that table names exists. An unlisted script is one
       that a person who builds a machine will not find.

    5. Every testbed script parses. Nothing runs them here, and the parser costs nothing.

    6. Nothing that looks like a credential under Testbed/. That is where a person who builds a
       machine is most tempted to write a guest's password down, and this repository is public.

    7. The answer-file template holds placeholders, not values. Windows Setup reads the guest's
       password from the answer file, as <Password><Value>...</Value></Password>, which is no
       assignment, so check 6 does not see it. Every password value in the template must be
       exactly the placeholder, and no filled autounattend.xml may be tracked. The filled file is
       made by Testbed/host/New-AnswerFile.ps1, which writes only into ignored scratch.

    8. The live-test settings template holds tokens only, and its fields are the example's. A test
       guest's own live-test-settings.json, which git ignores, is made by
       Testbed/host/New-LiveTestSettings.ps1 from Testbed/live-test-settings.template.json and
       that guest's section of Testbed/testbed.json. Four committed files describe that one shape:
       the example, the template, the values per guest, and the made-up guest's values in
       Testbed/live-test-settings.synthetic.json, which the tests render the template with. So:
       - the template has the example's fields (notes, whose names start with _, aside), and each
         value is the double-brace token that spells its own path;
       - every guest section of testbed.json, and the made-up guest's values, name exactly the
         template's fields;
       - the rendered file goes to the same folder on the guest that
         Testbed/host/Publish-LiveTierPayload.ps1 puts the suite in;
       - every address in the example and in the made-up values, notes and lists included, ends in
         .invalid, a domain reserved by RFC 2606, so neither can name a real mailbox;
       - no file called live-test-settings.json is tracked, because the real one names real stores.
       T1/LiveTestSettingsTemplateTests covers the other half: that the template renders into
       something the live tests' loader accepts.

    9. Every guest script that writes calls the guest guard, and before its first write. The guard
       (Assert-TestbedGuest, the shared Assert-TestbedGuestIdentity, or a script's own
       Assert-TestbedGuestLocal) keeps a testbed script from running on a person's own PC, where
       the Outlook profile is real. This parses every script under Testbed/guest/, finds its first
       write to the registry, the mailbox (any Outlook COM session), a scheduled task, a service, a
       locale or power setting, or its first process launch, and requires the guard to come first.

    It reads files and asks git, and changes nothing. Exit codes: 0 every check holds, 1 one does
    not.

    Run it from anywhere:
        pwsh -File Tools/Checks/check-testbed-references.ps1

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.
#>
[CmdletBinding()]
param(
    [string] $RepoRoot
)
# Defaults that need $PSScriptRoot are set here: Windows PowerShell 5.1 leaves it empty while param()
# defaults are evaluated under -File.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

$script:Failures = @()
$script:Checks = 0

function Fail([string] $invariant, [string] $detail) {
    $script:Failures += "$invariant`n    $detail"
}
function Pass([string] $invariant, [string] $detail) {
    Write-Host "  OK   $invariant - $detail"
}

# Every program call goes through Invoke-NativeCommand (ScriptHelpers.ps1), so that Windows PowerShell
# 5.1 cannot end the script on a program's first stderr line.
. (Join-Path $PSScriptRoot '..\..\Testbed\guest\ScriptHelpers.ps1')

Write-Host "Checking testbed references under $RepoRoot"
Write-Host ''

# ---------------------------------------------------------------------------------------------
# Paths that documents may name and the repository does not contain. Each entry says why.
# ---------------------------------------------------------------------------------------------
$intentionallyAbsent = @(
    @{
        Path       = 'Docs/live-test-inventory.txt'
        MustIgnore = $false
        Why        = 'DELETED 2026-09-15. A tracked snapshot of the live-tier traits that had gone stale in a way that misled: it printed the RETIRED LiveTier trait, and printed Requires as a PER-CLASS UNION - the exact shape that once turned a real floor of six impossible tests into a reported 96. Nothing generated it and nothing checked it. The traits on the tests are the authority and "dotnet test --list-tests" answers the same question from the source of truth. Docs/research/pop3-account-routes.md still names it because that note is a dated snapshot and is deliberately not edited to stay current.'
    }
    @{
        Path       = 'Services/CachedModePolicy.cs'
        MustIgnore = $false
        Why        = 'DELETED 2026-11-17 by Q145 (a), with the elevated helper it served: OutlookAI writes the Cached Mode values as the user''s own settings now (McpServer/OutlookAI.Core/AddIn/CachedModeSettings.cs) and needs no administrator. Docs/live-tier-on-the-vm.md still names it because its Q128 record says what was built and measured then, and is deliberately not rewritten.'
    }
    @{
        Path       = 'Services/PolicyWriterRequest.cs'
        MustIgnore = $false
        Why        = 'DELETED 2026-11-17 by Q145 (a): the elevated helper''s command line, gone with the helper (PolicyWriter/). Docs/live-tier-on-the-vm.md still names it in its Q128 record, deliberately not rewritten.'
    }
    @{
        Path       = 'Tools/Invoke-CodeQL.ps1'
        MustIgnore = $false
        Why        = 'DELETED 2026-11-18 by Q173 (b): CodeQL''s licence covers only open-source code, so it left the release checks when OutlookAI moved to its FSL-based licence, and every build holds risky calls to vetted wrappers instead (Tools/Build/RiskyCalls.targets). QUESTIONS.md still names it in its Q125, Q146, Q197 and Q199 records, which say what was decided then and are deliberately not rewritten.'
    }
    @{
        Path       = 'Tools/codeql-accepted.json'
        MustIgnore = $false
        Why        = 'DELETED 2026-11-18 by Q173 (b), with Tools/Invoke-CodeQL.ps1, whose triaged results it held. QUESTIONS.md still names it in its Q125 and Q199 records, deliberately not rewritten.'
    }
    @{
        Path       = 'Services/AddInServerContract.cs'
        MustIgnore = $false
        Why        = 'MOVED 2026-11-18 by the code-sharing refactor''s stage S3 (Q163 (a)) to McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs, which the add-in and the server both use. Docs/live-tier-on-the-vm.md still names the old path in its Q128 record, which says what was built and measured then, deliberately not rewritten.'
    }
    @{
        Path       = 'Services/TuningReconciler.cs'
        MustIgnore = $false
        Why        = 'MOVED 2026-11-18 by the code-sharing refactor''s stage S3 (Q163 (a)) to McpServer/OutlookAI.Core/AddIn/TuningReconciler.cs. Docs/live-tier-on-the-vm.md still names the old path in its Q128 record, which says what was built and measured then, deliberately not rewritten.'
    }
    @{
        Path       = 'Services/SignatureFolderLocation.cs'
        MustIgnore = $false
        Why        = 'MOVED 2026-11-18 by the code-sharing refactor''s stage S3 (Q163 (a)) to McpServer/OutlookAI.Core/AddIn/SignatureFolderLocation.cs. QUESTIONS.md still names the old path in the record of a decision, and a decision''s record is left as it was written.'
    }
    @{
        Path       = 'McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json'
        MustIgnore = $true
        Why        = 'Machine-local. Names real stores, and this repository is public. Testbed/live-test-settings.example.json is the committed shape.'
    }
    @{
        Path       = 'McpServer/OutlookAI.McpServer.Tests/live-fixtures/vm-credentials.json'
        MustIgnore = $true
        Why        = 'A CREDENTIAL. The only place one may live. Never committed, never printed. Testbed/host/Get-GuestCredential.ps1 documents its shape.'
    }
    @{
        Path       = 'McpServer/OutlookAI.McpServer.Tests/live-fixtures/exchange-credentials.json'
        MustIgnore = $true
        Why        = 'A CREDENTIAL: the Exchange VM''s Microsoft 365 sign-in (Q108), DPAPI-encrypted for the maintainer''s Windows user. Never committed, never printed. Testbed/host/Get-ExchangeCredential.ps1 documents its shape and is the only reader.'
    }
    @{
        Path       = 'McpServer/OutlookAI.McpServer.Tests/live-fixtures/vm-corpus/corpus-vm2.jsonl'
        MustIgnore = $true
        Why        = '2.9 MB of EntryIDs describing one machine mailbox state, regenerated by a build. The four PARAMETERS that reproduce it are committed instead, in Testbed/testbed.json.'
    }
    @{
        Path       = 'Docs/v3-probes/soakfix13-probe-sweep-cost.ps1'
        MustIgnore = $true
        Why        = 'LOST with its scratch directory. Testbed/guest/Measure-SweepCost.ps1 is the reconstruction, written from the shipped sweep source. Docs/corpus-measurement-plan.md step 2 still names the original; the entry stays until that reference is retired.'
    }
    @{
        Path       = 'Docs/v3-probes'
        MustIgnore = $true
        Why        = 'The v3 probe directory: machine-specific and personal data, gitignored on purpose (public repository).'
    }
    @{
        Path       = 'Redist/vstor_redist.exe'
        MustIgnore = $true
        Why        = '40 MB unmodified third-party binary, fetched by Testbed/host/Get-TestbedMedia.ps1 and hash-verified by every build that packages it. Committing it would put 40 MB into git history permanently.'
    }
)

$absentIndex = @{}
foreach ($e in $intentionallyAbsent) { $absentIndex[$e.Path.ToLowerInvariant()] = $e }

# ---------------------------------------------------------------------------------------------
# 1. No dangling repository reference.
# ---------------------------------------------------------------------------------------------
$script:Checks++

# Tracked files, and untracked ones that git does not ignore: a document and the file it names are
# then checked before the commit that adds them.
Push-Location $RepoRoot
try {
    $tracked = @(Invoke-NativeCommand { & git ls-files --cached --others --exclude-standard } | Sort-Object -Unique)
}
finally {
    Pop-Location
}
if (-not $tracked -or $tracked.Count -eq 0) {
    Fail 'tracked file list' 'git ls-files returned nothing - this check would prove nothing, so it fails instead.'
    $tracked = @()
}

# A reference counts only when it begins with a real top-level entry of this repository. That keeps
# `tools/call`, `T1/SomeTests` and `now/at-anchor` out of the results.
$topLevel = @($tracked | ForEach-Object { ($_ -split '/')[0] } | Sort-Object -Unique)
$prefixPattern = ($topLevel | ForEach-Object { [regex]::Escape($_) }) -join '|'

$scanned = @($tracked | Where-Object {
        $_ -like '*.md' -or ($_ -like 'Testbed/*' -and $_ -like '*.ps1') -or ($_ -like 'Tools/Checks/*.ps1')
    })

# Where a reference may resolve from: the repository root, the document's own folder and every
# project's folder. The documents write paths relative to a project too - `Services/MailService.cs`
# is the one under McpServer/OutlookAI.Core, and McpServer/README.md links relative to itself.
$resolutionRoots = @('') + @(
    $tracked | Where-Object { $_ -like '*.csproj' } |
        ForEach-Object { Split-Path -Parent $_ } |
        Sort-Object -Unique
)

# Backticked `path/like/this`, or a markdown link target (path/like/this).
$refPattern = '(?:`|\]\()(' + '(?:' + $prefixPattern + ')' + '/[^`\)\s|]*)'

$dangling = @()
$referenced = @{}
foreach ($rel in $scanned) {
    $full = Join-Path $RepoRoot $rel
    if (-not (Test-Path -LiteralPath $full)) { continue }
    $ownDir = Split-Path -Parent $rel
    $text = Get-Content -LiteralPath $full -Raw
    foreach ($m in [regex]::Matches($text, $refPattern)) {
        $p = $m.Groups[1].Value
        # A trailing line or line-range citation is a coordinate, not part of the path.
        $p = [regex]::Replace($p, ':\d+(-\d+)?$', '')
        $p = $p.TrimEnd('.', ',', ':', ';', ')', '/')
        if (-not $p) { continue }
        # A reference with a wildcard or a placeholder is a shape, not a path.
        if ($p -match '[\*\<\>]') { continue }

        # A class or a member is written the same way as a path - `Services/DraftUpdateIntents`,
        # `Com/StoreNaming.UnnamedStorePrefix` - and no look at the disk can settle those. So a
        # reference qualifies only when its last segment has a known file extension, or the whole of
        # it resolves as a directory.
        $leaf = ($p -split '/')[-1]
        $looksLikeFile = $leaf -match '\.(cs|md|ps1|psd1|psm1|json|jsonl|ya?ml|csproj|slnx|props|targets|rsp|txt|xml|iss|png|exe|editorconfig|gitignore|gitattributes)$'
        if (-not $looksLikeFile) {
            $isDirectory = $false
            foreach ($root in (@($ownDir) + $resolutionRoots)) {
                $candidate = if ($root) { Join-Path $RepoRoot (Join-Path $root $p) } else { Join-Path $RepoRoot $p }
                if (Test-Path -LiteralPath $candidate -PathType Container) { $isDirectory = $true; break }
            }
            if (-not $isDirectory -and -not $absentIndex.ContainsKey($p.ToLowerInvariant())) { continue }
        }

        $referenced[$p] = $true
        if ($absentIndex.ContainsKey($p.ToLowerInvariant())) { continue }

        $found = $false
        foreach ($root in (@($ownDir) + $resolutionRoots)) {
            $candidate = if ($root) { Join-Path $RepoRoot (Join-Path $root $p) } else { Join-Path $RepoRoot $p }
            if (Test-Path -LiteralPath $candidate) { $found = $true; break }
        }
        if (-not $found) { $dangling += "$rel -> $p" }
    }
}

if ($dangling.Count -gt 0) {
    Fail 'no dangling repository reference' (
        "$($dangling.Count) reference(s) name a path this repository does not contain:`n        " +
        (($dangling | Sort-Object -Unique) -join "`n        ") +
        "`n    Either add the file, fix the reference, or - if it is absent on purpose - add it to " +
        '$intentionallyAbsent in this script WITH A REASON.')
}
else {
    Pass 'no dangling repository reference' "$($referenced.Count) repository path(s) named across $($scanned.Count) tracked file(s), all present or declared"
}

# ---------------------------------------------------------------------------------------------
# 2. Intentionally-absent paths are still gitignored.
# ---------------------------------------------------------------------------------------------
$script:Checks++

$ignoreProblems = @()
Push-Location $RepoRoot
try {
    foreach ($e in $intentionallyAbsent) {
        if (-not $e.MustIgnore) { continue }
        # Both spellings: a `dir/` rule in .gitignore matches only what git can tell is a directory,
        # and it cannot tell for a path that does not exist in this checkout.
        $null = Invoke-NativeCommand { & git check-ignore -q -- $e.Path }
        $ok = ($LASTEXITCODE -eq 0)
        if (-not $ok) {
            $null = Invoke-NativeCommand { & git check-ignore -q -- ($e.Path.TrimEnd('/') + '/') }
            $ok = ($LASTEXITCODE -eq 0)
        }
        if (-not $ok) {
            $ignoreProblems += "$($e.Path) is NOT ignored - the next commit could publish it. Reason it must not be: $($e.Why)"
        }
    }
}
finally {
    Pop-Location
}

if ($ignoreProblems.Count -gt 0) {
    Fail 'declared-absent paths stay ignored' (($ignoreProblems -join "`n        "))
}
else {
    Pass 'declared-absent paths stay ignored' "$(@($intentionallyAbsent | Where-Object { $_.MustIgnore }).Count) path(s) confirmed covered by .gitignore"
}

# ---------------------------------------------------------------------------------------------
# 3. The corpus parameters agree everywhere.
# ---------------------------------------------------------------------------------------------
$script:Checks++

function Read-Text([string] $relative) {
    $full = Join-Path $RepoRoot $relative
    if (-not (Test-Path -LiteralPath $full)) {
        Fail 'corpus parameters agree' "$relative does not exist - this check now proves nothing."
        return $null
    }
    return Get-Content -LiteralPath $full -Raw
}

$paramsOk = $true
$jsonText = Read-Text 'Testbed/testbed.json'
$buildText = Read-Text 'Testbed/guest/Build-Corpus.ps1'
$planText = Read-Text 'Docs/corpus-measurement-plan.md'

if ($null -eq $jsonText -or $null -eq $buildText -or $null -eq $planText) {
    $paramsOk = $false
}
else {
    $corpus = ($jsonText | ConvertFrom-Json).corpus
    $expected = [ordered]@{
        corpusId  = [string]$corpus.corpusId
        seed      = [string]$corpus.seed
        anchor    = [string]$corpus.anchor
        itemCount = [string]$corpus.itemCount
    }

    foreach ($k in @('corpusId', 'seed', 'anchor', 'itemCount')) {
        if ([string]::IsNullOrWhiteSpace($expected[$k])) {
            Fail 'corpus parameters agree' "Testbed/testbed.json corpus.$k is empty."
            $paramsOk = $false
        }
    }

    # The script's defaults. Read as literals rather than by running it: CI has no toolchain for
    # the guest and no reason to execute a testbed script.
    $scriptChecks = @(
        @{ What = 'corpusId';  Pattern = '\$CorpusId\s*=\s*''([^'']+)'''; Expect = $expected['corpusId'] }
        @{ What = 'seed';      Pattern = '\$Seed\s*=\s*(\d+)';            Expect = $expected['seed'] }
        @{ What = 'anchor';    Pattern = '\$Anchor\s*=\s*''([^'']+)''';   Expect = $expected['anchor'] }
        @{ What = 'itemCount'; Pattern = '\$Count\s*=\s*(\d+)';           Expect = $expected['itemCount'] }
    )
    foreach ($c in $scriptChecks) {
        $m = [regex]::Match($buildText, $c.Pattern)
        if (-not $m.Success) {
            Fail 'corpus parameters agree' "Could not find the $($c.What) default in Testbed/guest/Build-Corpus.ps1 - the file changed shape and this check no longer proves anything. Pattern: $($c.Pattern)"
            $paramsOk = $false
        }
        elseif ($m.Groups[1].Value -ne $c.Expect) {
            Fail 'corpus parameters agree' "Testbed/guest/Build-Corpus.ps1 has $($c.What) = '$($m.Groups[1].Value)'; Testbed/testbed.json says '$($c.Expect)'."
            $paramsOk = $false
        }
    }

    # The prose side. One canonical sentence, so there is exactly one place to update and the
    # regex cannot quietly stop matching without failing.
    $prose = "--corpus-id $($expected['corpusId']) --seed $($expected['seed']) --anchor $($expected['anchor']) --count $($expected['itemCount'])"
    if ($planText -notmatch [regex]::Escape($prose)) {
        Fail 'corpus parameters agree' "Docs/corpus-measurement-plan.md does not contain the canonical parameter line '$prose'. The document must quote the committed parameters verbatim at least once, or a reader has no way to know which corpus the numbers on that page describe."
        $paramsOk = $false
    }
}

if ($paramsOk) {
    Pass 'corpus parameters agree' "testbed.json, Build-Corpus.ps1 and corpus-measurement-plan.md all say $($expected['corpusId']) / $($expected['seed']) / $($expected['anchor']) / $($expected['itemCount'])"
}

# ---------------------------------------------------------------------------------------------
# 4. The index and the directory agree.
# ---------------------------------------------------------------------------------------------
$script:Checks++

$readmeText = Read-Text 'Testbed/README.md'
$indexOk = $true
if ($null -eq $readmeText) {
    $indexOk = $false
}
else {
    $onDisk = @($tracked | Where-Object { $_ -like 'Testbed/*' -and $_ -like '*.ps1' } |
            ForEach-Object { $_.Substring('Testbed/'.Length) })

    # What is in the working tree and not tracked yet counts too, so that a script is checked before
    # the commit that adds it.
    $untracked = @(Get-ChildItem -Path (Join-Path $RepoRoot 'Testbed') -Recurse -Filter '*.ps1' -File -ErrorAction SilentlyContinue |
            ForEach-Object { $_.FullName.Substring((Join-Path $RepoRoot 'Testbed').Length + 1).Replace('\', '/') })
    $onDisk = @($onDisk + $untracked | Sort-Object -Unique)

    $listed = @([regex]::Matches($readmeText, '\|\s*`(host/[^`]+\.ps1|guest/[^`]+\.ps1)`\s*\|') |
            ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)

    if ($listed.Count -eq 0) {
        Fail 'testbed index matches the directory' 'The script table in Testbed/README.md matched nothing. It changed shape, and this check no longer proves anything.'
        $indexOk = $false
    }

    $missingFromIndex = @($onDisk | Where-Object { $listed -notcontains $_ })
    $missingFromDisk = @($listed | Where-Object { $onDisk -notcontains $_ })

    if ($missingFromIndex.Count -gt 0) {
        Fail 'testbed index matches the directory' ("Not named by the table in Testbed/README.md section 5: " + ($missingFromIndex -join ', ') + '. A script a rebuilder cannot find is a script that does not exist.')
        $indexOk = $false
    }
    if ($missingFromDisk.Count -gt 0) {
        Fail 'testbed index matches the directory' ("Named by Testbed/README.md but absent: " + ($missingFromDisk -join ', '))
        $indexOk = $false
    }

    if ($indexOk) { Pass 'testbed index matches the directory' "$($onDisk.Count) script(s), all listed and all present" }
}

# ---------------------------------------------------------------------------------------------
# 5. Every testbed script parses.
# ---------------------------------------------------------------------------------------------
$script:Checks++

$parseProblems = @()
$scripts = @(Get-ChildItem -Path (Join-Path $RepoRoot 'Testbed') -Recurse -Filter '*.ps1' -File -ErrorAction SilentlyContinue)
foreach ($s in $scripts) {
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($s.FullName, [ref]$null, [ref]$errors)
    if ($errors -and $errors.Count -gt 0) {
        $first = $errors[0]
        $parseProblems += "$($s.Name) line $($first.Extent.StartLineNumber): $($first.Message)"
    }
}
if ($parseProblems.Count -gt 0) {
    Fail 'testbed scripts parse' (($parseProblems -join "`n        "))
}
elseif ($scripts.Count -eq 0) {
    Fail 'testbed scripts parse' 'No scripts found under Testbed/ - either they moved or this check is switched off.'
}
else {
    Pass 'testbed scripts parse' "$($scripts.Count) script(s)"
}

# ---------------------------------------------------------------------------------------------
# 6. Nothing credential-shaped under Testbed/.
# ---------------------------------------------------------------------------------------------
$script:Checks++

# An assignment of a literal to something that is named like a password. A placeholder in angle
# brackets, an empty string, and a read from a variable or a file are all fine.
$secretPatterns = @(
    '(?im)^\s*(?!#)[^\r\n]*\b(password|passwd|pwd|secret|apikey|api_key)\b\s*[:=]\s*[''"]([^''"<>\s]{4,})[''"]'
    '(?im)ConvertTo-SecureString\s+[''"][^''"<>]{4,}[''"]'
)
$secretHits = @()
$testbedFiles = @(Get-ChildItem -Path (Join-Path $RepoRoot 'Testbed') -Recurse -File -ErrorAction SilentlyContinue)
foreach ($f in $testbedFiles) {
    $text = Get-Content -LiteralPath $f.FullName -Raw
    foreach ($p in $secretPatterns) {
        foreach ($m in [regex]::Matches($text, $p)) {
            $line = ($text.Substring(0, $m.Index) -split "`n").Count
            # Never the match itself: what this prints ends up in logs.
            $secretHits += "$($f.Name) line $line"
        }
    }
}
if ($secretHits.Count -gt 0) {
    Fail 'no credential-shaped literal under Testbed/' (
        "Something that reads as a hard-coded secret is at: " + (($secretHits | Sort-Object -Unique) -join ', ') +
        ". The value is NOT printed here on purpose. Credentials live only in " +
        'McpServer/OutlookAI.McpServer.Tests/live-fixtures/, which is gitignored. If this is a false positive, ' +
        'restate it so it does not read as an assignment of a literal.')
}
else {
    Pass 'no credential-shaped literal under Testbed/' "$($testbedFiles.Count) file(s) scanned"
}

# ---------------------------------------------------------------------------------------------
# 7. The answer-file template still holds placeholders, not values.
# ---------------------------------------------------------------------------------------------
$script:Checks++

$answerToken = '{{GUEST_PASSWORD}}'
$templateRelative = 'Testbed/guest/autounattend.template.xml'
$templateFull = Join-Path $RepoRoot $templateRelative
$answerProblems = @()

if (-not (Test-Path -LiteralPath $templateFull)) {
    $answerProblems += "$templateRelative does not exist. Either the unattended install was removed - in which case delete this check and say so - or the template moved and this check now proves nothing."
}
else {
    $templateText = Get-Content -LiteralPath $templateFull -Raw

    if (-not $templateText.Contains($answerToken)) {
        $answerProblems += "$templateRelative no longer contains the $answerToken placeholder at all. A password had to come from somewhere for the install to work, so assume it is now in the file."
    }

    $doc = New-Object System.Xml.XmlDocument
    $parsed = $true
    try { $doc.LoadXml($templateText) }
    catch {
        $parsed = $false
        $answerProblems += "$templateRelative is not well-formed XML ($($_.Exception.Message)). Windows Setup would ignore it, and this check cannot inspect it."
    }

    if ($parsed) {
        # By local name, because the unattend schema puts every element in a default namespace.
        $secretNodes = @($doc.SelectNodes('//*') | Where-Object {
                $_.LocalName -eq 'Value' -and $_.ParentNode -and
                ($_.ParentNode.LocalName -eq 'Password' -or $_.ParentNode.LocalName -eq 'AdministratorPassword')
            })

        if ($secretNodes.Count -lt 2) {
            $answerProblems += "$templateRelative declares $($secretNodes.Count) password value(s). The template needs the local account's and the autologon's, so this check is no longer looking at what it thinks it is."
        }

        foreach ($node in $secretNodes) {
            if ($node.InnerText -ne $answerToken) {
                # Never the value: what this prints ends up in logs. The element's name is enough to find it.
                $answerProblems += ("A password value under <{0}> in {1} is not the {2} placeholder. Its content is deliberately not printed here. Put the placeholder back; Testbed/host/New-AnswerFile.ps1 fills it from the gitignored credential at build time." -f
                    $node.ParentNode.ParentNode.LocalName, $templateRelative, $answerToken)
            }
        }
    }
}

# A filled answer file must never be tracked. This asks git and not the disk: a filled one in ignored
# scratch is fine.
$committedAnswerFiles = @($tracked | Where-Object { [IO.Path]::GetFileName($_).ToLowerInvariant() -eq 'autounattend.xml' })
if ($committedAnswerFiles.Count -gt 0) {
    $answerProblems += ("A filled answer file is tracked: " + ($committedAnswerFiles -join ', ') +
        '. That file carries the guest password. It belongs in .work/ only - see Testbed/host/New-AnswerFile.ps1.')
}

if ($answerProblems.Count -gt 0) {
    Fail 'answer-file template holds placeholders, not values' (($answerProblems | Sort-Object -Unique) -join "`n        ")
}
else {
    Pass 'answer-file template holds placeholders, not values' "$templateRelative checked, no filled answer file tracked"
}

# ---------------------------------------------------------------------------------------------
# 8. The live-test settings template holds tokens only, and its fields are the example's.
# ---------------------------------------------------------------------------------------------
$script:Checks++

$exampleRelative = 'Testbed/live-test-settings.example.json'
$settingsTemplateRelative = 'Testbed/live-test-settings.template.json'
$rendererRelative = 'Testbed/host/New-LiveTestSettings.ps1'
$stagerRelative = 'Testbed/host/Publish-LiveTierPayload.ps1'
$settingsProblems = @()

# Every field of a settings object as (Path, Value), notes skipped, one block deep, which is all a
# settings file has. A value is only compared and never printed: it could be a real store's name.
function Get-SettingsLeaves($node, [string] $prefix) {
    $leaves = @()
    foreach ($p in $node.PSObject.Properties) {
        if ($p.Name.StartsWith('_')) { continue }
        $path = $p.Name
        if ($prefix) { $path = $prefix + '.' + $p.Name }
        if ($p.Value -is [System.Management.Automation.PSCustomObject]) { $leaves += Get-SettingsLeaves $p.Value $path }
        else { $leaves += [pscustomobject]@{ Path = $path; Value = $p.Value } }
    }
    return $leaves
}

function Read-SettingsJson([string] $relative) {
    $full = Join-Path $RepoRoot $relative
    if (-not (Test-Path -LiteralPath $full)) {
        $script:settingsProblems += "$relative does not exist. Either the rendered-settings route was removed - in which case delete this check and say so - or it moved and this check now proves nothing."
        return $null
    }
    try { return (Get-Content -LiteralPath $full -Raw | ConvertFrom-Json) }
    catch {
        $script:settingsProblems += "$relative is not valid JSON ($($_.Exception.Message))."
        return $null
    }
}

$exampleJson = Read-SettingsJson $exampleRelative
$settingsTemplateJson = Read-SettingsJson $settingsTemplateRelative
$testbedJson = Read-SettingsJson 'Testbed/testbed.json'

$templateLeaves = @()
if ($null -ne $exampleJson -and $null -ne $settingsTemplateJson) {
    $exampleLeaves = @(Get-SettingsLeaves $exampleJson '')
    $templateLeaves = @(Get-SettingsLeaves $settingsTemplateJson '')
    $examplePaths = @($exampleLeaves | ForEach-Object { $_.Path })
    $templatePaths = @($templateLeaves | ForEach-Object { $_.Path })

    $notInTemplate = @($examplePaths | Where-Object { $templatePaths -cnotcontains $_ })
    $notInExample = @($templatePaths | Where-Object { $examplePaths -cnotcontains $_ })
    if ($notInTemplate.Count -gt 0) {
        $settingsProblems += "$settingsTemplateRelative lacks field(s) the example has: $($notInTemplate -join ', '). The two must name the same fields - add the token, and teach $rendererRelative its rule."
    }
    if ($notInExample.Count -gt 0) {
        $settingsProblems += "$settingsTemplateRelative has field(s) the example does not: $($notInExample -join ', '). The example is the documented shape; add the field there first, or take it out of the template."
    }

    foreach ($leaf in $templateLeaves) {
        if (-not ($leaf.Value -is [string]) -or $leaf.Value -cne ('{{' + $leaf.Path + '}}')) {
            # The value is not printed - see Get-SettingsLeaves.
            $settingsProblems += "$settingsTemplateRelative field '$($leaf.Path)' is not the token for its own path. The template holds tokens and nothing else; its content is not printed here."
        }
    }
    foreach ($p in $settingsTemplateJson.PSObject.Properties) {
        if ($p.Name.StartsWith('_') -and $p.Value -is [string] -and $p.Value.Contains('{{')) {
            $settingsProblems += "$settingsTemplateRelative note '$($p.Name)' contains a double brace. A note that spells a token reads as an unreplaced one to anything scanning for them."
        }
    }
}

# The example is what a person copies, and it is public, so it may never hold a real address: every
# address in it - at any depth, in any list, in the notes as much as in the fields - must end in
# .invalid, which cannot resolve. Only where a wrong one stands is reported, never the address.
function Get-AddressLeaks($node, [string] $path) {
    $leaks = @()
    if ($null -eq $node) { return $leaks }
    if ($node -is [string]) {
        foreach ($m in [regex]::Matches($node, '[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+')) {
            if (-not $m.Value.EndsWith('.invalid', [System.StringComparison]::OrdinalIgnoreCase)) { $leaks += $path }
        }
        return $leaks
    }
    if ($node -is [System.Management.Automation.PSCustomObject]) {
        foreach ($p in $node.PSObject.Properties) {
            $child = $p.Name
            if ($path) { $child = $path + '.' + $p.Name }
            $leaks += Get-AddressLeaks $p.Value $child
        }
        return $leaks
    }
    if ($node -is [System.Array]) {
        for ($i = 0; $i -lt $node.Count; $i++) { $leaks += Get-AddressLeaks $node[$i] ('{0}[{1}]' -f $path, $i) }
    }
    return $leaks
}

$exampleAddressCount = 0
if ($null -ne $exampleJson) {
    $exampleRaw = Get-Content -LiteralPath (Join-Path $RepoRoot $exampleRelative) -Raw
    $exampleAddressCount = [regex]::Matches($exampleRaw, '[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+').Count
    foreach ($where in @(Get-AddressLeaks $exampleJson '' | Select-Object -Unique)) {
        $settingsProblems += "$exampleRelative '$where' holds an address outside the RFC 2606 .invalid domain. The example is committed to a public repository and must never name a real mailbox - use one under .invalid (the value is not printed here)."
    }
    if ($exampleAddressCount -eq 0) {
        $settingsProblems += "$exampleRelative holds no address at all, so the .invalid rule checks nothing - the example's hub is an address by design (tests hand it to NewDraft as one). Either the example changed shape or this pattern stopped matching."
    }
}

# A guest's values name exactly the template's fields: each guest's section of testbed.json, and the
# made-up guest's values. A block may be null (that guest has none) or a placeholder that waits to be
# read off the guest, but never another shape.
$topLevel = @($templateLeaves | ForEach-Object { ($_.Path -split '\.')[0] } | Select-Object -Unique)
$blocks = @($templateLeaves | Where-Object { $_.Path.Contains('.') } | ForEach-Object { ($_.Path -split '\.')[0] } | Select-Object -Unique)
function Get-GuestShapeProblems($values, [string] $where) {
    if (-not ($values -is [System.Management.Automation.PSCustomObject])) { return "$where is not an object." }
    $problems = @()
    $guestTop = @($values.PSObject.Properties | Where-Object { -not $_.Name.StartsWith('_') } | ForEach-Object { $_.Name })
    foreach ($name in @($topLevel | Where-Object { $guestTop -cnotcontains $_ })) { $problems += "$where lacks '$name'." }
    foreach ($name in @($guestTop | Where-Object { $topLevel -cnotcontains $_ })) { $problems += "$where has '$name', which the template does not." }

    foreach ($block in $blocks) {
        $value = ($values.PSObject.Properties | Where-Object { $_.Name -ceq $block }).Value
        if ($null -eq $value) { continue }
        if ($value -is [string] -and $value.StartsWith('<FILL')) { continue }
        if (-not ($value -is [System.Management.Automation.PSCustomObject])) {
            $problems += "$where.$block must be an object carrying every field, null, or a placeholder."
            continue
        }
        $want = @($templateLeaves | Where-Object { $_.Path.StartsWith($block + '.') } | ForEach-Object { $_.Path.Substring($block.Length + 1) })
        $have = @($value.PSObject.Properties | Where-Object { -not $_.Name.StartsWith('_') } | ForEach-Object { $_.Name })
        foreach ($name in @($want | Where-Object { $have -cnotcontains $_ })) { $problems += "$where.$block lacks '$name'." }
        foreach ($name in @($have | Where-Object { $want -cnotcontains $_ })) { $problems += "$where.$block has '$name', which the template does not." }
    }
    return $problems
}

$guestCount = 0
if ($null -ne $testbedJson -and $templateLeaves.Count -gt 0) {
    $section = $testbedJson.PSObject.Properties | Where-Object { $_.Name -ceq 'liveTestSettings' }
    if (-not $section -or -not ($section.Value -is [System.Management.Automation.PSCustomObject])) {
        $settingsProblems += "Testbed/testbed.json has no liveTestSettings object, so $rendererRelative has nothing to render from."
    }
    else {
        foreach ($guest in $section.Value.PSObject.Properties) {
            if ($guest.Name.StartsWith('_')) { continue }
            $guestCount++
            $settingsProblems += @(Get-GuestShapeProblems $guest.Value "Testbed/testbed.json liveTestSettings.$($guest.Name)")
        }
        if ($guestCount -eq 0) {
            $settingsProblems += "Testbed/testbed.json liveTestSettings names no guest, so this part of the check proves nothing."
        }
    }
}

# The made-up guest's values. T1/LiveTestSettingsTemplateTests and the self-test of
# New-LiveTestSettings.ps1 render the template with them, so they have a guest's shape and every
# address in them ends in .invalid.
$syntheticRelative = 'Testbed/live-test-settings.synthetic.json'
$syntheticJson = Read-SettingsJson $syntheticRelative
$syntheticAddressCount = 0
if ($null -ne $syntheticJson -and $templateLeaves.Count -gt 0) {
    $settingsProblems += @(Get-GuestShapeProblems $syntheticJson $syntheticRelative)
    $syntheticRaw = Get-Content -LiteralPath (Join-Path $RepoRoot $syntheticRelative) -Raw
    $syntheticAddressCount = [regex]::Matches($syntheticRaw, '[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+').Count
    foreach ($where in @(Get-AddressLeaks $syntheticJson '' | Select-Object -Unique)) {
        $settingsProblems += "$syntheticRelative '$where' holds an address outside the RFC 2606 .invalid domain. The synthetic guest is committed to a public repository and must name no real mailbox - use one under .invalid (the value is not printed here)."
    }
}

# The rendered file must land on a guest where the suite is built there.
$rendererText = $null
$stagerText = $null
foreach ($pair in @(@($rendererRelative, 'renderer'), @($stagerRelative, 'stager'))) {
    $full = Join-Path $RepoRoot $pair[0]
    if (-not (Test-Path -LiteralPath $full)) {
        $settingsProblems += "$($pair[0]) does not exist, so nothing proves where a rendered settings file lands on a guest."
        continue
    }
    if ($pair[1] -eq 'renderer') { $rendererText = Get-Content -LiteralPath $full -Raw }
    else { $stagerText = Get-Content -LiteralPath $full -Raw }
}
if ($null -ne $rendererText -and $null -ne $stagerText) {
    $rootPattern = '\$(?:script:)?GuestSourceRoot\s*=\s*''([^'']+)'''
    $rendererRoot = [regex]::Match($rendererText, $rootPattern)
    $stagerRoot = [regex]::Match($stagerText, $rootPattern)
    if (-not $rendererRoot.Success -or -not $stagerRoot.Success) {
        $settingsProblems += "Could not find `$GuestSourceRoot in both $rendererRelative and $stagerRelative - one of them changed shape, and this check no longer proves the rendered file lands where the suite is built."
    }
    elseif ($rendererRoot.Groups[1].Value -cne $stagerRoot.Groups[1].Value) {
        $settingsProblems += "$rendererRelative sends the rendered file under '$($rendererRoot.Groups[1].Value)', but $stagerRelative builds the suite under '$($stagerRoot.Groups[1].Value)'. The tier on the guest would not find its settings."
    }
}

# A real settings file names real stores. None may be tracked, wherever it was copied to.
$trackedSettings = @($tracked | Where-Object { [IO.Path]::GetFileName($_).ToLowerInvariant() -eq 'live-test-settings.json' })
if ($trackedSettings.Count -gt 0) {
    $settingsProblems += ("A live-test-settings.json is tracked: " + ($trackedSettings -join ', ') +
        '. That file names real stores. Rendered ones belong in .work/, and the real one only in the gitignored live-fixtures directory.')
}

if ($settingsProblems.Count -gt 0) {
    Fail 'live-test settings template holds tokens only, with the example''s fields' (($settingsProblems | Sort-Object -Unique) -join "`n        ")
}
else {
    Pass 'live-test settings template holds tokens only, with the example''s fields' "$($templateLeaves.Count) token(s) matching $exampleRelative, $guestCount guest section(s) in testbed.json and the synthetic guest of the same shape, the guest root agreeing with the stager, $exampleAddressCount address(es) in the example and $syntheticAddressCount in the synthetic guest all under .invalid, no live-test-settings.json tracked"
}

# ---------------------------------------------------------------------------------------------
# 9. Every guest script that writes calls the guest guard - and calls it before its first write.
# ---------------------------------------------------------------------------------------------
$script:Checks++

# What counts as a write. The subject is the machine and the mailbox, never files: every script here
# writes its own log, and a log on the wrong machine harms nothing. A script writes when a statement
# that runs at script level - or a function of the same file that it calls, followed through further
# calls - does one of the things in $guardWriteCommands, or: New-Item / Remove-Item / Set-Item /
# Rename-Item / Move-Item / Copy-Item / Clear-Item with a literal registry path; reg.exe
# add/delete/import/restore/load/unload/copy; New-Object -ComObject Outlook.*; the .NET registry
# methods in $guardRegistryMembers; GetActiveObject on Outlook; or the corpus tool's literal
# '--execute'.
#
# An Outlook COM session counts, whether or not it only reads. A store is renamed by
# `$root.Name = $DisplayName`, which cannot be told from any other assignment by reading the script.
# The session that makes it possible can be seen, and on a person's own PC it would open the real
# profile.
#
# What counts as the guard. A call to Assert-TestbedGuest (OutlookMapiInterop.ps1, which the file must
# dot-source first), to Assert-TestbedGuestIdentity (ScriptHelpers.ps1, which the file must dot-source
# first, or a copy the file itself defines, in a script that travels alone) or to
# Assert-TestbedGuestLocal (which the file itself defines). Each definition must read $env:USERNAME
# and throw: a guard that does neither would satisfy every call to it and guard nothing.
#
# Before the first write. Statements are walked in source order, with calls into the same file's
# functions expanded where they happen, and the guard must come first. Branches are not evaluated: a
# write before the guard fails even if its branch would not run, and a guard inside a branch counts
# even if that branch would not run. So call the guard outside any branch.
#
# What it cannot see: a registry path held in a variable and handed to New-Item or Remove-Item (the
# value writes beside it are seen); functions from a dot-sourced file, other than the shared Outlook
# session helpers named in $guardWriteCommands; and what a program does once it is started with the
# call operator or [Diagnostics.Process]::Start, such as the mail server that Set-AccountSignature.ps1
# starts to write a signature.

$guardWriteCommands = @{
    'New-ItemProperty' = 'a registry write'; 'Set-ItemProperty' = 'a registry write'
    'Remove-ItemProperty' = 'a registry write'; 'Rename-ItemProperty' = 'a registry write'
    'Clear-ItemProperty' = 'a registry write'; 'Copy-ItemProperty' = 'a registry write'
    'Move-ItemProperty' = 'a registry write'
    'Invoke-WithOutlookSession' = 'an Outlook COM session'; 'Connect-RunningOutlook' = 'an Outlook COM session'
    'Start-Process' = 'a process launch (Outlook, an installer)'; 'Stop-Process' = 'a process kill'
    'taskkill' = 'a process kill'; 'taskkill.exe' = 'a process kill'
    'Register-ScheduledTask' = 'a scheduled task'; 'Unregister-ScheduledTask' = 'a scheduled task'
    'Set-ScheduledTask' = 'a scheduled task'; 'schtasks' = 'a scheduled task'; 'schtasks.exe' = 'a scheduled task'
    'New-Service' = 'a service'; 'Set-Service' = 'a service'; 'Remove-Service' = 'a service'
    'Start-Service' = 'a service'; 'Stop-Service' = 'a service'; 'Restart-Service' = 'a service'
    'sc.exe' = 'a service'
    'Set-WinUserLanguageList' = 'a locale setting'; 'Set-WinSystemLocale' = 'a locale setting'
    'Set-Culture' = 'a locale setting'; 'Set-WinHomeLocation' = 'a locale setting'
    'Set-WinUILanguageOverride' = 'a locale setting'; 'Set-WinDefaultInputMethodOverride' = 'a locale setting'
    'Set-TimeZone' = 'a locale setting'
    'powercfg' = 'a power setting'; 'powercfg.exe' = 'a power setting'
    'msiexec' = 'an installer'; 'msiexec.exe' = 'an installer'
}
$guardItemCommands = @('New-Item', 'Remove-Item', 'Set-Item', 'Rename-Item', 'Move-Item', 'Copy-Item', 'Clear-Item')
$guardRegistryMembers = @('SetValue', 'DeleteValue', 'CreateSubKey', 'DeleteSubKey', 'DeleteSubKeyTree')
$guardNames = @('Assert-TestbedGuest', 'Assert-TestbedGuestIdentity', 'Assert-TestbedGuestLocal')

# Scripts that write without a guard, each as @{ Path = ...; Why = ... }. An entry whose script has the
# guard, writes nothing or does not exist fails the check, so that the list holds only what is true.
$guardExemptions = @()

# Walks an AST in source order, expanding calls into the same file's functions where they happen, and
# records the first guard, the first write and the first dot-source of each shared file, each with its
# position in that walk. $State is shared by the whole recursion; $Chain keeps a function from
# expanding into itself; $Pure remembers the functions in whose body nothing was found.
function Invoke-GuardWalk {
    param($Ast, [hashtable] $Functions, [hashtable] $State, [string[]] $Chain, [hashtable] $Pure)

    $before = $State.Events
    $nodes = @($Ast.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.CommandAst] -or
                $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -or
                # Of the strings and the parameters only the corpus tool's switch counts. Taking the others
                # too would sort them, and climb their parents, for nothing.
                ($n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.Value -ceq '--execute') -or
                ($n -is [System.Management.Automation.Language.CommandParameterAst] -and $n.ParameterName -ceq '-execute')
            }, $true) | Sort-Object { $_.Extent.StartOffset })

    foreach ($node in $nodes) {
        if ($null -ne $State.Guard -and $null -ne $State.Write -and $null -ne $State.Interop -and $null -ne $State.Helpers) { return }

        # A nested function's body runs only when it is called, and a call is expanded where it happens.
        $inner = $false
        $p = $node.Parent
        while ($null -ne $p -and -not [object]::ReferenceEquals($p, $Ast)) {
            if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $inner = $true; break }
            $p = $p.Parent
        }
        if ($inner) { continue }

        $kind = $null
        $what = $null
        $line = $node.Extent.StartLineNumber
        if ($node -is [System.Management.Automation.Language.CommandAst]) {
            $name = $node.GetCommandName()
            if ($node.InvocationOperator -eq 'Dot' -and $node.Extent.Text -match 'OutlookMapiInterop\.ps1') {
                $kind = 'interop'; $what = 'the dot-source of OutlookMapiInterop.ps1'
            }
            elseif ($node.InvocationOperator -eq 'Dot' -and $node.Extent.Text -match 'ScriptHelpers\.ps1') {
                $kind = 'helpers'; $what = 'the dot-source of ScriptHelpers.ps1'
            }
            elseif (-not $name) { continue }
            else {
                $texts = @($node.CommandElements | Select-Object -Skip 1 | ForEach-Object { $_.Extent.Text.Trim('''', '"') })
                if ($guardNames -contains $name) {
                    $kind = 'guard'; $what = $name
                }
                elseif ($guardWriteCommands.ContainsKey($name)) {
                    $kind = 'write'; $what = "$name ($($guardWriteCommands[$name]))"
                }
                elseif ($guardItemCommands -contains $name -and @($texts | Where-Object { $_ -match '^(HK[A-Z_]*:|HKEY_|Registry::|Microsoft\.PowerShell\.Core\\Registry::)' }).Count -gt 0) {
                    $kind = 'write'; $what = "$name on a registry path (a registry write)"
                }
                elseif (@('reg', 'reg.exe') -contains $name -and $texts.Count -gt 0 -and @('add', 'delete', 'import', 'restore', 'load', 'unload', 'copy') -contains $texts[0].ToLowerInvariant()) {
                    $kind = 'write'; $what = "reg $($texts[0]) (a registry write)"
                }
                elseif ($name -eq 'New-Object' -and ($node.Extent.Text -match '(?i)-ComObject\s+[''"]?Outlook\.')) {
                    $kind = 'write'; $what = 'New-Object -ComObject Outlook.* (an Outlook COM session)'
                }
                elseif ($Functions.ContainsKey($name) -and $Chain -notcontains $name -and -not $Pure.ContainsKey($name.ToLowerInvariant())) {
                    $mark = $State.Events
                    Invoke-GuardWalk -Ast $Functions[$name].Body -Functions $Functions -State $State -Chain (@($Chain) + $name) -Pure $Pure
                    if ($State.Events -eq $mark) { $Pure[$name.ToLowerInvariant()] = $true }
                    continue
                }
            }
        }
        elseif ($node -is [System.Management.Automation.Language.InvokeMemberExpressionAst]) {
            $member = $node.Member.Extent.Text.Trim('''', '"')
            if ($guardRegistryMembers -contains $member) {
                $kind = 'write'; $what = ".$member() (a .NET registry write)"
            }
            elseif ($member -eq 'GetActiveObject' -and $node.Extent.Text -match '(?i)Outlook\.') {
                $kind = 'write'; $what = 'GetActiveObject(Outlook.*) (an Outlook COM session)'
            }
        }
        elseif ($node -is [System.Management.Automation.Language.CommandParameterAst]) {
            if ($node.ParameterName -ceq '-execute') { $kind = 'write'; $what = "--execute handed to the corpus tool (mailbox items)" }
        }
        elseif ($node.Value -ceq '--execute') {
            $kind = 'write'; $what = "'--execute' handed to the corpus tool (mailbox items)"
        }

        if ($null -eq $kind) { continue }
        $State.Events++
        if ($Chain.Count -gt 0) { $what = "$what, reached through $($Chain -join ' -> ')" }
        $event = [pscustomobject]@{ Seq = $State.Events; What = $what; Line = $line }
        if ($kind -eq 'guard' -and $null -eq $State.Guard) { $State.Guard = $event }
        if ($kind -eq 'write' -and $null -eq $State.Write) { $State.Write = $event }
        if ($kind -eq 'interop' -and $null -eq $State.Interop) { $State.Interop = $event }
        if ($kind -eq 'helpers' -and $null -eq $State.Helpers) { $State.Helpers = $event }
    }
}

$guardProblems = @()
$guardedWriters = @()
$nonWriters = @()
$declaredGaps = @()
$guestDir = Join-Path $RepoRoot 'Testbed\guest'
$guestScripts = @(Get-ChildItem -LiteralPath $guestDir -Filter '*.ps1' -File -ErrorAction SilentlyContinue | Sort-Object Name)
if ($guestScripts.Count -eq 0) {
    $guardProblems += 'No scripts found under Testbed/guest/ - either they moved or this check is switched off.'
}

# The shared guards themselves, first: every call below trusts them.
$interopPath = Join-Path $guestDir 'OutlookMapiInterop.ps1'
if (-not (Test-Path -LiteralPath $interopPath)) {
    $guardProblems += 'Testbed/guest/OutlookMapiInterop.ps1 does not exist, so Assert-TestbedGuest is defined nowhere and every script calling it fails - or this check is out of date.'
}
else {
    $interopAst = [System.Management.Automation.Language.Parser]::ParseFile($interopPath, [ref]$null, [ref]$null)
    $sharedGuard = @($interopAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Assert-TestbedGuest' }, $true))
    if ($sharedGuard.Count -ne 1 -or $sharedGuard[0].Body.Extent.Text -notmatch '\$env:USERNAME' -or $sharedGuard[0].Body.Extent.Text -notmatch '\bthrow\b') {
        $guardProblems += 'Assert-TestbedGuest in Testbed/guest/OutlookMapiInterop.ps1 is missing, duplicated, or no longer both reads $env:USERNAME and throws. Every guarded call site trusts it; a gutted guard passes them all while guarding nothing.'
    }
}
$helpersPath = Join-Path $guestDir 'ScriptHelpers.ps1'
if (-not (Test-Path -LiteralPath $helpersPath)) {
    $guardProblems += 'Testbed/guest/ScriptHelpers.ps1 does not exist, so Assert-TestbedGuestIdentity is defined nowhere and every script calling it fails - or this check is out of date.'
}
else {
    $helpersAst = [System.Management.Automation.Language.Parser]::ParseFile($helpersPath, [ref]$null, [ref]$null)
    $sharedIdentity = @($helpersAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Assert-TestbedGuestIdentity' }, $true))
    if ($sharedIdentity.Count -ne 1 -or $sharedIdentity[0].Body.Extent.Text -notmatch '\$env:USERNAME' -or $sharedIdentity[0].Body.Extent.Text -notmatch '\bthrow\b') {
        $guardProblems += 'Assert-TestbedGuestIdentity in Testbed/guest/ScriptHelpers.ps1 is missing, duplicated, or no longer both reads $env:USERNAME and throws. Every guarded call site trusts it; a gutted guard passes them all while guarding nothing.'
    }
}

$exemptionIndex = @{}
foreach ($e in $guardExemptions) { $exemptionIndex[$e.Path.ToLowerInvariant()] = $e }
$seenExemptions = @{}

foreach ($file in $guestScripts) {
    $rel = 'Testbed/guest/' + $file.Name
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$parseErrors)
    if ($parseErrors -and $parseErrors.Count -gt 0) { continue }   # check 5 reports it

    $functions = @{}
    foreach ($fd in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        $functions[$fd.Name] = $fd
    }
    $walk = @{ Events = 0; Guard = $null; Write = $null; Interop = $null; Helpers = $null }
    Invoke-GuardWalk -Ast $ast -Functions $functions -State $walk -Chain @() -Pure @{}

    $problem = $null
    if ($null -eq $walk.Write) {
        # Nothing this check recognises as a write. That it is guarded all the same is worth saying.
        if ($null -ne $walk.Guard) { $nonWriters += "$($file.Name) (guarded)" } else { $nonWriters += $file.Name }
    }
    elseif ($null -eq $walk.Guard) {
        $problem = "$rel writes - first $($walk.Write.What), line $($walk.Write.Line) - and never calls the guest guard. Dot-source OutlookMapiInterop.ps1 and call Assert-TestbedGuest before anything touches the machine, as Set-DefaultOutlookProfile.ps1 does."
    }
    elseif ($walk.Write.Seq -lt $walk.Guard.Seq) {
        $problem = "$rel calls the guard, but only after it first writes: $($walk.Write.What), line $($walk.Write.Line), comes before $($walk.Guard.What), line $($walk.Guard.Line). A guard that runs after a write has already failed."
    }
    elseif ($walk.Guard.What -like 'Assert-TestbedGuestIdentity*') {
        # The shared guard, or a copy of it in a script that travels alone. A copy must be a real one.
        $copy = $functions['Assert-TestbedGuestIdentity']
        if ($null -ne $copy) {
            if ($copy.Body.Extent.Text -notmatch '\$env:USERNAME' -or $copy.Body.Extent.Text -notmatch '\bthrow\b') {
                $problem = "$rel calls Assert-TestbedGuestIdentity, and its own copy of it no longer both reads `$env:USERNAME and throws."
            }
        }
        elseif ($null -eq $walk.Helpers -or $walk.Helpers.Seq -gt $walk.Guard.Seq) {
            $problem = "$rel calls Assert-TestbedGuestIdentity without first dot-sourcing ScriptHelpers.ps1, which is where it is defined - at run time that is a 'not recognized' error rather than a refusal."
        }
    }
    elseif ($walk.Guard.What -like 'Assert-TestbedGuestLocal*') {
        # A guard of the script's own must be a real one.
        $local = $functions['Assert-TestbedGuestLocal']
        if ($null -eq $local -or $local.Body.Extent.Text -notmatch '\$env:USERNAME' -or $local.Body.Extent.Text -notmatch '\bthrow\b') {
            $problem = "$rel calls Assert-TestbedGuestLocal, and its own definition of it is missing or no longer both reads `$env:USERNAME and throws."
        }
    }
    elseif ($null -eq $walk.Interop -or $walk.Interop.Seq -gt $walk.Guard.Seq) {
        $problem = "$rel calls Assert-TestbedGuest without first dot-sourcing OutlookMapiInterop.ps1, which is where it is defined - at run time that is a 'not recognized' error rather than a refusal."
    }

    $exemption = $exemptionIndex[$rel.ToLowerInvariant()]
    if ($null -ne $exemption) {
        $seenExemptions[$rel.ToLowerInvariant()] = $true
        if ($null -eq $problem) {
            $guardProblems += "$rel is declared an unguarded writer in `$guardExemptions, and it no longer is one - it is guarded, or it stopped writing. Delete its entry: the list only shrinks."
        }
        else {
            $declaredGaps += $file.Name
        }
        continue
    }
    if ($null -ne $problem) { $guardProblems += $problem }
    elseif ($null -ne $walk.Write) { $guardedWriters += $file.Name }
}

foreach ($e in $guardExemptions) {
    if (-not $seenExemptions.ContainsKey($e.Path.ToLowerInvariant())) {
        $guardProblems += "$($e.Path) is declared in `$guardExemptions and does not exist. Delete its entry."
    }
}

if ($guardProblems.Count -gt 0) {
    Fail 'every guest script that writes calls the guest guard first' (($guardProblems | Sort-Object -Unique) -join "`n        ")
}
else {
    $gapText = 'no declared exemption - every writer is guarded'
    if ($declaredGaps.Count -gt 0) { $gapText = "$($declaredGaps.Count) KNOWN UNGUARDED writer(s), each declared with its reason in `$guardExemptions: $($declaredGaps -join ', ')" }
    Pass 'every guest script that writes calls the guest guard first' ("$($guardedWriters.Count) writer(s) guarded before their first write ($($guardedWriters -join ', ')); $($nonWriters.Count) with no write this check recognises ($($nonWriters -join ', ')); $gapText")
}

# ---------------------------------------------------------------------------------------------

Write-Host ''
if ($script:Failures.Count -gt 0) {
    Write-Host "FAILED $($script:Failures.Count) of $($script:Checks) check(s):" -ForegroundColor Red
    foreach ($f in $script:Failures) {
        Write-Host ''
        Write-Host "  $f" -ForegroundColor Red
    }
    Write-Host ''
    exit 1
}

Write-Host "All $($script:Checks) testbed checks passed." -ForegroundColor Green
exit 0
