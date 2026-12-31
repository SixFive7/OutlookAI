# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Fails when a PowerShell script in this repository would break under Windows PowerShell 5.1 -
    the PowerShell that ships with Windows, and the only one the test guests have.

.DESCRIPTION
    DECIDED 2026-09-24 (Q78): every script here runs on the Windows PowerShell 5.1 that ships with
    Windows as well as on PowerShell 7, so that nothing has to be installed on a guest. Until then
    CI and the documentation ran everything under pwsh 7, and three different 5.1-only failures
    reached the tree unnoticed - each one passes every pwsh run and fails the moment 5.1 runs it.
    This script fails the build on all three, statically, in every .ps1, .psm1 and .psd1 that git
    tracks, plus any untracked one git does not ignore, so a new script is checked in the commit
    that adds it.

    1. $PSScriptRoot, $PSCommandPath OR $MyInvocation IN THE SCRIPT'S param() BLOCK. Windows
       PowerShell 5.1 leaves all three EMPTY while an advanced script's param() defaults are
       evaluated - under -File, and when it is dot-sourced - so a default built from one throws
       before the script runs, or quietly points somewhere else. Measured 2026-09-24:
       check-pinned-constants.ps1 died under powershell.exe -File on
       ParameterArgumentValidationErrorEmptyStringNotAllowed. A plain script happens to get them,
       but one [CmdletBinding()] or [Parameter()] makes it advanced, so the pattern is refused
       outright. The fix: leave the parameter bare and set the default in the body, behind
       $PSBoundParameters.ContainsKey, as every guard here does.

    2. NON-ASCII BYTES IN A FILE WITH NO BYTE ORDER MARK. Windows PowerShell 5.1 reads a script
       that has no BOM in the machine's ANSI code page, so UTF-8 text in it arrives mangled -
       harmless in a comment, a wrong value in a string, and a parse error when a mangled byte
       happens to be one of the quotes or dashes PowerShell treats as syntax. PowerShell 7 assumes
       UTF-8 and never shows the problem. Keep scripts ASCII, or save them as UTF-8 WITH a BOM.

    3. A NATIVE PROGRAM'S STDERR REDIRECTED UNDER 'Stop'. With $ErrorActionPreference = 'Stop',
       Windows PowerShell 5.1 turns the first line a native program writes to a redirected stderr
       - 2>$null, 2>&1 and *> alike - into a terminating NativeCommandError, so one warning or
       progress line ends the script before its exit code can be read. oscdimg died that way on its
       own "0% complete". PowerShell 7 does not. Measured 2026-09-24.
       The redirection does not have to sit on the program itself: one on a function, a script
       block or a script that runs it reaches it just the same (measured), so this check also
       follows a redirected call into the functions of the same file and the script blocks it runs.
       In a file that sets 'Stop', such a call is accepted only when the preference is not 'Stop'
       where it runs - it sits in a script block handed to a function of the same file that sets
       $ErrorActionPreference to 'Continue' (the Invoke-NativeCommand restated in the scripts that
       need one is the model), or an assignment of 'Continue' precedes it in its own function or
       script block - AND a try encloses it. The try is not decoration: under 'Continue' without
       one, "the program was not found at all" is demoted to a printed message and the caller goes
       on to read a stale $LASTEXITCODE. Measured in both shells. Anything else needs the marker
       on its line or the line above, with the reason:
           # ps51-native-stderr-ok: <why this call cannot die under 5.1>

       UNDER Testbed/ AND Tools/ THE REDIRECTION IS NOT NEEDED, so there EVERY call to a program
       counts - bare, through &, piped or captured, redirected or not - and is held to the same
       rule. Those scripts run behind a redirection or in a remoting host: the guest wrapper
       Testbed/guest/Register-InteractiveTask.ps1 puts around its work ends in *>&1, PowerShell
       Direct is a remoting host, and a host script is as likely to be run by an agent from a job
       or with its output redirected. Measured 2026-09-27 under Windows PowerShell 5.1 with
       'Stop', a program writing one line to stderr: in a plain console only the redirected call
       died; inside that wrapper's shape, and in a Start-Job job (the ServerRemoteHost PowerShell
       Direct also uses), the piped, the bare, the & and the captured call died as well. "A
       program" is read narrowly there, so the rule stays quiet where it cannot fire: a command
       that is not a function of the file, a cmdlet or an alias, and not a .ps1 - a script runs
       PowerShell, and its own calls are checked in its own file - and not a variable the file
       only ever gives a script block (a [scriptblock] parameter, or $x = { ... }). Any other
       variable or expression it runs is taken for a program.

    DOT-SOURCED FILES ARE FOLLOWED (Q166 (b), decision 215 (a)). A helper defined in a file the
       script dot-sources, in either form this repository writes -
           . (Join-Path $PSScriptRoot '<path>')        . "$PSScriptRoot\<path>"
       - counts for check 3 as one of the script's own functions, one dot-source deep and then the
       files that file dot-sources: a script block handed to the shared Invoke-NativeCommand of
       Testbed/guest/ScriptHelpers.ps1 runs under its 'Continue', as one handed to a copy in the
       same file always did.

    4. A SHARED HELPER RESTATED. The helpers the scripts share have one copy, in
       Testbed/guest/ScriptHelpers.ps1 - and the host's VM pool and lease helpers in
       Testbed/host/TestbedPool.ps1 and TestbedLeasePath.ps1, and the add-in build's guards in
       Testbed/host/AddInBuild.ps1, which only host and Tools/ scripts dot-source -
       and a script that uses one dot-sources that file. A script
       that must reach a machine on its own - on the answer volume, or copied to a VM as a single
       file - keeps its own copy, says so on a line of its own,
           # travels-alone: <how it reaches the machine>
       and its copy must be the shared text exactly. Any other copy fails, and so does a copy in a
       script that dot-sources the shared file as well - a copy defined inside one of the script's
       functions, as a self-test's helpers are, as much as one at its top. Copies not folded yet are listed below,
       each with the step that folds it; they are reported, and an entry for a script that no
       longer restates anything fails, so the list only shrinks.
       A travelling script's self-test runs in a whole checkout, never on the machine the script travels
       to, so it may dot-source the shared file inside Invoke-SelfTest, and only there. Then the script
       keeps the copies its work on the machine needs and none of the self-test's own (*SelfTest*), and a
       shared function it calls outside Invoke-SelfTest without a copy fails: the self-test finds that
       one, and the machine does not.

    5. TWO TYPED catch CLAUSES BESIDE A GENERAL ONE, on one try. Windows PowerShell 5.1 takes the wrong
       clause once it has compiled the function: measured 2026-12-28 on 5.1.26100, an IOException
       went to the general clause for the first 46 calls and from then on to
       catch [System.IO.DirectoryNotFoundException], a type it is not. So a run's clean-up left a
       file in use without reporting it, and only the self-test on the build VM showed it. One clause
       that names both types - catch [A], [B] { ... } - was right in 400 of 400 calls, as was one
       typed clause beside a general one; PowerShell 7 never went wrong.

    AND A SCRIPT THAT DOES NOT PARSE FAILS. Under 5.1 that is what PowerShell 7-only syntax - a
    ternary, ??, && or || between pipelines - looks like, which is one reason the release runs this
    script under both shells.

    WHAT IT CANNOT SEE, stated rather than implied. How a script is RUN is not in its text: a
    redirection applied by whatever runs it reaches every native call inside it, and so does a
    host that captures stderr without being asked (measured 2026-09-24, and again 2026-09-27 for
    every call shape - check 3). Under Testbed/ and Tools/ check 3 therefore assumes that host
    and holds every program call to the helper; a script anywhere else is judged by its own
    redirections only, so one of those run from a job or behind *>&1 is not protected by this
    check. A program started by a helper defined in another file is a call it can see only when the
    script dot-sources that file in one of the two forms above; a path built any other way is not
    followed. Nor does it read a script that is dot-sourced into one that sets 'Stop' as if it set
    'Stop' itself.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.EXAMPLE
    pwsh -File Tools/Checks/check-powershell-51.ps1
    powershell -NoProfile -File Tools/Checks/check-powershell-51.ps1
#>
[CmdletBinding()]
param(
    [string] $RepoRoot
)
# Defaults that need $PSScriptRoot are set HERE, not in param() - check 1 below says why.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'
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

# Every program call goes through Invoke-NativeCommand, so that Windows PowerShell 5.1 cannot end
# the script on a program's first stderr line (Q78). It is one of the helpers the scripts share,
# dot-sourced from Testbed/guest/ScriptHelpers.ps1 (Q166 (b), decision 215 (a)), which says why.
. (Join-Path $PSScriptRoot '..\..\Testbed\guest\ScriptHelpers.ps1')

# ---------------------------------------------------------------------------------------------
# The syntax tree, in terms this script needs.
# ---------------------------------------------------------------------------------------------
$script:AllowMarker = '#\s*ps51-native-stderr-ok:\s*\S.{9,}'

# Aliases PowerShell resolves before it looks for any program, identical in 5.1 and 7 (read from
# both shells 2026-09-24). Deliberately not curl, wget or sc: those are cmdlets in 5.1 and
# programs in 7.
$script:BuiltInAliases = @('%', '?', 'foreach', 'where', 'select', 'sort', 'echo', 'measure',
    'group', 'tee', 'write', 'cat', 'type', 'ls', 'dir', 'diff')

function Get-EnclosingScriptBlock($node) {
    $p = $node.Parent
    while ($null -ne $p -and -not ($p -is [System.Management.Automation.Language.ScriptBlockAst])) { $p = $p.Parent }
    return $p
}

function Test-InsideTryBody($node) {
    $child = $node
    $p = $node.Parent
    while ($null -ne $p) {
        if ($p -is [System.Management.Automation.Language.TryStatementAst] -and [object]::ReferenceEquals($p.Body, $child)) { return $true }
        $child = $p
        $p = $p.Parent
    }
    return $false
}

function Get-ErrorRedirection($command) {
    foreach ($r in $command.Redirections) {
        if ($r.FromStream -eq [System.Management.Automation.Language.RedirectionStream]::Error -or
            $r.FromStream -eq [System.Management.Automation.Language.RedirectionStream]::All) { return $r }
    }
    return $null
}

# 'native' for a program or anything this file cannot see into (a script path, a variable, an
# expression); 'function' for a function defined in this file; 'scriptblock' for & { ... };
# 'powershell' for a cmdlet or module function, recognised by its Verb-Noun name or as one of the
# aliases above.
function Get-CommandKind($command, $context) {
    if ($command.CommandElements[0] -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { return 'scriptblock' }
    $name = $command.GetCommandName()
    if (-not $name) { return 'native' }
    if ($context.Functions.ContainsKey($name.ToLowerInvariant())) { return 'function' }
    if ($script:BuiltInAliases -contains $name) { return 'powershell' }
    if ($name -match '^[A-Za-z]+-[A-Za-z0-9]+$') { return 'powershell' }
    return 'native'
}

# A function of this file that sets 'Continue' in its own scope: what a script block handed to it
# runs under. HasTry says whether it also holds the try that keeps a missing program loud.
function Get-RelaxingFunction([string] $name, $context) {
    $key = $name.ToLowerInvariant()
    if (-not $context.Functions.ContainsKey($key)) { return $null }
    foreach ($f in $context.Functions[$key]) {
        $relaxes = @($context.Assignments | Where-Object { $_.Relaxes -and [object]::ReferenceEquals($_.Scope, $f.Body) }).Count -gt 0
        if ($relaxes) {
            $hasTry = $null -ne $f.Body.Find({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $true)
            return [pscustomobject]@{ Name = $f.Name; HasTry = $hasTry }
        }
    }
    return $null
}

# What the preference is where $command runs, as far as the text can say. Walks outward: in each
# function or script block, the nearest assignment BEFORE the call decides; a script block handed
# to a relaxing function of this file runs under that function's 'Continue'. A function boundary
# ends the walk - a function runs whenever it is called, which in a file that sets 'Stop' is after
# it did - and so does the top of the file. $null means 'Stop' governs the call.
function Get-Relaxation($command, $context) {
    $node = $command
    while ($null -ne $node) {
        if ($node -is [System.Management.Automation.Language.ScriptBlockAst]) {
            $before = @($context.Assignments | Where-Object {
                    [object]::ReferenceEquals($_.Scope, $node) -and $_.Ast.Extent.EndOffset -le $command.Extent.StartOffset
                } | Sort-Object { $_.Ast.Extent.StartOffset })
            if ($before.Count -gt 0) {
                $last = $before[$before.Count - 1]
                if ($last.Relaxes) {
                    return [pscustomobject]@{
                        Kind = "an assignment of 'Continue' in its own scope"
                        By   = "the assignment at line $($last.Ast.Extent.StartLineNumber)"
                        Loud = (Test-InsideTryBody $command)
                    }
                }
                return $null
            }
            $holder = $node.Parent
            if ($holder -is [System.Management.Automation.Language.ScriptBlockExpressionAst] -and
                $holder.Parent -is [System.Management.Automation.Language.CommandAst] -and
                -not [object]::ReferenceEquals($holder.Parent.CommandElements[0], $holder)) {
                $caller = $holder.Parent
                $callee = $caller.GetCommandName()
                if ($callee) {
                    $relaxing = Get-RelaxingFunction $callee $context
                    if ($null -ne $relaxing) {
                        return [pscustomobject]@{
                            Kind = $relaxing.Name
                            By   = "$($relaxing.Name), line $($caller.Extent.StartLineNumber)"
                            Loud = ($relaxing.HasTry -or (Test-InsideTryBody $caller))
                        }
                    }
                }
            }
            if ($node.Parent -is [System.Management.Automation.Language.FunctionDefinitionAst]) { return $null }
        }
        $node = $node.Parent
    }
    return $null
}

# The native calls a redirection on $command reaches without being written on them: inside the
# script block it runs, the script blocks handed to it, and the functions of this file it calls,
# transitively. Calls that carry their own redirection are judged on their own and skipped here.
function Get-ReachedNativeCall($command, $context, $visited) {
    $reached = New-Object System.Collections.ArrayList
    $bodies = New-Object System.Collections.ArrayList
    $kind = Get-CommandKind $command $context
    if ($kind -eq 'scriptblock') { $null = $bodies.Add($command.CommandElements[0].ScriptBlock) }
    if ($kind -eq 'function') {
        foreach ($f in $context.Functions[$command.GetCommandName().ToLowerInvariant()]) {
            if ($visited.Add($f)) { $null = $bodies.Add($f.Body) }
        }
    }
    for ($i = 1; $i -lt $command.CommandElements.Count; $i++) {
        $element = $command.CommandElements[$i]
        if ($element -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $null = $bodies.Add($element.ScriptBlock) }
    }
    foreach ($body in $bodies) {
        foreach ($inner in $body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $innerKind = Get-CommandKind $inner $context
            if ($innerKind -eq 'native') {
                if ($null -ne (Get-ErrorRedirection $inner)) { continue }
                if ($null -eq (Get-Relaxation $inner $context)) { $null = $reached.Add($inner) }
            }
            elseif ($innerKind -eq 'function') {
                foreach ($r in (Get-ReachedNativeCall $inner $context $visited)) { $null = $reached.Add($r) }
            }
        }
    }
    return , $reached
}

function Format-Command($command) {
    $text = ($command.Extent.Text -replace '\s+', ' ').Trim()
    if ($text.Length -gt 110) { $text = $text.Substring(0, 107) + '...' }
    return $text
}

function Test-HasMarker($command, [string[]] $lines) {
    $line = $command.Extent.StartLineNumber
    foreach ($n in @($line, ($line - 1))) {
        if ($n -ge 1 -and $n -le $lines.Count -and $lines[$n - 1] -match $script:AllowMarker) { return $true }
    }
    return $false
}

# Every file parsed once, by full path: a helper file several scripts dot-source is read once.
$script:ParsedFiles = @{}

function Get-ParsedFile([string] $Path) {
    if (-not $script:ParsedFiles.ContainsKey($Path)) {
        $parseTokens = $null
        $parseErrors = $null
        $script:ParsedFiles[$Path] = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref] $parseTokens, [ref] $parseErrors)
    }
    return $script:ParsedFiles[$Path]
}

# The relative path a dot-source names, in the two forms this repository writes; $null for any other.
#   . (Join-Path $PSScriptRoot '<path>')        . "$PSScriptRoot\<path>"
function Get-DotSourceRelativePath($command) {
    if ($command.CommandElements.Count -ne 1) { return $null }
    $target = $command.CommandElements[0]
    if ($target -is [System.Management.Automation.Language.ParenExpressionAst]) {
        $pipeline = $target.Pipeline
        if ($pipeline -is [System.Management.Automation.Language.PipelineAst] -and $pipeline.PipelineElements.Count -eq 1) {
            $join = $pipeline.PipelineElements[0]
            if ($join -is [System.Management.Automation.Language.CommandAst] -and $join.GetCommandName() -eq 'Join-Path' -and
                $join.CommandElements.Count -eq 3 -and
                $join.CommandElements[1] -is [System.Management.Automation.Language.VariableExpressionAst] -and
                $join.CommandElements[1].VariablePath.UserPath -eq 'PSScriptRoot' -and
                $join.CommandElements[2] -is [System.Management.Automation.Language.StringConstantExpressionAst]) {
                return $join.CommandElements[2].Value
            }
        }
    }
    elseif ($target -is [System.Management.Automation.Language.ExpandableStringExpressionAst]) {
        if ($target.Value -match '^\$PSScriptRoot[\\/](.+)$') { return $Matches[1] }
    }
    return $null
}

# The files a script dot-sources, as full paths, and the files those dot-source in turn.
function Get-DotSourcedFiles($ast, [string] $ScriptPath, $Seen) {
    if ($null -eq $Seen) { $Seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase) }
    $found = New-Object System.Collections.ArrayList
    $dotted = $ast.FindAll({
            param($n)
            $n -is [System.Management.Automation.Language.CommandAst] -and
            $n.InvocationOperator -eq [System.Management.Automation.Language.TokenKind]::Dot
        }, $true)
    foreach ($command in $dotted) {
        $relative = Get-DotSourceRelativePath $command
        if (-not $relative) { continue }
        $target = [System.IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $ScriptPath) $relative))
        if (-not (Test-Path -LiteralPath $target -PathType Leaf) -or -not $Seen.Add($target)) { continue }
        $null = $found.Add($target)
        foreach ($inner in (Get-DotSourcedFiles (Get-ParsedFile $target) $target $Seen)) { $null = $found.Add($inner) }
    }
    return [string[]] $found.ToArray()
}

# Whether a node stands inside the script's own Invoke-SelfTest.
function Test-IsInSelfTest($node) {
    for ($p = $node.Parent; $null -ne $p; $p = $p.Parent) {
        if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $p.Name -eq 'Invoke-SelfTest') { return $true }
    }
    return $false
}

# Whether a script dot-sources files, and every time inside its Invoke-SelfTest: a script that travels alone and
# loads the shared helpers for its self-test, which runs in a checkout (check 4).
function Test-DotSourcesOnlyInSelfTest($ast) {
    $dotted = @($ast.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.CommandAst] -and
                $n.InvocationOperator -eq [System.Management.Automation.Language.TokenKind]::Dot
            }, $true))
    if ($dotted.Count -eq 0) { return $false }
    foreach ($command in $dotted) { if (-not (Test-IsInSelfTest $command)) { return $false } }
    return $true
}

# Every assignment to $ErrorActionPreference in $ast, with the scope it governs and what it sets.
function Get-PreferenceAssignments($ast) {
    foreach ($a in $ast.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                $n.Left.VariablePath.UserPath -match '^(?:(?:global|script|local|private):)?ErrorActionPreference$'
            }, $true)) {
        $value = ''
        if ($a.Right.Extent.Text -match '^\s*[''"]?(Stop|Continue|SilentlyContinue|Ignore|Inquire)[''"]?\s*$') { $value = $Matches[1] }
        elseif ($a.Right.Extent.Text -match '::\s*(Stop|Continue|SilentlyContinue|Ignore|Inquire)\s*$') { $value = $Matches[1] }
        # global: and private: do not reach the script block a helper runs, so neither relaxes.
        $scoped = $a.Left.VariablePath.UserPath -match '^(?:global|private):'
        [pscustomobject]@{
            Ast     = $a
            Scope   = (Get-EnclosingScriptBlock $a)
            IsStop  = ($value -eq 'Stop')
            Relaxes = (($value -eq 'Continue' -or $value -eq 'SilentlyContinue') -and -not $scoped)
        }
    }
}

# The shared helper files (check 4, Q166 (b), decision 215 (a)): the one copy of each function in them.
# ScriptHelpers.ps1 travels with the guest scripts; the pool and lease files are the host scripts' own,
# and the add-in build's guards the two scripts' that may build the add-in (Q81 rule 2; Q154, P07).
$script:SharedHelperFiles = @('Testbed/guest/ScriptHelpers.ps1', 'Testbed/host/TestbedPool.ps1', 'Testbed/host/TestbedLeasePath.ps1', 'Testbed/host/AddInBuild.ps1')

# Copies not folded yet, each with what folds it. Reported, and only ever shortened: an entry for a
# script that no longer restates a shared function fails.
$script:RestatedUntilFolded = [ordered]@{
}

# The line a script that reaches a machine on its own carries, with how.
$script:TravelsAloneMarker = '^\s*#\s*travels-alone:\s*\S.{9,}'

# The scripts that run behind a redirection or in a remoting host (check 3): there a program call
# needs no redirection of its own to die, so every one is held to the rule.
$script:NoRedirectionNeededRoots = @('Testbed/', 'Tools/')

function Test-NoRedirectionNeeded([string] $relative) {
    $r = $relative.Replace('\', '/')
    foreach ($root in $script:NoRedirectionNeededRoots) {
        if ($r.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

# The variables a file only ever gives a script block - a [scriptblock] parameter, or one assigned
# nothing but { ... } literals. Running one runs PowerShell, not a program.
function Get-ScriptBlockVariables($ast) {
    $names = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($p in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] }, $true)) {
        foreach ($attribute in $p.Attributes) {
            if ($attribute -is [System.Management.Automation.Language.TypeConstraintAst] -and
                $attribute.TypeName.FullName -match '^(?:System\.Management\.Automation\.)?ScriptBlock$') {
                $null = $names.Add($p.Name.VariablePath.UserPath.ToLowerInvariant())
            }
        }
    }
    $blocks = New-Object 'System.Collections.Generic.HashSet[string]'
    $others = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($a in $ast.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                $n.Left -is [System.Management.Automation.Language.VariableExpressionAst]
            }, $true)) {
        $right = $a.Right
        if ($right -is [System.Management.Automation.Language.PipelineAst] -and $right.PipelineElements.Count -eq 1) { $right = $right.PipelineElements[0] }
        $name = $a.Left.VariablePath.UserPath.ToLowerInvariant()
        if ($right -is [System.Management.Automation.Language.CommandExpressionAst] -and
            $right.Expression -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $null = $blocks.Add($name) }
        else { $null = $others.Add($name) }
    }
    foreach ($name in $blocks) { if (-not $others.Contains($name)) { $null = $names.Add($name) } }
    return , $names
}

# A call this check can tell is a PROGRAM, for the rule that needs no redirection. Narrower than
# Get-CommandKind's 'native' on purpose: a .ps1 runs PowerShell, and its own calls are checked in its
# own file; a variable the file only gives a script block runs PowerShell too. Anything else it runs -
# a program's name or path, another variable, an expression - is taken for a program.
function Test-IsProgramCall($command, $context) {
    if ((Get-CommandKind $command $context) -ne 'native') { return $false }
    $first = $command.CommandElements[0]
    if ($first.Extent.Text -match '\.ps[dm]?1\b') { return $false }
    if ($first -is [System.Management.Automation.Language.VariableExpressionAst] -and
        $context.ScriptBlockVariables.Contains($first.VariablePath.UserPath.ToLowerInvariant())) { return $false }
    return $true
}

Write-Host "Checking that every PowerShell script under $RepoRoot runs on Windows PowerShell 5.1"
Write-Host "(this pass: $($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion))"
Write-Host ''

# ---------------------------------------------------------------------------------------------
# The file list. Tracked, plus untracked-and-not-ignored: a script added in the same commit as
# the mistake should be caught at the moment it is still cheap.
# ---------------------------------------------------------------------------------------------
Push-Location $RepoRoot
try {
    $listed = @(Invoke-NativeCommand { & git ls-files --cached --others --exclude-standard -- '*.ps1' '*.psm1' '*.psd1' 2>$null })
    $listExit = $LASTEXITCODE
}
finally {
    Pop-Location
}
$scripts = @($listed | Sort-Object -Unique | Where-Object { Test-Path -LiteralPath (Join-Path $RepoRoot $_) -PathType Leaf })
if ($listExit -ne 0 -or $scripts.Count -eq 0) {
    Fail 'script list' "git ls-files returned no PowerShell scripts under $RepoRoot (exit $listExit). Every check below would pass on an empty list, so this fails instead."
}

$parseProblems = @()
$paramProblems = @()
$encodingProblems = @()
$stderrProblems = @()
$catchProblems = @()
$tries = 0
$parsed = 0
$paramBlocks = 0
$withBom = 0
$stopFiles = 0
$redirectedCalls = 0
$noRedirectionNeededFiles = 0
$unredirectedProgramCalls = 0
$acceptedBy = @{}
$marked = 0
$scriptFacts = [ordered]@{}
$latin1 = [System.Text.Encoding]::GetEncoding(28591)

foreach ($relative in $scripts) {
    $full = Join-Path $RepoRoot $relative

    # --- 2. the bytes, before anything reads them as text ----------------------------------
    $bytes = [System.IO.File]::ReadAllBytes($full)
    $hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) -or
        ($bytes.Length -ge 2 -and (($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) -or ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF)))
    if ($hasBom) {
        $withBom++
    }
    else {
        # Latin-1 reads every byte as the one character of its value, so the regex finds bytes. A loop over the
        # bytes took 24 s for the 4 MB of scripts under Windows PowerShell (2026-12-28).
        $text = $latin1.GetString($bytes)
        $found = [regex]::Matches($text, '[^\x00-\x7F]')
        if ($found.Count -gt 0) {
            $at = $found[0].Index
            $lines = $text.Substring(0, $at).Split([char]10)
            $first = 'line {0}, column {1}, byte 0x{2:X2}' -f $lines.Count, ($lines[-1].Length + 1), $bytes[$at]
            $encodingProblems += "$relative - $($found.Count) non-ASCII byte(s) and no BOM; the first at $first"
        }
    }

    # --- 0. it parses, under THIS PowerShell -----------------------------------------------
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($full, [ref] $tokens, [ref] $errors)
    if ($errors.Count -gt 0) {
        $shown = @($errors | Select-Object -First 3 | ForEach-Object { "line $($_.Extent.StartLineNumber): $($_.Message)" })
        $parseProblems += "$relative - $($errors.Count) parse error(s): $($shown -join ' | ')"
        continue
    }
    $parsed++
    $lines = @(Get-Content -LiteralPath $full)
    $dotSourced = @(Get-DotSourcedFiles $ast ([System.IO.Path]::GetFullPath($full)) $null)
    $scriptFacts[$relative] = [pscustomobject]@{ Ast = $ast; Lines = $lines; DotSourced = $dotSourced; OnlyInSelfTest = (Test-DotSourcesOnlyInSelfTest $ast) }

    # --- 1. the param() block ----------------------------------------------------------------
    if ($null -ne $ast.ParamBlock) {
        $paramBlocks++
        $uses = $ast.ParamBlock.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.VariableExpressionAst] -and
                $n.VariablePath.UserPath -match '^(?:(?:global|script|local|private):)?(?:PSScriptRoot|PSCommandPath|MyInvocation)$'
            }, $true)
        foreach ($u in $uses) {
            $paramProblems += "${relative}:$($u.Extent.StartLineNumber) - $($u.Extent.Text) in the script's param() block"
        }
    }

    # --- 5. two typed catch clauses beside a general one ---------------------------------------
    foreach ($t in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $true)) {
        $tries++
        $typed = @($t.CatchClauses | Where-Object { -not $_.IsCatchAll })
        if ($typed.Count -ge 2 -and $typed.Count -lt $t.CatchClauses.Count) { $catchProblems += "${relative}:$($typed[1].Extent.StartLineNumber) - a try with $($typed.Count) typed catch clauses beside a general one" }
    }

    # --- 3. redirected stderr under 'Stop' ---------------------------------------------------
    $functions = @{}
    # The script's own functions, then those of the files it dot-sources (see DOT-SOURCED FILES).
    foreach ($definingAst in @($ast) + @($dotSourced | ForEach-Object { Get-ParsedFile $_ })) {
        foreach ($f in $definingAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            $key = $f.Name.ToLowerInvariant()
            if (-not $functions.ContainsKey($key)) { $functions[$key] = New-Object System.Collections.ArrayList }
            $null = $functions[$key].Add($f)
        }
    }
    $assignments = @(Get-PreferenceAssignments $ast)
    if (@($assignments | Where-Object { $_.IsStop }).Count -eq 0) { continue }
    # A dot-sourced file's 'Continue' governs its own functions; it never makes the script set 'Stop'.
    foreach ($helperFile in $dotSourced) { $assignments += @(Get-PreferenceAssignments (Get-ParsedFile $helperFile)) }
    $stopFiles++
    $noRedirectionNeeded = Test-NoRedirectionNeeded $relative
    if ($noRedirectionNeeded) { $noRedirectionNeededFiles++ }
    $context = [pscustomobject]@{ Functions = $functions; Assignments = $assignments; ScriptBlockVariables = (Get-ScriptBlockVariables $ast) }

    foreach ($command in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $where = "${relative}:$($command.Extent.StartLineNumber)"
        if ($null -eq (Get-ErrorRedirection $command)) {
            # Under Testbed/ and Tools/ a program call dies without a redirection of its own - the
            # host or the wrapper supplies one (check 3) - so it is judged exactly like a redirected one.
            if (-not $noRedirectionNeeded -or -not (Test-IsProgramCall $command $context)) { continue }
            $unredirectedProgramCalls++
            if (Test-HasMarker $command $lines) { $marked++; continue }
            $relaxation = Get-Relaxation $command $context
            if ($null -eq $relaxation) {
                $stderrProblems += "$where - $(Format-Command $command)`n        calls a native program under 'Stop' in a script under Testbed/ or Tools/, and those run behind a redirection or in a remoting host, where 5.1 dies on its first stderr line whether or not the call redirects anything. Run it through Invoke-NativeCommand { ... } - see the one in Testbed/host/Publish-GuestPayload.ps1 - or mark it with the reason it cannot die."
            }
            elseif (-not $relaxation.Loud) {
                $stderrProblems += "$where - $(Format-Command $command)`n        runs under 'Continue' ($($relaxation.By)) with no try around it, so a missing program would print a message and the caller would read a stale `$LASTEXITCODE. Put the try in."
            }
            else {
                $acceptedBy[$relaxation.Kind] = 1 + [int] $acceptedBy[$relaxation.Kind]
            }
            continue
        }
        $kind = Get-CommandKind $command $context

        if ($kind -eq 'native') {
            $redirectedCalls++
            if (Test-HasMarker $command $lines) { $marked++; continue }
            $relaxation = Get-Relaxation $command $context
            if ($null -eq $relaxation) {
                $stderrProblems += "$where - $(Format-Command $command)`n        redirects a native program's stderr under 'Stop'. Run it through Invoke-NativeCommand { ... } - see the one in Testbed/host/Publish-GuestPayload.ps1 - or mark it with the reason it cannot die."
            }
            elseif (-not $relaxation.Loud) {
                $stderrProblems += "$where - $(Format-Command $command)`n        runs under 'Continue' ($($relaxation.By)) with no try around it, so a missing program would print a message and the caller would read a stale `$LASTEXITCODE. Put the try in."
            }
            else {
                $acceptedBy[$relaxation.Kind] = 1 + [int] $acceptedBy[$relaxation.Kind]
            }
            continue
        }

        # A redirected function, script block or cmdlet: what native calls does it reach?
        if (Test-HasMarker $command $lines) { $marked++; continue }
        $visited = New-Object 'System.Collections.Generic.HashSet[object]'
        foreach ($inner in (Get-ReachedNativeCall $command $context $visited)) {
            # Under Testbed/ and Tools/ a program call is judged on its own line, above, whatever
            # reaches it - reporting it here as well would name one fault twice.
            if ($noRedirectionNeeded -and (Test-IsProgramCall $inner $context)) { continue }
            $redirectedCalls++
            $stderrProblems += "$where - $(Format-Command $command)`n        redirects stderr around a native call it runs at line $($inner.Extent.StartLineNumber), $(Format-Command $inner), and the redirection reaches it. Run that call through Invoke-NativeCommand, or drop the redirection."
        }
    }
}

# ---------------------------------------------------------------------------------------------
# Verdicts. Parse failures first: a script that does not parse was not checked for the rest.
# ---------------------------------------------------------------------------------------------
$script:Checks++
if ($parseProblems.Count -gt 0) {
    Fail "every script parses under PowerShell $($PSVersionTable.PSVersion)" (($parseProblems -join "`n    ") +
        "`n    A script this PowerShell cannot parse cannot run on it either. Under 5.1 this is what PowerShell 7-only syntax looks like: a ternary, ??, && or || between pipelines.")
}
else {
    Pass "every script parses under PowerShell $($PSVersionTable.PSVersion)" "$parsed script(s)"
}

$script:Checks++
if ($paramProblems.Count -gt 0) {
    Fail 'no $PSScriptRoot, $PSCommandPath or $MyInvocation in a param() block' (($paramProblems -join "`n    ") +
        "`n    Windows PowerShell 5.1 leaves these EMPTY while an advanced script's param() defaults are evaluated, under -File and when dot-sourced. Leave the parameter bare and set the default in the body, behind `$PSBoundParameters.ContainsKey('<name>').")
}
else {
    Pass 'no $PSScriptRoot, $PSCommandPath or $MyInvocation in a param() block' "$paramBlocks param() block(s) in $parsed script(s)"
}

$script:Checks++
if ($encodingProblems.Count -gt 0) {
    Fail 'no non-ASCII byte in a script without a BOM' (($encodingProblems -join "`n    ") +
        "`n    Windows PowerShell 5.1 reads a BOM-less script in the ANSI code page, so these bytes do not mean there what they mean in an editor. Replace them with ASCII, or save the file as UTF-8 WITH a BOM.")
}
else {
    Pass 'no non-ASCII byte in a script without a BOM' "$($scripts.Count) script(s) read, $withBom with a BOM"
}

$script:Checks++
if ($stderrProblems.Count -gt 0) {
    Fail "no native program's stderr redirected under 'Stop'" (($stderrProblems -join "`n    ") +
        "`n    Windows PowerShell 5.1 turns the first line such a program writes to stderr into a terminating NativeCommandError when `$ErrorActionPreference is 'Stop'.")
}
else {
    $how = @($acceptedBy.Keys | Sort-Object | ForEach-Object { "$($acceptedBy[$_]) through $_" })
    if ($marked -gt 0) { $how += "$marked marked" }
    $howText = ''
    if ($how.Count -gt 0) { $howText = ': ' + ($how -join ', ') }
    Pass "no native program's stderr redirected under 'Stop'" "$redirectedCalls redirected native call(s) in $stopFiles script(s) that set 'Stop', and $unredirectedProgramCalls unredirected program call(s) in the $noRedirectionNeededFiles of them under Testbed/ or Tools/$howText"
}

$script:Checks++
if ($catchProblems.Count -gt 0) {
    Fail 'no try with two typed catch clauses beside a general one' (($catchProblems -join "`n    ") +
        "`n    Windows PowerShell 5.1 takes the wrong clause once the function has run some 46 times. Name the types in one clause, catch [A], [B] { ... }, or tell them apart inside the general one.")
}
else {
    Pass 'no try with two typed catch clauses beside a general one' "$tries try statement(s)"
}

# ---------------------------------------------------------------------------------------------
# 4. A shared helper restated.
# ---------------------------------------------------------------------------------------------
$restateProblems = @()
$sharedDefinitions = @{}
foreach ($shared in $script:SharedHelperFiles) {
    $sharedFull = [System.IO.Path]::GetFullPath((Join-Path $RepoRoot $shared))
    if (-not (Test-Path -LiteralPath $sharedFull -PathType Leaf)) {
        $restateProblems += "$shared - the shared helper file is missing"
        continue
    }
    foreach ($f in (Get-ParsedFile $sharedFull).FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
        $sharedDefinitions[$f.Name.ToLowerInvariant()] = [pscustomobject]@{
            File = $shared
            Full = $sharedFull
            Text = ($f.Extent.Text -replace "`r`n", "`n")
        }
    }
}
$identicalCopies = 0
$pendingFolds = @()
foreach ($relative in $scriptFacts.Keys) {
    if ($script:SharedHelperFiles -contains $relative.Replace('\', '/')) { continue }
    $facts = $scriptFacts[$relative]
    $travelsAlone = @($facts.Lines | Where-Object { $_ -match $script:TravelsAloneMarker }).Count -gt 0
    $pending = $script:RestatedUntilFolded.Contains($relative.Replace('\', '/'))
    $restates = 0
    $selfTestOnly = $travelsAlone -and $facts.OnlyInSelfTest
    # Nested definitions count: a self-test's helpers are functions inside its Invoke-SelfTest (S7a).
    foreach ($f in $facts.Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        $key = $f.Name.ToLowerInvariant()
        if (-not $sharedDefinitions.ContainsKey($key)) { continue }
        $restates++
        $definition = $sharedDefinitions[$key]
        $where = "${relative}:$($f.Extent.StartLineNumber)"
        if ($facts.DotSourced -contains $definition.Full -and (-not $selfTestOnly -or $f.Name -match 'SelfTest')) {
            $restateProblems += "$where - defines $($f.Name) and also dot-sources $($definition.File), which defines it. Delete the copy."
        }
        elseif ($pending) {
            continue
        }
        elseif (-not $travelsAlone) {
            $restateProblems += "$where - restates $($f.Name) from $($definition.File). Dot-source that file instead; or, if this script reaches a machine on its own, say how on a line '# travels-alone: <how>' and keep the copy identical."
        }
        elseif (($f.Extent.Text -replace "`r`n", "`n") -ne $definition.Text) {
            $restateProblems += "$where - its copy of $($f.Name) differs from $($definition.File). A script that travels alone keeps the shared text exactly; change the shared file, then copy it here."
        }
        else {
            $identicalCopies++
        }
    }
    if ($selfTestOnly) {
        $own = @($facts.Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object { $_.Name })
        foreach ($call in $facts.Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $name = $call.GetCommandName()
            if (-not $name -or $own -contains $name -or -not $sharedDefinitions.ContainsKey($name.ToLowerInvariant()) -or (Test-IsInSelfTest $call)) { continue }
            $definition = $sharedDefinitions[$name.ToLowerInvariant()]
            if ($facts.DotSourced -notcontains $definition.Full) { continue }
            $restateProblems += "${relative}:$($call.Extent.StartLineNumber) - calls $name outside Invoke-SelfTest, and dot-sources $($definition.File) only inside it. The machine this script travels to has no such function: keep a copy, identical to the shared one."
        }
    }
    if ($pending) {
        if ($restates -eq 0) {
            $restateProblems += "$relative - is on the list of copies not folded yet, but restates no shared helper any more. Take it off the list in this script."
        }
        else {
            $pendingFolds += "$relative ($($script:RestatedUntilFolded[$relative.Replace('\', '/')]))"
        }
    }
}

$script:Checks++
if ($restateProblems.Count -gt 0) {
    Fail 'no shared helper restated outside a script that travels alone' (($restateProblems -join "`n    ") +
        "`n    The helpers the scripts share have one copy (Q154, Q166 (b)): Testbed/guest/ScriptHelpers.ps1, and the host's Testbed/host/TestbedPool.ps1, TestbedLeasePath.ps1 and AddInBuild.ps1, dot-sourced.")
}
else {
    $pendingText = ''
    if ($pendingFolds.Count -gt 0) { $pendingText = "; not folded yet: " + ($pendingFolds -join ', ') }
    Pass 'no shared helper restated outside a script that travels alone' "$($sharedDefinitions.Count) shared function(s) in $($script:SharedHelperFiles.Count) file(s), $identicalCopies identical copy(ies) in scripts that travel alone$pendingText"
}

Write-Host ''
if ($script:Failures.Count -gt 0) {
    foreach ($f in $script:Failures) { Write-Host "::error::POWERSHELL 5.1 - $f" }
    Write-Host "$($script:Failures.Count) of $($script:Checks) PowerShell 5.1 checks failed."
    exit 1
}

Write-Host "All $($script:Checks) PowerShell 5.1 checks hold across $($scripts.Count) script(s)."
exit 0
