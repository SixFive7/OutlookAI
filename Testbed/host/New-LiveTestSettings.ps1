# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Renders one test guest's live-test-settings.json from the committed template and that guest's
    section of Testbed/testbed.json, checks it the way the live tier will, and writes it into a
    gitignored folder. Run it on the host.

.DESCRIPTION
    The live tier reads a settings file that names the machine's stores: the hub it may write to, the
    bystanders nothing may touch, the delegate mailboxes, the machine profile, the corpus and the
    mail sink. Without it the tier has no write allowlist and refuses to start. The file is
    gitignored, and a hand-written one is where the rules below get broken. So:

      Testbed/live-test-settings.template.json   committed, tokens only
      Testbed/testbed.json, liveTestSettings      committed values per guest, by VM name. They can be
                                                  committed because a test guest's stores are made up;
                                                  the Exchange VM's addresses are placeholders there
      this script                                 puts the two together for one guest, refuses what
                                                  the tier would refuse, and writes it to .work/

    It never writes into a directory called live-fixtures. On the host,
    McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json is the maintainer's own
    settings file, for a real profile: this script never writes, moves, reads or prints it. An output
    path that leads into any directory of that name is refused before a single file is read, and it
    is looked at twice:

      * as spelled, made absolute without touching the disk, so '..', relative paths, forward
        slashes, case, trailing dots and spaces, and a '\\?\' or admin-share spelling are refused on
        their text alone;
      * as Windows reports the deepest directory that exists (GetFinalPathNameByHandle, on a handle
        opened for no access), which catches a junction, a symbolic link, a SUBST or mapped drive and
        an 8.3 short name. -SelfTest tries a junction and a short name; SUBST and mapped drives rest
        on what that call is documented to do.

    An existing output file is never read, only asked what it is: a directory, a link, a file with
    more than one name. Inside a git working tree the file may only land under that tree's .work\. An
    existing file is replaced by writing a new one beside it and renaming it over the old name, so a
    link there would be unlinked and not written through. A link is refused all the same, because it
    is almost certainly a mistake.

    Testbed/host/Copy-ToGuest.ps1 puts the file into the guest's own live-fixtures directory; this
    prints the command line for it.

    What it refuses, before anything is written and with every reason at once:

      * a guest whose values in testbed.json are not ready: a value that still begins '<FILL', a field
        the template needs and the section lacks, a field the section has and the template does not (the
        loader would ignore a typing mistake there without a word), and a block that is neither complete
        nor null. Each is named.
      * a rendered file that still holds a token, or does not parse as JSON.
      * what the live tier itself refuses before it touches a mailbox, so that it fails here in seconds
        and not at the start of a run: no hub, no store to watch, a machineProfile other than Portable, a
        partial subjectOnlyProbe, corpus or mailSink block, a delegate mailbox inside the identity-draft
        grant, the hub declared a bystander, a configuration in which the count tripwire has no store it
        could fail on, and an indexed list that names a store the census does not watch, names a delegate
        mailbox or leaves out the hub.
        Testbed/live-test-settings.refused.json has settings for each of these. -SelfTest hands them to
        the rules here, and T1/LiveTestSettingsTemplateTests hands them to the live tests' own loader and
        fails when the loader has a refusal without an entry. So this script knows every rule it has.
      * what a test guest's file has to keep and the tier does not enforce: every bystander also in
        expectedStoreDisplayNames, because outlook_health's reachability check and list_accounts read
        only that list; the corpus store a bystander; the hub shaped as an SMTP address, because tests
        hand it to NewDraft as one; every store that is named as an address under .invalid; the indexed
        list with the hub first and the corpus last, and every entry but the corpus named as an address;
        a probe term and a subject-only probe in the hub on an indexed guest, and neither of them nor an
        indexed store on an unindexed one; one spelling per store; a sink on loopback only; the manifest
        named corpus-<corpusId>.jsonl; corpusId, seed, anchor and item count as testbed.json's
        corpusIdConvention has them, and not under the smallest corpus it allows; and the manifest of the
        hub's population, hubPopulationManifestPath: an absolute path that ends in corpus-<id>.jsonl for
        the id testbed.json gives that guest's hub, and not the corpus's own manifest.
        Testbed/guest/Reset-HubPopulation.ps1 rebuilds the hub from it before a run, and the frontier
        test refuses a hub that was not rebuilt.

    What it cannot check, and says on every render: whether the guest's Outlook profile holds every
    declared store under exactly those names. A store the profile does not hold makes the tier refuse.
    Only the guest can answer that, over COM, and that is where the values have to come from.

    PowerShell 7's ConvertFrom-Json turns an ISO-8601 anchor into a DateTime. That is prevented, and
    refused where it cannot be undone exactly.

.PARAMETER VMName
    Mandatory. The guest to render for: a key of the liveTestSettings section of Testbed/testbed.json.
    There is no default, because a wrong one would put one guest's stores into another guest's file.

.PARAMETER OutPath
    Where the rendered file goes. Default: .work\live-test-settings\<VMName>\live-test-settings.json
    under the repository root, which is gitignored. Refused anywhere under a directory called
    live-fixtures, and anywhere inside a git working tree except that tree's .work\.

.PARAMETER Force
    Replace an existing file outside every git working tree. Inside one, which means under its .work\,
    an earlier render is replaced without it.

.PARAMETER CredentialRoot
    The Exchange VM only: the checkout whose gitignored live-fixtures hold its credential files, from
    which the addresses behind its placeholders are read. Default: the main checkout of -RepoRoot's
    repository, because a worktree has none.

.PARAMETER SharedMailboxName
    The Exchange VM only: render the settings of its second Outlook profile, which holds the real
    mailbox's account alone, so that the test account's mailbox opens there as somebody else's
    (Docs/live-tier-on-the-vm.md section 4.21). Give that mailbox's display name as Outlook shows it;
    no committed file holds it. The file refuses every write (machineProfile ExchangeGuest), names the
    real mailbox as the one account and the given mailbox as its one delegate, and names the folder in
    a folder that an earlier run left there as delegateNestedFolderProbe.

.PARAMETER TestAccountAlone
    The Exchange VM only: render the settings of an Outlook profile that holds the test account and
    nothing else. The file refuses every write (machineProfile ExchangeGuest), because the count
    tripwire has no other account to watch there.

.PARAMETER SelfTest
    Checks every decision with made-up values, the committed template and testbed.json. Writes only a
    scratch directory under .work\ and removes it again. No guest, no COM, no registry, and no
    live-fixtures directory but a made-up one in that scratch. Runs on the build VM with every other
    -SelfTest.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.PARAMETER TemplatePath
    The template. Default: Testbed/live-test-settings.template.json.

.PARAMETER TestbedJsonPath
    The file holding the liveTestSettings section. Default: Testbed/testbed.json.

.EXAMPLE
    pwsh -File Testbed/host/New-LiveTestSettings.ps1 -SelfTest

.EXAMPLE
    pwsh -File Testbed/host/New-LiveTestSettings.ps1 -VMName OutlookAI-Indexed
#>
[CmdletBinding(DefaultParameterSetName = 'Render')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Render')] [string] $VMName,
    [Parameter(ParameterSetName = 'Render')] [string] $OutPath,
    [Parameter(ParameterSetName = 'Render')] [switch] $Force,
    [Parameter(ParameterSetName = 'Render')] [string] $CredentialRoot,
    [Parameter(ParameterSetName = 'Render')] [string] $SharedMailboxName,
    [Parameter(ParameterSetName = 'Render')] [switch] $TestAccountAlone,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest,
    [string] $RepoRoot,
    [string] $TemplatePath,
    [string] $TestbedJsonPath
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# Get-FileHash comes from the Utility module, and Windows PowerShell 5.1 started from PowerShell 7 would
# load 7's copy of that module, which lacks it.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')

# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File, and the script would throw before it starts.
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }

# Every placeholder in testbed.json begins with this.
$script:PlaceholderMarker = '<FILL'

# A double-brace token. Its name is the JSON path of its own value.
$script:TokenPattern = '\{\{[A-Za-z0-9_.]+\}\}'

# The directory this script never writes into, anywhere, however it is spelled.
$script:ForbiddenDirectory = 'live-fixtures'

# Where the suite is built on a guest: Testbed/host/Publish-LiveTierPayload.ps1 expands Source.zip here,
# and Tools/Checks/check-testbed-references.ps1 holds the two values together.
$script:GuestSourceRoot = 'C:\OutlookAI-Q5\src'
$script:GuestSettingsRelative = 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'

# The fields the rules below know. A template that names others is refused, and -SelfTest checks the
# committed one: a field nobody wrote a rule for is a field nobody checked.
$script:TopLevelFields = @('machineProfile', 'testHubStoreDisplayName', 'hubPopulationManifestPath',
    'expectedStoreDisplayNames', 'indexedStoreDisplayNames', 'expectedDelegateStoreDisplayNames',
    'bystanderStoreDisplayNames', 'probeTerm', 'subjectOnlyProbe', 'corpus', 'mailSink')
$script:BlockFields = @{
    subjectOnlyProbe = @('storeDisplayName', 'folderPath', 'subjectTerm', 'senderFragment')
    corpus           = @('storeDisplayName', 'manifestPath', 'corpusId', 'seed', 'anchorUtc', 'itemCount', 'windowDays')
    mailSink         = @('submitHost', 'submitPort', 'retrieveHost', 'retrievePort', 'connectTimeoutMs')
}

# The folder in a folder that T2/LiveSharedMailboxTests leaves in the test account for the run on the second
# profile, and the folder that holds it. T1/LiveSharedMailboxSessionTests compares the names with that class.
$script:SharedNestedFolder = 'OutlookAI-McpTest-Folder-SharedNested'
$script:SharedParentFolder = 'OutlookAI-McpTest-Folder-Shared'

# A store name shaped like an SMTP address.
$script:AddressPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

# A sink that can be reached any other way listens on 0.0.0.0, and on a test VM that is an open relay.
$script:LoopbackHosts = @('127.0.0.1', 'localhost', '::1')

$script:Invariant = [System.Globalization.CultureInfo]::InvariantCulture

# =============================================================================================
# Windows' own answer to where a path really is. kernel32 only, compiled by Add-Type, which on Windows
# PowerShell 5.1 is the .NET Framework's own csc.exe and speaks C# 5; nothing is installed for it. The
# open, the final path and the file information are Core's own: this checkout's Interop\Win32File.cs,
# compiled together with the probe below, which adds only what Core has no use for.
# =============================================================================================

$script:Win32FileSource = Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.Core\Interop\Win32File.cs'
$script:PathProbeSource = @'
namespace OutlookAI.Testbed
{
    // Inside the namespace: this source follows Win32File.cs, and its usings, in one compilation.
    using System;
    using System.IO;
    using System.Runtime.InteropServices;
    using System.Text;
    using Microsoft.Win32.SafeHandles;
    using OutlookAI.Core.Interop;

    public static class LiveSettingsPathProbe
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetShortPathNameW(string longPath, StringBuilder shortPath, uint bufferLength);

        private static SafeFileHandle Open(string path)
        {
            SafeFileHandle handle = Win32File.OpenForQuestions(path);
            if (handle.IsInvalid)
            {
                int error = Marshal.GetLastWin32Error();
                handle.Dispose();
                throw new IOException("Windows would not open '" + path + "' to say where it really is (Win32 error " + error + ").");
            }
            return handle;
        }

        // Where the path really is, written as Win32File.WithoutWin32Prefix writes it.
        public static string FinalPath(string path)
        {
            using (SafeFileHandle handle = Open(path))
            {
                int error;
                string final = Win32File.FinalPath(handle, out error);
                if (final.Length == 0)
                {
                    throw new IOException("Windows could not report the final path of '" + path + "' (Win32 error " + error + ").");
                }
                return final;
            }
        }

        public static uint LinkCount(string path)
        {
            using (SafeFileHandle handle = Open(path))
            {
                Win32File.ByHandleFileInformation information;
                if (!Win32File.GetFileInformationByHandle(handle, out information))
                {
                    throw new IOException("Windows could not report the link count of '" + path + "' (Win32 error " + Marshal.GetLastWin32Error() + ").");
                }
                return information.NumberOfLinks;
            }
        }

        // Null when the volume keeps no 8.3 names, or the path does not exist.
        public static string ShortPath(string path)
        {
            StringBuilder buffer = new StringBuilder(1024);
            uint length = GetShortPathNameW(path, buffer, (uint)buffer.Capacity);
            if (length == 0 || length >= buffer.Capacity) { return null; }
            return buffer.ToString();
        }
    }
}
'@
if (-not ('OutlookAI.Testbed.LiveSettingsPathProbe' -as [type])) {
    Add-Type -TypeDefinition ([System.IO.File]::ReadAllText($script:Win32FileSource) + "`n" + $script:PathProbeSource)
}

# =============================================================================================
# Decisions. Everything this script decides is decided here, from arguments, so that -SelfTest can
# check it. The only ones that touch the disk are the path checks: they ask Windows about directories
# and never open the output file.
# =============================================================================================

function Test-IsInteger {
    param($Value)
    if ($null -eq $Value) { return $false }
    return ($Value -is [int] -or $Value -is [long] -or $Value -is [int16] -or $Value -is [byte] -or
        $Value -is [sbyte] -or $Value -is [uint16] -or $Value -is [uint32] -or $Value -is [uint64])
}

function Test-IsNumber {
    param($Value)
    if ($null -eq $Value) { return $false }
    if (Test-IsInteger $Value) { return $true }
    if ($Value -is [double] -or $Value -is [single] -or $Value -is [decimal]) { return $true }
    # By name: System.Numerics is not loaded in every Windows PowerShell session.
    return ($Value.GetType().FullName -eq 'System.Numerics.BigInteger')
}

function Test-IsJsonObject {
    param($Value)
    return ($null -ne $Value -and $Value -is [System.Management.Automation.PSCustomObject])
}

function Test-IsPlaceholder {
    param($Value)
    if ($Value -is [string]) {
        return $Value.StartsWith($script:PlaceholderMarker, [System.StringComparison]::OrdinalIgnoreCase)
    }
    if ($Value -is [System.Array]) {
        foreach ($item in $Value) { if (Test-IsPlaceholder $item) { return $true } }
    }
    return $false
}

<#
    A property by its exact name. PowerShell's own lookup ignores case, and a field spelled otherwise
    than the template spells it is a mistake to report.
#>
function Get-ExactProperty {
    param($Object, [string] $Name)
    if (-not (Test-IsJsonObject $Object)) { return $null }
    foreach ($property in $Object.PSObject.Properties) {
        if ($property.Name -ceq $Name) { return $property }
    }
    return $null
}

<#
    Undoes what PowerShell 7 does to dates: its ConvertFrom-Json turns "2026-08-19T00:00:00Z" into a
    DateTime, and a DateTime written back out loses its 'Z'. -DateKind String prevents it on 7.5 and
    later; this repairs the rest, and refuses the one case it cannot repair exactly.
#>
function Repair-JsonDates {
    param($Node, [string] $Path = '')
    if ($null -eq $Node) { return $null }
    if ($Node -is [datetime]) {
        if ($Node.Kind -ne [System.DateTimeKind]::Utc -or ($Node.Ticks % [TimeSpan]::TicksPerSecond) -ne 0) {
            throw "'$Path' was read as a date and time that is not a whole-second UTC instant, so it cannot be written back exactly as it was. Write it yyyy-MM-ddTHH:mm:ssZ."
        }
        return $Node.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", $script:Invariant)
    }
    if (Test-IsJsonObject $Node) {
        foreach ($property in $Node.PSObject.Properties) {
            $childPath = $property.Name
            if ($Path) { $childPath = $Path + '.' + $property.Name }
            $property.Value = Repair-JsonDates -Node $property.Value -Path $childPath
        }
        return $Node
    }
    if ($Node -is [System.Array]) {
        $copy = New-Object object[] $Node.Length
        for ($i = 0; $i -lt $Node.Length; $i++) {
            $copy[$i] = Repair-JsonDates -Node $Node[$i] -Path ('{0}[{1}]' -f $Path, $i)
        }
        return , $copy
    }
    return $Node
}

function ConvertFrom-JsonText {
    param([AllowEmptyString()] [string] $Text, [string] $What)
    if ([string]::IsNullOrWhiteSpace($Text)) { throw "$What is empty." }
    $command = Get-Command -Name ConvertFrom-Json
    try {
        if ($command.Parameters.ContainsKey('DateKind')) {
            $parsed = ConvertFrom-Json -InputObject $Text -DateKind String
        }
        else {
            $parsed = ConvertFrom-Json -InputObject $Text
        }
    }
    catch {
        throw "$What is not valid JSON: $($_.Exception.Message)"
    }
    return (Repair-JsonDates -Node $parsed)
}

function ConvertTo-JsonString {
    param([AllowEmptyString()] [string] $Text)
    $builder = New-Object System.Text.StringBuilder
    [void]$builder.Append('"')
    foreach ($character in $Text.ToCharArray()) {
        $code = [int]$character
        if ($code -eq 0x22) { [void]$builder.Append('\"') }
        elseif ($code -eq 0x5C) { [void]$builder.Append('\\') }
        elseif ($code -lt 0x20 -or $code -gt 0x7E) {
            # Everything outside printable ASCII is escaped, so the rendered file is pure ASCII and no
            # tool on the guest can misread its encoding.
            [void]$builder.Append('\u').Append($code.ToString('x4', $script:Invariant))
        }
        else { [void]$builder.Append($character) }
    }
    [void]$builder.Append('"')
    return $builder.ToString()
}

<#
    A small JSON writer, because ConvertTo-Json gives a wrong file in three ways: its default depth of
    2 turns a nested list into the text "System.Object[]" without a word; its layout and escaping differ
    between Windows PowerShell and PowerShell 7; and a one-element list piped through it can come out as
    a bare string, which the loader refuses. This writes the few shapes a settings file has, the same on
    both.
#>
function ConvertTo-JsonLiteral {
    param($Value, [int] $Level = 0)
    $indent = '  ' * ($Level + 1)
    $closing = '  ' * $Level
    if ($null -eq $Value) { return 'null' }
    if ($Value -is [string]) { return (ConvertTo-JsonString -Text $Value) }
    if ($Value -is [bool]) {
        if ($Value) { return 'true' }
        return 'false'
    }
    if (Test-IsNumber $Value) { return [System.Convert]::ToString($Value, $script:Invariant) }
    if ($Value -is [System.Collections.IDictionary]) {
        if ($Value.Count -eq 0) { return '{}' }
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($key in $Value.Keys) {
            $lines.Add($indent + (ConvertTo-JsonString -Text ([string]$key)) + ': ' + (ConvertTo-JsonLiteral -Value $Value[$key] -Level ($Level + 1)))
        }
        return "{`n" + ($lines -join ",`n") + "`n" + $closing + '}'
    }
    if (Test-IsJsonObject $Value) {
        $ordered = [ordered]@{}
        foreach ($property in $Value.PSObject.Properties) { $ordered[$property.Name] = $property.Value }
        return (ConvertTo-JsonLiteral -Value $ordered -Level $Level)
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        $parts = New-Object System.Collections.Generic.List[string]
        $allScalar = $true
        foreach ($item in $Value) {
            if ($item -is [System.Collections.IDictionary] -or (Test-IsJsonObject $item) -or
                ($item -is [System.Collections.IEnumerable] -and -not ($item -is [string]))) {
                $allScalar = $false
            }
            $parts.Add((ConvertTo-JsonLiteral -Value $item -Level ($Level + 1)))
        }
        if ($parts.Count -eq 0) { return '[]' }
        if ($allScalar) { return '[ ' + ($parts -join ', ') + ' ]' }
        return "[`n" + $indent + ($parts -join (",`n" + $indent)) + "`n" + $closing + ']'
    }
    throw "Cannot write a value of type $($Value.GetType().FullName) as JSON."
}

<#
    Reads the template's shape: which fields it has, in order, and whether every value in it is a
    token spelling its own path. Returns Fields (Path, Block, Key) and Problems.
#>
function Get-TemplateFields {
    param($Template)
    $fields = New-Object System.Collections.Generic.List[object]
    $problems = New-Object System.Collections.Generic.List[string]
    if (-not (Test-IsJsonObject $Template)) {
        $problems.Add('the template is not a JSON object.')
        return [pscustomobject]@{ Fields = $fields.ToArray(); Problems = $problems.ToArray() }
    }
    foreach ($property in $Template.PSObject.Properties) {
        if ($property.Name.StartsWith('_')) { continue }
        if (Test-IsJsonObject $property.Value) {
            foreach ($inner in $property.Value.PSObject.Properties) {
                if ($inner.Name.StartsWith('_')) { continue }
                $path = $property.Name + '.' + $inner.Name
                if (Test-IsJsonObject $inner.Value) {
                    $problems.Add("'$path' nests a block inside a block. The renderer handles one level, which is all a settings file has.")
                    continue
                }
                if (-not ($inner.Value -is [string]) -or $inner.Value -cne ('{{' + $path + '}}')) {
                    $problems.Add("'$path' is not the token for its own path, {{$path}}. The template holds tokens only - never a value - and every token spells where its value comes from.")
                }
                $fields.Add([pscustomobject]@{ Path = $path; Block = $property.Name; Key = $inner.Name })
            }
            continue
        }
        $path = $property.Name
        if (-not ($property.Value -is [string]) -or $property.Value -cne ('{{' + $path + '}}')) {
            $problems.Add("'$path' is not the token for its own path, {{$path}}. The template holds tokens only - never a value - and every token spells where its value comes from.")
        }
        $fields.Add([pscustomobject]@{ Path = $path; Block = $null; Key = $path })
    }
    return [pscustomobject]@{ Fields = $fields.ToArray(); Problems = $problems.ToArray() }
}

<#
    Whether the template names exactly the fields the rules below were written for. A difference means
    that somebody changed the template without teaching this script.
#>
function Get-TemplateDriftProblems {
    param($Fields)
    $problems = New-Object System.Collections.Generic.List[string]
    $expected = New-Object System.Collections.Generic.List[string]
    foreach ($name in $script:TopLevelFields) {
        if ($script:BlockFields.ContainsKey($name)) {
            foreach ($inner in $script:BlockFields[$name]) { $expected.Add($name + '.' + $inner) }
        }
        else { $expected.Add($name) }
    }
    $actual = @($Fields | ForEach-Object { $_.Path })
    foreach ($path in $expected) {
        if ($actual -cnotcontains $path) { $problems.Add("the template has no '$path', which this script has a rule for.") }
    }
    foreach ($path in $actual) {
        if ($expected -cnotcontains $path) { $problems.Add("the template has '$path', which this script has no rule for.") }
    }
    return , $problems.ToArray()
}

<#
    Matches a guest's section against the template's fields. Returns ByPath (path -> value), Omitted
    (blocks declared null) and Problems: every problem, because a guest being filled in has several
    gaps at once.
#>
function Resolve-GuestValues {
    param($Fields, $Guest, [string] $Where)
    $byPath = @{}
    $omitted = New-Object System.Collections.Generic.List[string]
    $problems = New-Object System.Collections.Generic.List[string]

    if (-not (Test-IsJsonObject $Guest)) {
        $problems.Add("$Where is not a JSON object.")
        return [pscustomobject]@{ ByPath = $byPath; Omitted = $omitted.ToArray(); Problems = $problems.ToArray() }
    }

    $topNames = New-Object System.Collections.Generic.List[string]
    $blockKeys = @{}
    foreach ($field in $Fields) {
        if ($null -eq $field.Block) { $topNames.Add($field.Key); continue }
        if (-not $blockKeys.ContainsKey($field.Block)) {
            $topNames.Add($field.Block)
            $blockKeys[$field.Block] = New-Object System.Collections.Generic.List[string]
        }
        $blockKeys[$field.Block].Add($field.Key)
    }

    foreach ($property in $Guest.PSObject.Properties) {
        if ($property.Name.StartsWith('_')) { continue }
        if ($topNames -cnotcontains $property.Name) {
            $problems.Add("$($property.Name): not a field of the template. A misspelt field is ignored by the loader, so the value never arrives - check the spelling against Testbed/live-test-settings.template.json.")
        }
    }

    foreach ($name in $topNames) {
        $property = Get-ExactProperty $Guest $name
        if ($null -eq $property) {
            $problems.Add("${name}: missing. Every field of the template needs a value here (a block may be null).")
            continue
        }
        $value = $property.Value

        if (-not $blockKeys.ContainsKey($name)) {
            if (Test-IsPlaceholder $value) {
                $problems.Add("${name}: still a placeholder.")
            }
            else { $byPath[$name] = $value }
            continue
        }

        # A block: an object with every field, or null for "none on this guest".
        if ($null -eq $value) { $omitted.Add($name); continue }
        if (Test-IsPlaceholder $value) {
            $problems.Add("${name}: still a placeholder - give it an object carrying every field, or null.")
            continue
        }
        if (-not (Test-IsJsonObject $value)) {
            $problems.Add("${name}: must be an object carrying every field, or null. It is neither.")
            continue
        }
        foreach ($inner in $value.PSObject.Properties) {
            if ($inner.Name.StartsWith('_')) { continue }
            if ($blockKeys[$name] -cnotcontains $inner.Name) {
                $problems.Add("$name.$($inner.Name): not a field of the template's $name block. The loader would ignore it.")
            }
        }
        foreach ($key in $blockKeys[$name]) {
            $path = $name + '.' + $key
            $innerProperty = Get-ExactProperty $value $key
            if ($null -eq $innerProperty) {
                $problems.Add("${path}: missing. A $name block is all or nothing - the loader refuses a partial one.")
                continue
            }
            if (Test-IsPlaceholder $innerProperty.Value) {
                $problems.Add("${path}: still a placeholder.")
                continue
            }
            $byPath[$path] = $innerProperty.Value
        }
    }

    return [pscustomobject]@{ ByPath = $byPath; Omitted = $omitted.ToArray(); Problems = $problems.ToArray() }
}

function New-RenderedDocument {
    param(
        $Fields, $Resolved, [string] $VMName, [string] $Provenance, [datetime] $RenderedAtUtc,
        [string] $TemplateShown = 'Testbed/live-test-settings.template.json',
        [string] $ValuesShown = 'Testbed/testbed.json',
        [switch] $ExchangeGuest
    )
    $stamp = $RenderedAtUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", $script:Invariant)
    $document = [ordered]@{}
    $document['_rendered'] = "Rendered for guest '$VMName' by Testbed/host/New-LiveTestSettings.ps1 from $TemplateShown and the liveTestSettings.$VMName section of $ValuesShown at $stamp, from $Provenance. Do not edit it where it lands: correct the values and render again, or the next render silently undoes the edit."
    $document['_what'] = "The live tier's machine-local settings for this guest: the one store it may write to, the stores it must never touch, and what the count tripwire watches. Gitignored where it lands, like every live-test-settings.json. Testbed/live-test-settings.example.json describes every field."
    if ($Resolved.Omitted -contains 'subjectOnlyProbe') {
        $document['_subjectOnlyProbe'] = 'Absent: testbed.json declares no subject-only probe population for this guest - it has no search index, and every test reading one measures the index.'
    }
    if ($Resolved.Omitted -contains 'corpus') {
        $document['_corpus'] = 'Absent: testbed.json declares no corpus for this guest, so the tier skips the corpus freshness check.'
    }
    $testAccount = $ExchangeGuest -and ([string]$Resolved.ByPath['machineProfile']) -ceq 'ExchangeTestAccount'
    if ($testAccount) {
        $document['_exchangeTestAccount'] = 'The Exchange test VM: two real Exchange mailboxes in one profile. The test account is the hub, the one mailbox the suite may write to (machineProfile ExchangeTestAccount). The real mailbox is a read-only bystander, which the count tripwire watches. Mail goes to the hub alone (the recipient allowlist), every item carries the tag and the run marker the host records, and the sweep deletes only items of a recorded run. No sink, no corpus and no generated population.'
    }
    if ($Resolved.Omitted -contains 'mailSink' -and $testAccount) {
        $document['_mailSink'] = 'Absent: the Exchange VM has no mail sink. Its transport is Exchange itself, and a test sends only to the test account (RecipientAllowlist).'
    }
    elseif ($Resolved.Omitted -contains 'mailSink' -and $ExchangeGuest) {
        $document['_mailSink'] = 'Absent: the Exchange VM has no mail sink. Its transport is Exchange itself, and with this read-only profile no test sends.'
    }
    elseif ($Resolved.Omitted -contains 'mailSink') {
        $document['_mailSink'] = "Absent: testbed.json declares no sink for this guest. Declare it there once Testbed/guest/Install-MailSink.ps1 -Verify has reported SINK-READY on the guest. The loader reads absent as 'this machine has real transport', and this guest has none: a message sent there stays in the Outbox. Do not send."
    }
    foreach ($field in $Fields) {
        if ($null -eq $field.Block) {
            $document[$field.Key] = $Resolved.ByPath[$field.Path]
            continue
        }
        if ($Resolved.Omitted -contains $field.Block) { continue }
        if (-not $document.Contains($field.Block)) { $document[$field.Block] = [ordered]@{} }
        $document[$field.Block][$field.Key] = $Resolved.ByPath[$field.Path]
    }
    return $document
}

function Get-FieldValue {
    param($Object, [string] $Name)
    $property = Get-ExactProperty $Object $Name
    if ($null -eq $property) { return [pscustomobject]@{ Present = $false; Value = $null } }
    return [pscustomobject]@{ Present = $true; Value = $property.Value }
}

function Test-StoreName {
    param($Name, [string] $Where)
    if (-not ($Name -is [string])) { return "${Where}: holds a value that is not a string. Store display names are strings." }
    if ([string]::IsNullOrWhiteSpace($Name)) { return "${Where}: holds an empty store name." }
    if (Test-IsPlaceholder $Name) { return "${Where}: still holds a placeholder." }
    if ($Name -cne $Name.Trim()) {
        return "${Where}: '$Name' has leading or trailing whitespace. Outlook trims a store's name (it is its root folder's name), so the store would never match."
    }
    if ($Name.IndexOfAny([char[]]@('\', '/')) -ge 0) {
        return "${Where}: '$Name' contains a slash, which Outlook does not allow in a store's name."
    }
    return $null
}

function Get-StoreNameList {
    param($Settings, [string] $Field, [switch] $AllowEmpty, [System.Collections.Generic.List[string]] $Problems)
    $names = New-Object System.Collections.Generic.List[string]
    $found = Get-FieldValue $Settings $Field
    if (-not $found.Present) {
        $Problems.Add("${Field}: missing.")
        return , $names.ToArray()
    }
    if (-not ($found.Value -is [System.Array])) {
        $Problems.Add("${Field}: must be a list of store display names.")
        return , $names.ToArray()
    }
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $found.Value) {
        $problem = Test-StoreName -Name $item -Where $Field
        if ($null -ne $problem) { $Problems.Add($problem); continue }
        if (-not $seen.Add($item)) {
            $Problems.Add("${Field}: names '$item' twice. The tier matches store names ignoring case, so these are one store.")
            continue
        }
        $names.Add($item)
    }
    if ($found.Value.Count -eq 0 -and -not $AllowEmpty) { $Problems.Add("${Field}: is empty.") }
    return , $names.ToArray()
}

function Test-NameIn {
    param([string] $Name, [string[]] $List)
    foreach ($item in $List) {
        if ([string]::Equals($item, $Name, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

function ConvertFrom-AnchorText {
    param($Text)
    if (-not ($Text -is [string])) { return $null }
    if ($Text -cnotmatch '^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}:\d{2}Z)?$') { return $null }
    $parsed = [datetime]::MinValue
    $formats = [string[]]@('yyyy-MM-dd', "yyyy-MM-dd'T'HH:mm:ss'Z'")
    $styles = [System.Globalization.DateTimeStyles]::AdjustToUniversal -bor [System.Globalization.DateTimeStyles]::AssumeUniversal
    if ([datetime]::TryParseExact($Text, $formats, $script:Invariant, $styles, [ref]$parsed)) { return $parsed }
    return $null
}

<#
    The rules for the Exchange test VM (testbed.json's exchangeVm block) with one account in the profile:
    that one real Exchange mailbox, cached and indexed, is also the hub; no PST, no generated population,
    no mail sink, and no write. Its address is not held to the .invalid domain, because it is real.
#>
function Add-ExchangeGuestProblems {
    param($Settings, [string] $VMName, [bool] $IsExchangeVm, [System.Collections.Generic.List[string]] $Problems, [object[]] $ExchangeAccounts = @(), [string] $SharedMailboxName = '')

    if (-not $IsExchangeVm) {
        $Problems.Add("machineProfile: 'ExchangeGuest' and 'ExchangeTestAccount' are the profiles of the Exchange test VM that testbed.json's exchangeVm block names, and '$VMName' is not it. A test guest with PST stores is Portable.")
        return
    }

    $declared = Get-FieldValue $Settings 'machineProfile'
    if (-not $SharedMailboxName -and $declared.Present -and $declared.Value -is [string] -and $declared.Value -ceq 'ExchangeTestAccount') {
        Add-ExchangeTestAccountProblems -Settings $Settings -VMName $VMName -Problems $Problems -ExchangeAccounts $ExchangeAccounts
        return
    }
    if (-not ($declared.Present -and $declared.Value -is [string] -and $declared.Value -ceq 'ExchangeGuest')) {
        $Problems.Add("machineProfile: '$VMName' is the Exchange test VM (testbed.json's exchangeVm), and its profile is the string 'ExchangeGuest', which is read-only; 'ExchangeTestAccount' is only for the Outlook profile that holds both accounts. 'Portable' would let the suite write in a real mailbox.")
    }

    $hub = $null
    $hubValue = Get-FieldValue $Settings 'testHubStoreDisplayName'
    if (-not $hubValue.Present) {
        $Problems.Add('testHubStoreDisplayName: missing. On the Exchange VM it is the one mailbox, by its address.')
    }
    else {
        $problem = Test-StoreName -Name $hubValue.Value -Where 'testHubStoreDisplayName'
        if ($null -ne $problem) { $Problems.Add($problem) }
        elseif ($hubValue.Value -cnotmatch $script:AddressPattern) {
            $Problems.Add("testHubStoreDisplayName: '$($hubValue.Value)' is not shaped like an SMTP address. A cached Exchange mailbox's store is named by its address, and the hub doubles as one.")
        }
        else { $hub = $hubValue.Value }
    }

    $expected = Get-StoreNameList -Settings $Settings -Field 'expectedStoreDisplayNames' -Problems $Problems
    $indexed = Get-StoreNameList -Settings $Settings -Field 'indexedStoreDisplayNames' -AllowEmpty -Problems $Problems
    $delegates = Get-StoreNameList -Settings $Settings -Field 'expectedDelegateStoreDisplayNames' -AllowEmpty -Problems $Problems
    $bystanders = Get-StoreNameList -Settings $Settings -Field 'bystanderStoreDisplayNames' -AllowEmpty -Problems $Problems
    if ($null -ne $hub) {
        if ($expected.Count -ne 1 -or -not (Test-NameIn -Name $hub -List $expected)) {
            $Problems.Add("expectedStoreDisplayNames: must name the hub '$hub' and nothing else - the Exchange VM holds that one mailbox and no other store.")
        }
        if ($indexed.Count -ne 1 -or -not (Test-NameIn -Name $hub -List $indexed)) {
            $Problems.Add("indexedStoreDisplayNames: must name the hub '$hub' and nothing else - the Exchange VM indexes its one mailbox, and the cached-Exchange index tests read it there.")
        }
    }
    if ($SharedMailboxName) { Add-SharedMailboxProblems -Settings $Settings -Hub $hub -Delegates $delegates -Problems $Problems -ExchangeAccounts $ExchangeAccounts -SharedMailboxName $SharedMailboxName }
    elseif ($delegates.Count -gt 0) {
        $Problems.Add('expectedDelegateStoreDisplayNames: must be empty in the profile that holds the test account - its mailbox is somebody else''s only in the second profile, which -SharedMailboxName renders.')
    }
    if ($bystanders.Count -gt 0) {
        $Problems.Add('bystanderStoreDisplayNames: must be empty - the Exchange VM has no other store, and on a read-only machine the count tripwire censuses the hub itself (LiveStoreCountTripwire.ExemptHub).')
    }

    $population = Get-FieldValue $Settings 'hubPopulationManifestPath'
    if (-not $population.Present) {
        $Problems.Add('hubPopulationManifestPath: missing. On the Exchange VM it is null: no population is generated into a real mailbox.')
    }
    elseif ($null -ne $population.Value) {
        $Problems.Add('hubPopulationManifestPath: must be null on the Exchange VM - no population is generated into a real mailbox.')
    }

    $probe = Get-FieldValue $Settings 'probeTerm'
    if (-not $probe.Present) { $Problems.Add('probeTerm: missing. It is a string - empty on the Exchange VM.') }
    elseif (-not ($probe.Value -is [string])) { $Problems.Add('probeTerm: must be a string.') }
    elseif ($probe.Value.Length -gt 0) {
        $Problems.Add("probeTerm: must be empty on the Exchange VM. A word 'proven to hit this machine's search index' would have to be read out of its owner's mail.")
    }

    foreach ($block in @('subjectOnlyProbe', 'corpus', 'mailSink')) {
        $value = Get-FieldValue $Settings $block
        if (-not $value.Present) { continue }
        if ($null -ne $value.Value) {
            switch ($block) {
                'mailSink' { $Problems.Add('mailSink: must be absent on the Exchange VM - it has no sink. A send there goes out through Exchange, and the recipient allowlist is what keeps it in the test account.') }
                'corpus' { $Problems.Add('corpus: must be absent on the Exchange VM - no corpus is generated into a real mailbox.') }
                default { $Problems.Add('subjectOnlyProbe: must be absent on the Exchange VM - its population would have to be generated into a real mailbox, or read out of one.') }
            }
        }
    }
}

<#
    What the second Outlook profile (-SharedMailboxName) adds to the rules above: its one account is the
    bystander on record - never the test account, whose mailbox is the one delegate here - and the folder
    in a folder that an earlier run left in that mailbox is named, for the one delegate test that reads it.
#>
function Add-SharedMailboxProblems {
    param($Settings, [string] $Hub, $Delegates, [System.Collections.Generic.List[string]] $Problems, [object[]] $ExchangeAccounts, [string] $SharedMailboxName)
    $real = @($ExchangeAccounts | Where-Object { $null -ne $_ -and ([string]$_.role) -ceq 'bystander' } | ForEach-Object { [string]$_.address })
    if ($real.Count -ne 1) { $Problems.Add("machineProfile: the second profile holds the one account testbed.json's exchangeVm.accounts records as a bystander, and it records $($real.Count).") }
    elseif ($Hub -and $Hub -cne $real[0]) { $Problems.Add('testHubStoreDisplayName: is not the account on record as the bystander - the second profile holds that account alone.') }
    if (@($Delegates).Count -ne 1 -or @($Delegates)[0] -cne $SharedMailboxName) { $Problems.Add('expectedDelegateStoreDisplayNames: must name the mailbox given as -SharedMailboxName and nothing else.') }
    elseif ($SharedMailboxName -cmatch $script:AddressPattern) { $Problems.Add('expectedDelegateStoreDisplayNames: a mailbox that is not one of the profile''s accounts is named by its display name, not by an address.') }
    $probe = Get-FieldValue $Settings 'delegateNestedFolderProbe'
    $named = ''
    if ($probe.Present -and (Test-IsJsonObject $probe.Value)) { $named = '{0}|{1}|{2}' -f $probe.Value.storeDisplayName, $probe.Value.folderName, $probe.Value.comParentPath }
    if ($named -cne "$SharedMailboxName|$script:SharedNestedFolder|$script:SharedParentFolder") { $Problems.Add("delegateNestedFolderProbe: must name '$script:SharedNestedFolder' in '$script:SharedParentFolder' of that mailbox, which T2/LiveSharedMailboxTests leaves there.") }
}

# The section's values as a read-only profile that holds one account alone has them. A new object; the section is left as it is.
function New-OneAccountValues {
    param($Guest, [object[]] $ExchangeAccounts, [string] $Role, [string[]] $Delegates = @())
    $one = @($ExchangeAccounts | Where-Object { $null -ne $_ -and ([string]$_.role) -ceq $Role } | ForEach-Object { [string]$_.address })
    if ($one.Count -ne 1) { throw "REFUSING: testbed.json's exchangeVm.accounts records $($one.Count) accounts whose role is '$Role', and this profile holds exactly one." }
    $values = [ordered]@{}
    foreach ($property in $Guest.PSObject.Properties) { $values[$property.Name] = $property.Value }
    $values['machineProfile'] = 'ExchangeGuest'
    $values['testHubStoreDisplayName'] = $one[0]
    $values['expectedStoreDisplayNames'] = @($one[0])
    $values['indexedStoreDisplayNames'] = @($one[0])
    $values['expectedDelegateStoreDisplayNames'] = @($Delegates)
    $values['bystanderStoreDisplayNames'] = @()
    return [pscustomobject]$values
}

$script:TestAccountAloneNote = 'An Outlook profile of the Exchange test VM that holds the test account alone (New-LiveTestSettings.ps1 -TestAccountAlone). The real mailbox is not in it. machineProfile ExchangeGuest refuses every write.'

# What the second profile's file carries that the template has no field for: its note, and the nested folder.
function Add-SharedMailboxFields {
    param([System.Collections.IDictionary] $Document, [string] $SharedMailboxName)
    $Document['_sharedMailbox'] = 'The second Outlook profile of the Exchange test VM (New-LiveTestSettings.ps1 -SharedMailboxName): the real mailbox''s account alone, and the test account''s mailbox opened as somebody else''s, through the Full Access the real mailbox has to it. machineProfile ExchangeGuest refuses every write, in both.'
    $Document['delegateNestedFolderProbe'] = [ordered]@{ storeDisplayName = $SharedMailboxName; folderName = $script:SharedNestedFolder; comParentPath = $script:SharedParentFolder }
}

<#
    The rules for the Exchange test VM's own profile, machineProfile ExchangeTestAccount: the test account
    is the writable hub and every other mailbox a read-only bystander. The accounts and their roles are
    testbed.json's exchangeVm.accounts, and the file is held to that record field by field: the hub is the
    account whose role is 'hub', the bystanders are exactly those whose role is 'bystander', all are watched
    and indexed, and nothing else is named. No delegate, no generated population, no probe term, no corpus
    and no sink.
#>
function Add-ExchangeTestAccountProblems {
    param($Settings, [string] $VMName, [System.Collections.Generic.List[string]] $Problems, [object[]] $ExchangeAccounts = @())

    $hubs = @($ExchangeAccounts | Where-Object { $null -ne $_ -and ([string]$_.role) -ceq 'hub' } | ForEach-Object { [string]$_.address })
    $recordedBystanders = @($ExchangeAccounts | Where-Object { $null -ne $_ -and ([string]$_.role) -ceq 'bystander' } | ForEach-Object { [string]$_.address })
    if ($hubs.Count -ne 1) {
        $Problems.Add("machineProfile: 'ExchangeTestAccount' needs testbed.json's exchangeVm.accounts to record exactly one account whose role is 'hub' - the test account the suite may write in - and it records $($hubs.Count).")
        return
    }
    $recordedHub = $hubs[0]

    $hubValue = Get-FieldValue $Settings 'testHubStoreDisplayName'
    if (-not $hubValue.Present -or -not ($hubValue.Value -is [string])) {
        $Problems.Add("testHubStoreDisplayName: missing. On the Exchange VM it is the test account '$recordedHub'.")
    }
    elseif ($hubValue.Value -cne $recordedHub) {
        $Problems.Add("testHubStoreDisplayName: '$($hubValue.Value)' is not the account testbed.json's exchangeVm.accounts records as the hub ('$recordedHub'). The hub is where the suite writes; on the Exchange VM only the test account may be it.")
    }

    $expected = Get-StoreNameList -Settings $Settings -Field 'expectedStoreDisplayNames' -Problems $Problems
    $indexed = Get-StoreNameList -Settings $Settings -Field 'indexedStoreDisplayNames' -AllowEmpty -Problems $Problems
    $delegates = Get-StoreNameList -Settings $Settings -Field 'expectedDelegateStoreDisplayNames' -AllowEmpty -Problems $Problems
    $bystanders = Get-StoreNameList -Settings $Settings -Field 'bystanderStoreDisplayNames' -AllowEmpty -Problems $Problems
    $everyAccount = @($recordedHub) + $recordedBystanders
    if ($expected.Count -ne $everyAccount.Count -or @($everyAccount | Where-Object { -not (Test-NameIn -Name $_ -List $expected) }).Count -gt 0) {
        $Problems.Add("expectedStoreDisplayNames: must name every account testbed.json's exchangeVm.accounts records - $($everyAccount -join ', ') - and nothing else: the count tripwire watches them all.")
    }
    if ($indexed.Count -lt 1 -or $indexed[0] -cne $recordedHub -or $indexed.Count -ne $everyAccount.Count -or @($everyAccount | Where-Object { -not (Test-NameIn -Name $_ -List $indexed) }).Count -gt 0) {
        $Problems.Add("indexedStoreDisplayNames: must name the hub '$recordedHub' first and then every other recorded account - both mailboxes are cached and indexed, and several index tests read the first entry.")
    }
    if ($bystanders.Count -ne $recordedBystanders.Count -or @($recordedBystanders | Where-Object { -not (Test-NameIn -Name $_ -List $bystanders) }).Count -gt 0) {
        $Problems.Add("bystanderStoreDisplayNames: must name exactly the accounts testbed.json records as bystanders - $($recordedBystanders -join ', ') - so that no real mailbox falls into a tier any test may write to.")
    }
    if ($delegates.Count -gt 0) {
        $Problems.Add('expectedDelegateStoreDisplayNames: must be empty in the profile that holds the test account - its mailbox is somebody else''s only in the second profile, which -SharedMailboxName renders.')
    }

    $population = Get-FieldValue $Settings 'hubPopulationManifestPath'
    if (-not $population.Present) {
        $Problems.Add('hubPopulationManifestPath: missing. On the Exchange VM it is null: every population a test needs is built by the run and removed again.')
    }
    elseif ($null -ne $population.Value) {
        $Problems.Add('hubPopulationManifestPath: must be null on the Exchange VM - no generated population is kept in its test account; a run builds what it needs and removes it.')
    }

    $probe = Get-FieldValue $Settings 'probeTerm'
    if (-not $probe.Present) { $Problems.Add('probeTerm: missing. It is a string - empty on the Exchange VM.') }
    elseif (-not ($probe.Value -is [string])) { $Problems.Add('probeTerm: must be a string.') }
    elseif ($probe.Value.Length -gt 0) {
        $Problems.Add('probeTerm: must be empty on the Exchange VM - the probe population is not built there (Requires=ProbePopulation is filtered out).')
    }

    foreach ($block in @('subjectOnlyProbe', 'corpus', 'mailSink')) {
        $value = Get-FieldValue $Settings $block
        if ($value.Present -and $null -ne $value.Value) {
            $Problems.Add("${block}: must be absent on the Exchange VM - no corpus or probe population is built in a real mailbox, and its mail goes out through Exchange, to the test account alone.")
        }
    }
}

<#
    Every rule a rendered settings file must satisfy, applied to the parsed file and not to the values that
    went into it: what is checked is what will be read. $Assigned is testbed.json's
    corpusIdConvention.assigned, and $Populations its corpusIdConvention.populations.assigned.
#>
function Add-SettingsProblems {    param(
        $Settings,
        [string] $VMName,
        $Assigned,
        $Populations,
        [System.Collections.Generic.List[string]] $Problems,
        [string] $ExchangeVmName,
        [object[]] $ExchangeAccounts = @(),
        [string] $SharedMailboxName = ''
    )

    if (-not (Test-IsJsonObject $Settings)) {
        $Problems.Add('the settings are not a JSON object.')
        return
    }

    foreach ($property in $Settings.PSObject.Properties) {
        if ($property.Name.StartsWith('_')) { continue }
        if ($SharedMailboxName -and $property.Name -ceq 'delegateNestedFolderProbe') { continue }
        if ($script:TopLevelFields -cnotcontains $property.Name) {
            $Problems.Add("$($property.Name): not a field this script has a rule for.")
        }
    }

    # The Exchange VM has a rule set of its own. Chosen on the record and on the declaration, so that
    # neither can carry the other's profile: the Exchange VM may not render as Portable, which would let
    # the suite write in a real mailbox, and no other guest may render with an Exchange profile.
    $declared = Get-FieldValue $Settings 'machineProfile'
    $declaresExchange = $declared.Present -and $declared.Value -is [string] -and ($declared.Value -ceq 'ExchangeGuest' -or $declared.Value -ceq 'ExchangeTestAccount')
    $isExchangeVm = (-not [string]::IsNullOrEmpty($ExchangeVmName)) -and $VMName -ceq $ExchangeVmName
    if ($isExchangeVm -or $declaresExchange) {
        Add-ExchangeGuestProblems -Settings $Settings -VMName $VMName -IsExchangeVm $isExchangeVm -Problems $Problems -ExchangeAccounts $ExchangeAccounts -SharedMailboxName $SharedMailboxName
        return
    }

    # machineProfile - Portable, spelled exactly so.
    $machineProfile = Get-FieldValue $Settings 'machineProfile'
    if (-not $machineProfile.Present) {
        $Problems.Add("machineProfile: missing. Absent means Production to the loader, which this template cannot satisfy.")
    }
    elseif ($machineProfile.Value -is [string] -and $machineProfile.Value -ceq 'Portable') { }
    elseif ($machineProfile.Value -is [string] -and $machineProfile.Value -ceq 'Production') {
        $Problems.Add("machineProfile: 'Production' is a person's own machine, where no live test runs. A test guest is Portable: a population it lacks is announced as PROVED NOTHING and does not refuse the run, and its probe values come from the generator, not from real mail.")
    }
    else {
        $Problems.Add("machineProfile: must be the string 'Portable' (or 'Production', which this template cannot carry). Spell it exactly.")
    }

    # testHubStoreDisplayName - where the suite writes, and an address.
    $hub = $null
    $hubValue = Get-FieldValue $Settings 'testHubStoreDisplayName'
    if (-not $hubValue.Present) {
        $Problems.Add('testHubStoreDisplayName: missing. The hub is the one store the suite may write to; the loader refuses a file without one.')
    }
    else {
        $problem = Test-StoreName -Name $hubValue.Value -Where 'testHubStoreDisplayName'
        if ($null -ne $problem) { $Problems.Add($problem) }
        elseif ($hubValue.Value -cnotmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            $Problems.Add("testHubStoreDisplayName: '$($hubValue.Value)' is not shaped like an SMTP address. It doubles as one - tests call NewDraft(Hub, Hub, ...) and FindAccountBySmtp(Hub) - so the hub store must be named exactly as its account's address.")
        }
        else { $hub = $hubValue.Value }
    }

    # hubPopulationManifestPath - the manifest of the population generated into the hub. The hub is rebuilt
    # from it before every run (Testbed/guest/Reset-HubPopulation.ps1), and the frontier test reads it to
    # refuse a hub that was not rebuilt. It is named by the id testbed.json gives this guest's hub.
    $hubPopulations = @(@($Populations) | Where-Object {
            (Test-IsJsonObject $_) -and $_.guest -is [string] -and $_.guest -ceq $VMName -and
            $_.population -is [string] -and $_.population -ceq 'hub' })
    $hubPopulationId = $null
    if ($hubPopulations.Count -ne 1) {
        $Problems.Add("corpusIdConvention.populations.assigned in testbed.json has $($hubPopulations.Count) hub entries for guest '$VMName', where exactly one is needed - it is the id the hub population is built and rebuilt under, and so the name of the manifest hubPopulationManifestPath must point at.")
    }
    elseif (-not ($hubPopulations[0].corpusId -is [string]) -or $hubPopulations[0].corpusId -cnotmatch '^[A-Za-z0-9_-]+$') {
        $Problems.Add("corpusIdConvention.populations.assigned's hub entry for '$VMName' carries no usable corpusId - ASCII letters, digits, '-' or '_'.")
    }
    else { $hubPopulationId = [string]$hubPopulations[0].corpusId }

    $hubManifest = Get-FieldValue $Settings 'hubPopulationManifestPath'
    if (-not $hubManifest.Present) {
        $Problems.Add("hubPopulationManifestPath: missing. On a test guest it names the hub population's manifest: Testbed/guest/Reset-HubPopulation.ps1 rebuilds the hub from it before every run, and LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier reads it to refuse a hub nobody rebuilt. Left out, that test cannot tell a stale hub from a fresh one.")
    }
    elseif (-not ($hubManifest.Value -is [string]) -or $hubManifest.Value -cnotmatch '^[A-Za-z]:\\') {
        $Problems.Add('hubPopulationManifestPath: must be an absolute path on the guest, like C:\OutlookAI-Q5\corpus-<the hub population''s id>.jsonl.')
    }
    elseif ($null -ne $hubPopulationId) {
        $hubLeaf = $hubManifest.Value.Substring($hubManifest.Value.LastIndexOf('\') + 1)
        if (-not [string]::Equals($hubLeaf, "corpus-$hubPopulationId.jsonl", [System.StringComparison]::OrdinalIgnoreCase)) {
            $Problems.Add("hubPopulationManifestPath: the file must be named corpus-$hubPopulationId.jsonl - the id corpusIdConvention.populations assigns this guest's hub - not '$hubLeaf'. The manifest is the only thing that can tear the population down, and Reset-HubPopulation.ps1 reads the population's id off that name.")
        }
        $corpusPeekForManifest = Get-FieldValue $Settings 'corpus'
        if ($corpusPeekForManifest.Present -and (Test-IsJsonObject $corpusPeekForManifest.Value)) {
            $corpusManifestPeek = (Get-FieldValue $corpusPeekForManifest.Value 'manifestPath').Value
            if ($corpusManifestPeek -is [string] -and [string]::Equals($corpusManifestPeek, $hubManifest.Value, [System.StringComparison]::OrdinalIgnoreCase)) {
                $Problems.Add('hubPopulationManifestPath: is the same file as corpus.manifestPath. The hub population and the measurement corpus are two corpora, each with its own manifest; one file cannot be the teardown allowlist of both.')
            }
        }
    }

    $expected = Get-StoreNameList -Settings $Settings -Field 'expectedStoreDisplayNames' -Problems $Problems
    $indexed = Get-StoreNameList -Settings $Settings -Field 'indexedStoreDisplayNames' -AllowEmpty -Problems $Problems
    $delegates = Get-StoreNameList -Settings $Settings -Field 'expectedDelegateStoreDisplayNames' -AllowEmpty -Problems $Problems
    $bystanders = Get-StoreNameList -Settings $Settings -Field 'bystanderStoreDisplayNames' -AllowEmpty -Problems $Problems

    # The guest's own record in corpusIdConvention.assigned: which corpus id it may use, and whether it is
    # the indexed guest. The rules for the indexed list and for the corpus both read it.
    $mine = @(@($Assigned) | Where-Object { (Test-IsJsonObject $_) -and $_.guest -is [string] -and $_.guest -ceq $VMName })
    $entry = $null
    $guestIndexed = $null
    if ($mine.Count -ne 1) {
        $Problems.Add("corpusIdConvention.assigned in testbed.json has $($mine.Count) entries for guest '$VMName', where exactly one is needed - it is the record that says which corpus id this guest may use and whether it is the indexed guest.")
    }
    else {
        $entry = $mine[0]
        $indexedProperty = Get-ExactProperty $entry 'indexed'
        if ($null -ne $indexedProperty -and $indexedProperty.Value -is [bool]) { $guestIndexed = [bool]$indexedProperty.Value }
        else { $Problems.Add("corpusIdConvention.assigned's entry for '$VMName' carries no true/false 'indexed', so nothing says whether this guest's index is on - and the indexed list, the probe term and the subject-only probe all depend on it.") }
    }

    # The corpus store's name, looked up here because the order of the indexed list is checked against it.
    $corpusName = $null
    $corpusPeek = Get-FieldValue $Settings 'corpus'
    if ($corpusPeek.Present -and (Test-IsJsonObject $corpusPeek.Value)) {
        $peeked = (Get-FieldValue $corpusPeek.Value 'storeDisplayName').Value
        if ($peeked -is [string]) { $corpusName = $peeked }
    }

    if ($null -ne $hub -and $expected.Count -gt 0 -and -not (Test-NameIn $hub $expected)) {
        $Problems.Add("expectedStoreDisplayNames: does not name the hub '$hub'. It is the list the census walks, and the remediation console requires the hub in it.")
    }

    foreach ($store in $delegates) {
        if ($null -ne $hub -and [string]::Equals($store, $hub, [System.StringComparison]::OrdinalIgnoreCase)) {
            $Problems.Add("expectedDelegateStoreDisplayNames: names the hub '$store'. A delegate mailbox is read-only for tests; the hub is where they write.")
        }
        elseif (Test-NameIn $store $expected) {
            $Problems.Add("expectedDelegateStoreDisplayNames: '$store' is also in expectedStoreDisplayNames, which puts a read-only store inside the identity-draft grant - the write allowlist refuses to build at all.")
        }
    }

    foreach ($store in $bystanders) {
        if ($null -ne $hub -and [string]::Equals($store, $hub, [System.StringComparison]::OrdinalIgnoreCase)) {
            $Problems.Add("bystanderStoreDisplayNames: names the hub '$store'. The hub is where the suite writes; the tier refuses a hub declared a bystander.")
            continue
        }
        if (-not (Test-NameIn $store $expected)) {
            $Problems.Add("bystanderStoreDisplayNames: '$store' is not ALSO in expectedStoreDisplayNames. The tier would still census it, because it adds declared bystanders back in, but on a test guest every mounted store goes in the watched list: outlook_health's reachability check and list_accounts exactness read that list and nothing else. Name it in both.")
        }
    }

    # The tripwire's own refusal, restated: something watched must be non-hub AND denied every write.
    $policed = New-Object System.Collections.Generic.List[string]
    foreach ($store in (@($bystanders) + @($delegates))) {
        if ($null -ne $hub -and [string]::Equals($store, $hub, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        if (-not (Test-NameIn $store $policed.ToArray())) { $policed.Add($store) }
    }
    if ($policed.Count -eq 0) {
        $Problems.Add("bystanderStoreDisplayNames: declares nothing the count tripwire could fail on - no watched store that is both non-hub and denied every write. The tier refuses exactly this at start ('NO STORE THIS CENSUS WATCHES CAN PRODUCE A FAILURE'). Declare the plain bystander, and the corpus store, in bystanderStoreDisplayNames.")
    }

    # indexedStoreDisplayNames - the stores the index tier measures. The loader's own rules first
    # (watched, never a delegate, the hub included), then the order and the names a test guest keeps.
    foreach ($store in $indexed) {
        if (Test-NameIn $store $delegates) {
            $Problems.Add("indexedStoreDisplayNames: '$store' is a delegate mailbox. A delegate is indexed under its owner's subtree and has no index scope of its own; the loader refuses it.")
        }
        elseif (-not (Test-NameIn $store (@($expected) + @($bystanders)))) {
            $Problems.Add("indexedStoreDisplayNames: '$store' is in neither expectedStoreDisplayNames nor bystanderStoreDisplayNames, so the tests would read a store the count tripwire never censuses. The loader refuses it.")
        }
        elseif ($null -ne $corpusName -and [string]::Equals($store, $corpusName, [System.StringComparison]::OrdinalIgnoreCase)) { }
        elseif ($store -cnotmatch $script:AddressPattern) {
            $Problems.Add("indexedStoreDisplayNames: '$store' is not named as an address. Only the corpus - big enough to dominate the index's 2000-row discovery sample - may be named otherwise: a small store is found only through mail addressed to it, and the product's own search and outlook_health try that only for a name shaped like an address (MailService.ResolveFolderScope, ProbeStoreInIndex). Name the store as an .invalid address.")
        }
    }
    if ($indexed.Count -gt 0) {
        if ($null -ne $hub -and -not [string]::Equals($indexed[0], $hub, [System.StringComparison]::OrdinalIgnoreCase)) {
            $Problems.Add("indexedStoreDisplayNames: the hub '$hub' must come FIRST. Several index tests read entry 0 - the post-filter, the filter shapes, the sender filter - and the hub population is the one that carries attachments, unread mail and senders. The loader also refuses a non-empty list without the hub.")
        }
        if ($null -ne $corpusName -and (Test-NameIn $corpusName $indexed) -and
            -not [string]::Equals($indexed[$indexed.Count - 1], $corpusName, [System.StringComparison]::OrdinalIgnoreCase)) {
            $Problems.Add("indexedStoreDisplayNames: the corpus store '$corpusName' must come LAST. The exclude-subfolders measurement takes the first non-hub entry and needs a mail folder with populated children - which the bystander population has and the measurement corpus does not.")
        }
    }
    if ($guestIndexed -eq $true -and $indexed.Count -eq 0) {
        $Problems.Add("indexedStoreDisplayNames: empty, on the guest testbed.json records as INDEXED. Name the hub, the bystander and the corpus store - in that order.")
    }
    if ($guestIndexed -eq $false -and $indexed.Count -gt 0) {
        $Problems.Add("indexedStoreDisplayNames: names $($indexed.Count) store(s) on a guest testbed.json records as UNINDEXED. Nothing is indexed there, so every test measuring these would fail by construction; the list is [] and the index tests are deselected with Requires!=SearchIndex.")
    }

    # probeTerm - one word, set exactly when the guest has an index.
    $probeTerm = Get-FieldValue $Settings 'probeTerm'
    $probeText = $null
    if (-not $probeTerm.Present) { $Problems.Add('probeTerm: missing. It is a string - the generator''s probe term on the indexed guest, empty on the unindexed one.') }
    elseif (-not ($probeTerm.Value -is [string])) { $Problems.Add('probeTerm: must be a string.') }
    else {
        $probeText = [string]$probeTerm.Value
        if ($probeText.Length -gt 0 -and $probeText -cnotmatch '^[A-Za-z]{3,}$') {
            $Problems.Add("probeTerm: '$probeText' is not one plain word. The tests put it inside a CONTAINS phrase and a search query as it stands.")
        }
        if ($guestIndexed -eq $true -and $probeText.Length -eq 0) {
            $Problems.Add('probeTerm: empty on the INDEXED guest. Six index tests search for it - use the population generator''s own term, which corpus-plan --population hub prints.')
        }
        if ($guestIndexed -eq $false -and $probeText.Length -gt 0) {
            $Problems.Add("probeTerm: '$probeText' on a guest with no index. Leave it empty: it names a word 'proven to hit this machine's search index', and there is no index.")
        }
    }

    # subjectOnlyProbe - the mails that hold a word in their subject only, a part of the hub's population.
    $subjectProbe = Get-FieldValue $Settings 'subjectOnlyProbe'
    $subjectProbeStore = $null
    if ($subjectProbe.Present) {
        $block = $subjectProbe.Value
        if (-not (Test-IsJsonObject $block)) {
            $Problems.Add('subjectOnlyProbe: must be an object carrying every field. An absent one is left out of the file, never written as null or anything else.')
        }
        else {
            foreach ($inner in $block.PSObject.Properties) {
                if ($inner.Name.StartsWith('_')) { continue }
                if ($script:BlockFields['subjectOnlyProbe'] -cnotcontains $inner.Name) { $Problems.Add("subjectOnlyProbe.$($inner.Name): not a field this script has a rule for.") }
            }
            foreach ($name in @($script:BlockFields['subjectOnlyProbe'] | Where-Object { -not (Get-FieldValue $block $_).Present })) {
                $Problems.Add("subjectOnlyProbe.${name}: missing. The block is all or nothing - the loader refuses a partial one.")
            }
            $storeName = (Get-FieldValue $block 'storeDisplayName').Value
            $problem = Test-StoreName -Name $storeName -Where 'subjectOnlyProbe.storeDisplayName'
            if ($null -ne $problem) { $Problems.Add($problem) }
            else {
                $subjectProbeStore = $storeName
                if ($null -ne $hub -and -not [string]::Equals($storeName, $hub, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $Problems.Add("subjectOnlyProbe.storeDisplayName: '$storeName' is not the hub '$hub'. The generated population that holds the subject-only probe folder is the HUB's.")
                }
                if (-not (Test-NameIn $storeName $indexed)) {
                    $Problems.Add("subjectOnlyProbe.storeDisplayName: '$storeName' is not in indexedStoreDisplayNames, and every test of the subject-only probe reads it through the index.")
                }
            }
            $folderPath = (Get-FieldValue $block 'folderPath').Value
            if (-not ($folderPath -is [string]) -or [string]::IsNullOrWhiteSpace($folderPath) -or $folderPath.StartsWith('/') -or $folderPath.EndsWith('/') -or $folderPath.Contains('\')) {
                $Problems.Add('subjectOnlyProbe.folderPath: must be a store-relative path with forward slashes and none at either end, like Inbox/OutlookAI-Corpus-Folder-Notices.')
            }
            $subjectTerm = (Get-FieldValue $block 'subjectTerm').Value
            if (-not ($subjectTerm -is [string]) -or $subjectTerm -cnotmatch '^[A-Za-z]{5,}$') {
                $Problems.Add('subjectOnlyProbe.subjectTerm: must be one word of at least five letters - the prefix-stem test shortens it by two.')
            }
            $senderFragment = (Get-FieldValue $block 'senderFragment').Value
            if (-not ($senderFragment -is [string]) -or $senderFragment -cnotmatch '^[A-Za-z0-9]{3,}$') {
                $Problems.Add('subjectOnlyProbe.senderFragment: must be one word of letters and digits, at least three long.')
            }
        }
    }
    if ($guestIndexed -eq $true -and -not $subjectProbe.Present) {
        $Problems.Add('subjectOnlyProbe: absent on the INDEXED guest. The tests of a search in the subject alone read it, and the hub population holds the mails it names - corpus-plan --population hub prints the four values.')
    }
    if ($guestIndexed -eq $false -and $subjectProbe.Present) {
        $Problems.Add('subjectOnlyProbe: present on a guest with no index. Every test that reads it measures the index; leave it out (null in testbed.json).')
    }

    # A store that is named as an address is a made-up one, under RFC 2606's .invalid: an address that
    # could be reached might be somebody's.
    $allNamed = @()
    if ($null -ne $hub) { $allNamed += $hub }
    $allNamed += @($expected) + @($indexed) + @($delegates) + @($bystanders)
    if ($null -ne $corpusName) { $allNamed += $corpusName }
    if ($null -ne $subjectProbeStore) { $allNamed += $subjectProbeStore }
    $reported = @()
    foreach ($store in $allNamed) {
        if ($store -is [string] -and $store -cmatch $script:AddressPattern -and
            -not $store.EndsWith('.invalid', [System.StringComparison]::OrdinalIgnoreCase) -and $reported -notcontains $store) {
            $reported += $store
            $Problems.Add("'$store' is named as an address outside the RFC 2606 .invalid domain. A test guest's stores are synthetic; an address that can resolve is one somebody could own.")
        }
    }

    # corpus - all or nothing, a declared bystander, and the corpus the testbed record says it is.
    $corpusValue = Get-FieldValue $Settings 'corpus'
    $corpusStore = $null
    if ($corpusValue.Present) {
        $corpus = $corpusValue.Value
        if (-not (Test-IsJsonObject $corpus)) {
            $Problems.Add('corpus: must be an object carrying every field. An absent corpus is left out of the file, never written as null or anything else.')
        }
        else {
            foreach ($inner in $corpus.PSObject.Properties) {
                if ($inner.Name.StartsWith('_')) { continue }
                if ($script:BlockFields['corpus'] -cnotcontains $inner.Name) { $Problems.Add("corpus.$($inner.Name): not a field this script has a rule for.") }
            }
            $missing = @($script:BlockFields['corpus'] | Where-Object { -not (Get-FieldValue $corpus $_).Present })
            foreach ($name in $missing) { $Problems.Add("corpus.${name}: missing. A corpus block is all or nothing - the loader refuses a partial one.") }

            $storeName = (Get-FieldValue $corpus 'storeDisplayName').Value
            $problem = Test-StoreName -Name $storeName -Where 'corpus.storeDisplayName'
            if ($null -ne $problem) { $Problems.Add($problem) }
            else {
                $corpusStore = $storeName
                if (-not (Test-NameIn $storeName $bystanders)) {
                    $Problems.Add("corpus.storeDisplayName: '$storeName' is not declared in bystanderStoreDisplayNames. No test writes to a corpus; undeclared, it sits inside the identity-draft grant and the identity tests would draft into the measurement corpus.")
                }
                if (-not (Test-NameIn $storeName $expected)) {
                    $Problems.Add("corpus.storeDisplayName: '$storeName' is not in expectedStoreDisplayNames.")
                }
            }

            $corpusId = (Get-FieldValue $corpus 'corpusId').Value
            $idUsable = $false
            if (-not ($corpusId -is [string]) -or $corpusId -cnotmatch '^[A-Za-z0-9_-]+$') {
                $Problems.Add("corpus.corpusId: must be ASCII letters, digits, '-' or '_' - the id lands in every corpus subject, and CorpusPlan refuses anything else.")
            }
            else { $idUsable = $true }

            $manifest = (Get-FieldValue $corpus 'manifestPath').Value
            if (-not ($manifest -is [string]) -or $manifest -cnotmatch '^[A-Za-z]:\\') {
                $Problems.Add('corpus.manifestPath: must be an absolute path on the guest, like C:\OutlookAI-Q5\corpus-<corpusId>.jsonl.')
            }
            elseif ($idUsable) {
                $leaf = $manifest.Substring($manifest.LastIndexOf('\') + 1)
                if (-not [string]::Equals($leaf, "corpus-$corpusId.jsonl", [System.StringComparison]::OrdinalIgnoreCase)) {
                    $Problems.Add("corpus.manifestPath: the file must be named corpus-$corpusId.jsonl, not '$leaf'. Copy-FromGuest.ps1 collects corpus-*.jsonl and nothing else, and the manifest is the only thing that can tear the corpus down.")
                }
            }

            $seed = (Get-FieldValue $corpus 'seed').Value
            if (-not (Test-IsInteger $seed)) { $Problems.Add('corpus.seed: must be an integer, written without quotes or a decimal point.') }

            $anchorText = (Get-FieldValue $corpus 'anchorUtc').Value
            $anchor = ConvertFrom-AnchorText $anchorText
            if ($null -eq $anchor) { $Problems.Add('corpus.anchorUtc: must be yyyy-MM-dd or yyyy-MM-ddTHH:mm:ssZ - the two forms the corpus tooling reads as a UTC instant.') }

            $itemCount = (Get-FieldValue $corpus 'itemCount').Value
            if (-not (Test-IsInteger $itemCount) -or [decimal]$itemCount -lt 1 -or [decimal]$itemCount -gt [int]::MaxValue) {
                $Problems.Add('corpus.itemCount: must be a whole number above zero. The loader treats zero as "no corpus configured".')
            }

            $windows = (Get-FieldValue $corpus 'windowDays').Value
            if (-not ($windows -is [System.Array]) -or $windows.Count -eq 0) {
                $Problems.Add('corpus.windowDays: must list the measurement windows this guest asks about, in days. Empty means every window, including the one-day one, which forces a corpus rebuild every day.')
            }
            else {
                $seenWindows = @()
                foreach ($day in $windows) {
                    if (-not (Test-IsInteger $day) -or [decimal]$day -lt 1 -or [decimal]$day -gt [int]::MaxValue) {
                        $Problems.Add('corpus.windowDays: every entry must be a whole number of days above zero.')
                    }
                    elseif ($seenWindows -contains [long]$day) { $Problems.Add("corpus.windowDays: lists $day twice.") }
                    else { $seenWindows += [long]$day }
                }
            }

            # The testbed record assigns each guest its corpus id, and holds the build parameters once a
            # build has produced them. A guest without a record was told so above.
            if ($null -ne $entry) {
                $minimum = (Get-FieldValue $entry 'minimumItemCount').Value
                if ((Test-IsInteger $minimum) -and (Test-IsInteger $itemCount) -and [decimal]$itemCount -lt [decimal]$minimum) {
                    $Problems.Add("corpus.itemCount: $itemCount, below the $minimum corpusIdConvention requires for '$($entry.corpusId)'. The index tier's latency bounds are tests only against an index of production scale - see that entry's _minimumItemCount - so this guest's corpus is rebuilt at that size, not rendered at this one.")
                }
                if ($idUsable -and $entry.corpusId -cne $corpusId) {
                    $Problems.Add("corpus.corpusId: '$corpusId' is not the id corpusIdConvention assigns to '$VMName', which is '$($entry.corpusId)'. Two guests sharing an id overwrite each other's manifest.")
                }
                if ($null -eq $entry.seed -or $null -eq $entry.anchor -or $null -eq $entry.itemCount) {
                    $Problems.Add("corpus: corpusIdConvention does not record the build parameters of corpus '$($entry.corpusId)' - not all of its seed, anchor and itemCount are there. If it is built, record them there first, from the manifest's header line, so the testbed record and this guest's settings describe one corpus. If it is not, set this guest's corpus to null.")
                }
                else {
                    if ((Test-IsInteger $seed) -and (Test-IsInteger $entry.seed) -and [decimal]$seed -ne [decimal]$entry.seed) {
                        $Problems.Add("corpus.seed: $seed, where corpusIdConvention records $($entry.seed) for '$($entry.corpusId)'.")
                    }
                    if ((Test-IsInteger $itemCount) -and (Test-IsInteger $entry.itemCount) -and [decimal]$itemCount -ne [decimal]$entry.itemCount) {
                        $Problems.Add("corpus.itemCount: $itemCount, where corpusIdConvention records $($entry.itemCount) for '$($entry.corpusId)'.")
                    }
                    $recordedAnchor = ConvertFrom-AnchorText $entry.anchor
                    if ($null -eq $recordedAnchor) {
                        $Problems.Add("corpus: corpusIdConvention's anchor for '$($entry.corpusId)' is not a yyyy-MM-dd date, so nothing can be compared with it.")
                    }
                    elseif ($null -ne $anchor -and $anchor -ne $recordedAnchor) {
                        $Problems.Add("corpus.anchorUtc: $anchorText, where corpusIdConvention records $($entry.anchor) for '$($entry.corpusId)'.")
                    }
                }
            }
        }
    }

    # mailSink - all or nothing, loopback only.
    $sinkValue = Get-FieldValue $Settings 'mailSink'
    if ($sinkValue.Present) {
        $sink = $sinkValue.Value
        if (-not (Test-IsJsonObject $sink)) {
            $Problems.Add('mailSink: must be an object carrying every field. An absent sink is left out of the file, never written as null or anything else.')
        }
        else {
            foreach ($inner in $sink.PSObject.Properties) {
                if ($inner.Name.StartsWith('_')) { continue }
                if ($script:BlockFields['mailSink'] -cnotcontains $inner.Name) { $Problems.Add("mailSink.$($inner.Name): not a field this script has a rule for.") }
            }
            foreach ($name in @('submitHost', 'retrieveHost')) {
                $hostValue = (Get-FieldValue $sink $name).Value
                if (-not ($hostValue -is [string]) -or $script:LoopbackHosts -notcontains $hostValue) {
                    $Problems.Add("mailSink.${name}: must be loopback ($($script:LoopbackHosts -join ', ')). A sink reachable any other way is an open relay on a test VM.")
                }
            }
            foreach ($name in @('submitPort', 'retrievePort')) {
                $port = (Get-FieldValue $sink $name).Value
                if (-not (Test-IsInteger $port) -or [decimal]$port -lt 1 -or [decimal]$port -gt 65535) {
                    $Problems.Add("mailSink.${name}: must be a port number, 1 to 65535. The loader treats zero as 'not configured' and refuses the block as partial.")
                }
            }
            $timeout = (Get-FieldValue $sink 'connectTimeoutMs').Value
            if (-not (Test-IsInteger $timeout) -or [decimal]$timeout -lt 1 -or [decimal]$timeout -gt [int]::MaxValue) {
                $Problems.Add('mailSink.connectTimeoutMs: must be a whole number of milliseconds above zero.')
            }
        }
    }

    # One spelling per store. The tier compares names ignoring case, so two spellings are one store
    # written two ways - which reads as two stores to anybody checking the file by eye.
    $spellings = @{}
    $named = New-Object System.Collections.Generic.List[object]
    if ($null -ne $hub) { $named.Add(@('testHubStoreDisplayName', $hub)) }
    foreach ($store in $expected) { $named.Add(@('expectedStoreDisplayNames', $store)) }
    foreach ($store in $indexed) { $named.Add(@('indexedStoreDisplayNames', $store)) }
    foreach ($store in $delegates) { $named.Add(@('expectedDelegateStoreDisplayNames', $store)) }
    foreach ($store in $bystanders) { $named.Add(@('bystanderStoreDisplayNames', $store)) }
    if ($null -ne $corpusStore) { $named.Add(@('corpus.storeDisplayName', $corpusStore)) }
    if ($null -ne $subjectProbeStore) { $named.Add(@('subjectOnlyProbe.storeDisplayName', $subjectProbeStore)) }
    foreach ($pair in $named) {
        $key = $pair[1].ToLowerInvariant()
        if (-not $spellings.ContainsKey($key)) { $spellings[$key] = $pair; continue }
        if ($spellings[$key][1] -cne $pair[1]) {
            $Problems.Add("$($pair[0]): spells '$($pair[1])', where $($spellings[$key][0]) spells it '$($spellings[$key][1])'. The tier treats them as one store; spell it one way.")
        }
    }
}

<#
    The stores a settings file lets the suite write to besides the hub, for the identity tests: drafts,
    and on a guest whose mailboxes are data files also contacts and a contacts folder of a test's own
    (StoreWriteAllowlist). Printed on every render, because the file itself never states them outright.
#>
function Get-IdentityGrant {
    param($Settings)
    $hub = (Get-FieldValue $Settings 'testHubStoreDisplayName').Value
    $bystanders = @((Get-FieldValue $Settings 'bystanderStoreDisplayNames').Value)
    $grant = New-Object System.Collections.Generic.List[string]
    foreach ($store in @((Get-FieldValue $Settings 'expectedStoreDisplayNames').Value)) {
        if ([string]::Equals($store, $hub, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        if (Test-NameIn $store $bystanders) { continue }
        $grant.Add($store)
    }
    return , $grant.ToArray()
}

# ---------------------------------------------------------------------------------------------
# Where the file may go.
# ---------------------------------------------------------------------------------------------

<#
    The refusal for a path with a live-fixtures directory in it, or $null. Pure text: each segment
    is compared the way Windows will resolve it - case ignored, trailing dots and spaces dropped,
    and anything after a ':' that is not a drive letter treated as the alternate-data-stream suffix
    it would be.
#>
function Get-ForbiddenSegmentProblem {
    param([string] $Resolved, [string] $Asked, [string] $How)
    $segments = $Resolved -split '[\\/]'
    for ($i = 0; $i -lt $segments.Count; $i++) {
        $segment = $segments[$i]
        $colon = $segment.IndexOf(':')
        if ($colon -ge 0 -and -not ($colon -eq 1 -and $segment.Length -eq 2)) { $segment = $segment.Substring(0, $colon) }
        $segment = $segment.TrimEnd('.', ' ')
        if ([string]::Equals($segment, $script:ForbiddenDirectory, [System.StringComparison]::OrdinalIgnoreCase)) {
            return ("REFUSING to write live-test settings to '$Asked': $How '$Resolved', which is inside a directory called " +
                "live-fixtures. On the host, McpServer/**/live-fixtures/ holds the maintainer's REAL live-test-settings.json, for his " +
                "production profile, and this script never writes, overwrites or moves anything in a live-fixtures directory, however " +
                "the path is spelled. Nothing was read and nothing was written. Render into scratch - leave -OutPath off for " +
                ".work\live-test-settings\<VMName>\ - and land the file in the GUEST's live-fixtures directory with the " +
                "Copy-ToGuest.ps1 line this script prints.")
        }
    }
    return $null
}

function Find-GitWorkTree {
    param([string] $Directory)
    $dir = $Directory
    while ($dir) {
        $dotGit = [System.IO.Path]::Combine($dir, '.git')
        if ([System.IO.Directory]::Exists($dotGit) -or [System.IO.File]::Exists($dotGit)) { return $dir }
        $parent = [System.IO.Path]::GetDirectoryName($dir)
        if (-not $parent -or $parent -eq $dir) { return $null }
        $dir = $parent
    }
    return $null
}

<#
    Where Windows says a path really is. Walks up to the deepest directory that exists - the output file
    itself is never opened - asks for that directory's final path, and puts the rest back on. Returns
    $null when no part of the path exists.
#>
function Get-CanonicalPath {
    param([string] $FullPath)
    $leaf = [System.IO.Path]::GetFileName($FullPath)
    $tail = New-Object System.Collections.Generic.List[string]
    $dir = [System.IO.Path]::GetDirectoryName($FullPath)
    while ($dir -and -not [System.IO.Directory]::Exists($dir)) {
        $tail.Insert(0, [System.IO.Path]::GetFileName($dir))
        $next = [System.IO.Path]::GetDirectoryName($dir)
        if (-not $next -or $next -eq $dir) { $dir = $null; break }
        $dir = $next
    }
    if (-not $dir) { return $null }

    # Win32File.FinalPath gives it without Windows' \\?\ prefix.
    $final = [OutlookAI.Testbed.LiveSettingsPathProbe]::FinalPath($dir)

    $result = $final
    foreach ($segment in $tail) { $result = [System.IO.Path]::Combine($result, $segment) }
    return [System.IO.Path]::Combine($result, $leaf)
}

<#
    The refusal for an output path, or $null. The live-fixtures rule runs first and on the text alone, so
    the path that matters most is refused before this asks the disk anything.
#>
function Get-OutputPathProblem {
    param([string] $Path)

    if ([string]::IsNullOrWhiteSpace($Path)) { return 'REFUSING: no output path was given.' }

    try {
        $provider = $null
        $drive = $null
        $unresolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path, [ref]$provider, [ref]$drive)
        if ($null -eq $provider -or $provider.Name -ne 'FileSystem') {
            return "REFUSING to write live-test settings to '$Path': it is not a file-system path."
        }
        $full = [System.IO.Path]::GetFullPath($unresolved)
    }
    catch {
        return "REFUSING to write live-test settings to '$Path': it cannot be resolved to a plain file path ($($_.Exception.Message)), so nothing can say where it would land."
    }

    $problem = Get-ForbiddenSegmentProblem -Resolved $full -Asked $Path -How 'it resolves to'
    if ($null -ne $problem) { return $problem }

    if ($full.EndsWith('\') -or $full.EndsWith('/') -or [string]::IsNullOrEmpty([System.IO.Path]::GetFileName($full))) {
        return "REFUSING to write live-test settings to '$Path': it names a directory, not a file."
    }

    try { $canonical = Get-CanonicalPath -FullPath $full }
    catch {
        return "REFUSING to write live-test settings to '$Path': Windows could not say where '$full' really is ($($_.Exception.Message)). A path this script cannot resolve is a path it cannot prove is safe."
    }
    if ($null -eq $canonical) {
        return "REFUSING to write live-test settings to '$Path': no part of '$full' exists, not even its drive."
    }

    $problem = Get-ForbiddenSegmentProblem -Resolved $canonical -Asked $Path -How 'through a junction, a symbolic link, a substituted or mapped drive or a short name, it really is'
    if ($null -ne $problem) { return $problem }

    $tree = Find-GitWorkTree -Directory ([System.IO.Path]::GetDirectoryName($canonical))
    if ($null -ne $tree) {
        $scratch = $tree.TrimEnd('\') + '\.work\'
        if (-not $canonical.StartsWith($scratch, [System.StringComparison]::OrdinalIgnoreCase)) {
            return ("REFUSING to write live-test settings to '$Path': it lands in the git working tree at '$tree', outside that " +
                "tree's gitignored scratch. Inside a working tree this script writes only under .work\ - so a render can never " +
                "replace a tracked file, in this checkout or in another one. Leave -OutPath off, or point it under '$scratch'.")
        }
    }
    return $null
}

<#
    Whether an existing file may be replaced, or $null. Never reads it: the questions are what it
    is, not what it holds.
#>
function Get-OverwriteProblem {
    param([string] $FullPath, [bool] $InsideWorkTree, [bool] $Force)
    if ([System.IO.Directory]::Exists($FullPath)) {
        return "REFUSING to write live-test settings to '$FullPath': a directory is already there."
    }
    if (-not [System.IO.File]::Exists($FullPath)) { return $null }

    $attributes = [System.IO.File]::GetAttributes($FullPath)
    if (($attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
        return "REFUSING to replace '$FullPath': it is a link. Replacing it would unlink it rather than write through it, but a link here is almost certainly a mistake worth looking at first. Remove it yourself if it is not."
    }
    $links = [OutlookAI.Testbed.LiveSettingsPathProbe]::LinkCount($FullPath)
    if ($links -gt 1) {
        return "REFUSING to replace '$FullPath': it is one of $links hard links to the same file. Replacing it would detach this name rather than change the others, but a hard link here is almost certainly a mistake worth looking at first. Remove it yourself if it is not."
    }
    if (-not $InsideWorkTree -and -not $Force) {
        return "REFUSING to replace '$FullPath', which already exists: it is outside every git working tree, so this script cannot tell a previous render from anything else. Pass -Force if replacing it is what you mean."
    }
    return $null
}

function Format-CopyToGuestLine {
    param([string] $VMName, [string] $RenderedPath)
    $destination = $script:GuestSourceRoot.TrimEnd('\') + '\' + $script:GuestSettingsRelative
    $pathArgument = $RenderedPath
    if ($pathArgument.Contains(' ')) { $pathArgument = '"' + $pathArgument + '"' }
    return "pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName $VMName -Path $pathArgument -Destination $destination"
}

<#
    Writes a new file beside the target and renames it over the target's name. A hard link or a symbolic
    link at the destination would so be unlinked, never written through; both are refused before this
    runs. The bytes are ASCII: the writer above escapes everything else.
#>
function Write-RenderedFile {
    param([string] $FullPath, [string] $Text)
    if ($Text -match '[^\x00-\x7F]') { throw 'Internal error: the rendered text is not pure ASCII, so it was not written.' }
    $directory = [System.IO.Path]::GetDirectoryName($FullPath)
    if (-not [System.IO.Directory]::Exists($directory)) { [void][System.IO.Directory]::CreateDirectory($directory) }
    $temporary = [System.IO.Path]::Combine($directory, '.' + [System.IO.Path]::GetFileName($FullPath) + '.' + [guid]::NewGuid().ToString('N') + '.tmp')
    $bytes = [System.Text.Encoding]::ASCII.GetBytes($Text)
    $stream = New-Object System.IO.FileStream($temporary, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try {
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush($true)
    }
    finally { $stream.Dispose() }
    try {
        if ([System.IO.File]::Exists($FullPath)) { [System.IO.File]::Delete($FullPath) }
        [System.IO.File]::Move($temporary, $FullPath)
    }
    catch {
        if ([System.IO.File]::Exists($temporary)) { [System.IO.File]::Delete($temporary) }
        throw
    }
}

<#
    A path as a reader of the rendered file should see it: repository-relative with forward slashes
    when it is inside $Root, in full when it is not.
#>
function Get-DisplayPath {
    param([string] $Path, [string] $Root)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $prefix = $Root.TrimEnd('\') + '\'
    if ($full.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $full.Substring($prefix.Length).Replace('\', '/')
    }
    return $full
}

function Get-GitProvenance {
    param([string] $Root, [string[]] $Inputs)
    # For the reader of the file only: a render is right or wrong by its checks. So a git that is missing
    # or fails is reported as 'unknown' and stops nothing.
    $inside = @($Inputs | Where-Object { -not [System.IO.Path]::IsPathRooted($_) })
    $outside = @($Inputs | Where-Object { [System.IO.Path]::IsPathRooted($_) })

    $text = $null
    try {
        $head = @(Invoke-NativeCommand { & git -C $Root rev-parse HEAD 2>$null })
        if ($LASTEXITCODE -ne 0 -or $head.Count -eq 0) { $text = 'an unknown repository commit (git did not answer)' }
        else {
            $text = "repository commit $(([string]$head[0]).Trim())"
            if ($inside.Count -gt 0) {
                $dirty = @(Invoke-NativeCommand { & git -C $Root status --porcelain -- $inside 2>$null })
                if ($LASTEXITCODE -eq 0 -and $dirty.Count -gt 0) {
                    $text += " WITH UNCOMMITTED CHANGES to $($inside -join ' or '), so that commit does not fully describe these values"
                }
            }
        }
    }
    catch { $text = 'an unknown repository commit (git is not available)' }
    if ($outside.Count -gt 0) { $text += "; $($outside -join ' and ') is outside the repository, so no commit describes it" }
    return $text
}

function Read-TextFile {
    param([string] $Path, [string] $What)
    if (-not [System.IO.File]::Exists($Path)) { throw "$What is not at $Path." }
    return [System.IO.File]::ReadAllText($Path)
}

<#
    The Exchange VM's mailboxes are real and this repository is public, so testbed.json names each by a
    placeholder under the reserved .invalid domain - '<role>@exchange-vm.invalid', in exchangeVm.accounts
    and in the VM's liveTestSettings section. The address is read while rendering, from the account's own
    gitignored credential file: the "account" field of the credentialFile that exchangeVm.accounts names,
    in the main checkout's live-fixtures, through Get-ExchangeCredential.ps1 -AddressOf, which decrypts
    nothing. On the guest, T2/LiveMailboxIdentity.cs refuses the tier unless the hub the rendered file
    names is an account signed in there.
#>
$script:ExchangeAddressPlaceholder = '^(?<role>[a-z]+)@exchange-vm\.invalid$'

# Every placeholder a JSON node holds, anywhere in it, sorted and once each.
function Get-ExchangeAddressPlaceholders {
    param($Node)
    $found = New-Object System.Collections.Generic.List[string]
    $stack = New-Object System.Collections.Generic.Stack[object]
    $stack.Push($Node)
    while ($stack.Count -gt 0) {
        $n = $stack.Pop()
        if ($null -eq $n) { continue }
        if ($n -is [string]) {
            if ($n -cmatch $script:ExchangeAddressPlaceholder) { $found.Add($n) }
            continue
        }
        if ($n -is [System.Array]) { foreach ($x in $n) { $stack.Push($x) }; continue }
        if (Test-IsJsonObject $n) { foreach ($p in $n.PSObject.Properties) { $stack.Push($p.Value) } }
    }
    return @($found | Sort-Object -Unique)
}

# The address placeholders a render has to resolve: those in the guest's own settings, and for the Exchange
# VM its accounts' too. Another guest renders none of the accounts, so they must not count there: every
# render of an Outlook guest would be refused.
function Get-RenderPlaceholders {
    param($GuestSettings, [object[]] $ExchangeAccounts, [bool] $IsExchangeVm)
    $own = @(Get-ExchangeAddressPlaceholders $GuestSettings)
    if (-not $IsExchangeVm) { return $own }
    return @($own + @(Get-ExchangeAddressPlaceholders @($ExchangeAccounts | ForEach-Object { $_.address })))
}

# Role -> address, one per account exchangeVm.accounts records, each read by $AddressOf from the
# account's credential file. Two roles naming one mailbox are refused: the hub and a bystander would
# be the same store, written and watched at once.
function Get-ExchangeAddressMap {
    param([object[]] $Accounts, [scriptblock] $AddressOf)
    $map = @{}
    foreach ($a in @($Accounts | Where-Object { $null -ne $_ })) {
        $role = [string]$a.role
        $file = [string]$a.credentialFile
        if (-not $role -or -not $file) { throw "REFUSING: every account exchangeVm.accounts records needs a role and a credentialFile; one has role '$role' and credentialFile '$file'." }
        if ($map.ContainsKey($role)) { throw "REFUSING: exchangeVm.accounts records two accounts with the role '$role'." }
        $address = ([string](& $AddressOf $file)).Trim()
        if (-not $address) { throw "REFUSING: $file gives no address for the $role." }
        $map[$role] = $address
    }
    $distinct = @($map.Values | ForEach-Object { $_.ToLowerInvariant() } | Sort-Object -Unique)
    if ($distinct.Count -ne $map.Count) { throw "REFUSING: two of exchangeVm.accounts' credential files name the same address, so two roles would be one mailbox." }
    return $map
}

# A value with every placeholder replaced by its role's address; a list stays a list. A placeholder
# whose role no account has is a problem, and is left in place.
function Resolve-ExchangeAddressPlaceholders {
    param($Value, [hashtable] $Map, [System.Collections.Generic.List[string]] $Problems, [string] $Where)
    if ($Value -is [string]) {
        $m = [regex]::Match($Value, $script:ExchangeAddressPlaceholder)
        if (-not $m.Success) { return $Value }
        $role = $m.Groups['role'].Value
        if ($Map.ContainsKey($role)) { return [string]$Map[$role] }
        $Problems.Add("$Where holds '$Value', and exchangeVm.accounts records no account with the role '$role'.")
        return $Value
    }
    if ($Value -is [System.Array]) {
        $copy = New-Object object[] $Value.Length
        for ($i = 0; $i -lt $Value.Length; $i++) { $copy[$i] = Resolve-ExchangeAddressPlaceholders -Value $Value[$i] -Map $Map -Problems $Problems -Where $Where }
        return , $copy
    }
    return $Value
}

# The main checkout of the repository $Root belongs to: the parent of git's common directory. The
# gitignored credential files stand there, and a worktree has none.
function Get-MainCheckout {
    param([string] $Root)
    $common = @(Invoke-NativeCommand { & git -C $Root rev-parse --path-format=absolute --git-common-dir 2>$null })
    if ($LASTEXITCODE -ne 0 -or $common.Count -eq 0) { throw "REFUSING: $Root is not a git checkout, so the main checkout that holds the Exchange VM's credential files is unknown. Pass -CredentialRoot." }
    return (Split-Path -Parent ([System.IO.Path]::GetFullPath(([string]$common[0]).Trim())))
}

# The helpers the scripts share: Invoke-NativeCommand and the self-test's assertions.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

if ($SelfTest) { . (Join-Path $PSScriptRoot 'New-LiveTestSettings.SelfTest.ps1'); exit (Invoke-SelfTest) }

# =============================================================================================
# The render.
# =============================================================================================

# 1. The guest name, before it is used to build any path.
if ($VMName -cnotmatch '^[A-Za-z0-9][A-Za-z0-9-]{0,63}$') {
    throw "REFUSING: '$VMName' is not a VM name this script will use - letters, digits and hyphens only. It becomes part of a path."
}

$repoFull = [System.IO.Path]::GetFullPath($RepoRoot).TrimEnd('\')
if (-not $TemplatePath) { $TemplatePath = Join-Path $repoFull 'Testbed\live-test-settings.template.json' }
if (-not $TestbedJsonPath) { $TestbedJsonPath = Join-Path $repoFull 'Testbed\testbed.json' }
if (-not $OutPath) { $OutPath = Join-Path $repoFull (Join-Path '.work\live-test-settings' (Join-Path $VMName 'live-test-settings.json')) }

# 2. Where it may go - before anything is read, so that the most dangerous mistake is refused first.
$pathProblem = Get-OutputPathProblem -Path $OutPath
if ($null -ne $pathProblem) { throw $pathProblem }
$outFull = [System.IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutPath))
$outCanonical = Get-CanonicalPath -FullPath $outFull
$insideWorkTree = ($null -ne (Find-GitWorkTree -Directory ([System.IO.Path]::GetDirectoryName($outCanonical))))
$overwriteProblem = Get-OverwriteProblem -FullPath $outFull -InsideWorkTree $insideWorkTree -Force ([bool]$Force)
if ($null -ne $overwriteProblem) { throw $overwriteProblem }

# 3. The template, and the guest's values.
$template = ConvertFrom-JsonText -Text (Read-TextFile $TemplatePath 'The template') -What "The template ($TemplatePath)"
$shape = Get-TemplateFields -Template $template
# Assigned, never wrapped in @(): the function returns its array with the comma operator, and
# @() around that nests it - an empty list would then count as one problem.
$drift = Get-TemplateDriftProblems -Fields $shape.Fields
$templateProblems = @($shape.Problems) + $drift
if ($templateProblems.Count -gt 0) {
    $message = "REFUSING: the template at $TemplatePath has changed shape, and filling it now would produce a settings file nobody checked:`n  - " +
        ($templateProblems -join "`n  - ") + "`nTools/Checks/check-testbed-references.ps1 check 8 holds it to Testbed/live-test-settings.example.json; teach this script any new field before rendering."
    throw $message
}

$templateShown = Get-DisplayPath -Path $TemplatePath -Root $repoFull
$valuesShown = Get-DisplayPath -Path $TestbedJsonPath -Root $repoFull
$testbed = ConvertFrom-JsonText -Text (Read-TextFile $TestbedJsonPath 'testbed.json') -What "testbed.json ($TestbedJsonPath)"
$section = Get-ExactProperty $testbed 'liveTestSettings'
if ($null -eq $section -or -not (Test-IsJsonObject $section.Value)) {
    throw "REFUSING: $TestbedJsonPath has no liveTestSettings section, so there is nothing to render from."
}
$guestProperty = Get-ExactProperty $section.Value $VMName
if ($null -eq $guestProperty) {
    $known = @($section.Value.PSObject.Properties | Where-Object { -not $_.Name.StartsWith('_') } | ForEach-Object { $_.Name })
    throw "REFUSING: testbed.json's liveTestSettings has no section for '$VMName'. It has: $($known -join ', '). The name must match exactly - it is the Hyper-V VM name."
}

# The Exchange VM, if testbed.json records one: its own rule set and its own notes.
$exchangeVmName = $null
$exchangeRecord = Get-ExactProperty $testbed 'exchangeVm'
if ($null -ne $exchangeRecord -and (Test-IsJsonObject $exchangeRecord.Value)) {
    $exchangeNameProperty = Get-ExactProperty $exchangeRecord.Value 'vmName'
    if ($null -ne $exchangeNameProperty -and $exchangeNameProperty.Value -is [string]) { $exchangeVmName = $exchangeNameProperty.Value }
}
$isExchangeVm = (-not [string]::IsNullOrEmpty($exchangeVmName)) -and $VMName -ceq $exchangeVmName
$exchangeAccounts = @()
if ($null -ne $exchangeRecord -and (Test-IsJsonObject $exchangeRecord.Value)) {
    $accountsProperty = Get-ExactProperty $exchangeRecord.Value 'accounts'
    if ($null -ne $accountsProperty -and $null -ne $accountsProperty.Value) { $exchangeAccounts = @($accountsProperty.Value) }
}

# The Exchange VM's real addresses, read now from its credential files: testbed.json holds only
# placeholders for them.
$placeholders = @(Get-RenderPlaceholders $guestProperty.Value $exchangeAccounts $isExchangeVm)
if ($placeholders.Count -gt 0) {
    if (-not $isExchangeVm) {
        throw "REFUSING: liveTestSettings.$VMName holds $(@($placeholders | Sort-Object -Unique) -join ', '), the Exchange VM's address placeholders, and '$VMName' is not the Exchange VM. Nothing was written."
    }
    if (-not $CredentialRoot) { $CredentialRoot = Get-MainCheckout -Root $repoFull }
    $addressOf = { param([string] $File) & (Join-Path $PSScriptRoot 'Get-ExchangeCredential.ps1') -RepoRoot $CredentialRoot -AddressOf $File }
    $addressMap = Get-ExchangeAddressMap -Accounts $exchangeAccounts -AddressOf $addressOf
    $placeholderProblems = New-Object System.Collections.Generic.List[string]
    foreach ($property in @($guestProperty.Value.PSObject.Properties)) {
        $property.Value = Resolve-ExchangeAddressPlaceholders -Value $property.Value -Map $addressMap -Problems $placeholderProblems -Where "liveTestSettings.$VMName.$($property.Name)"
    }
    $exchangeAccounts = @($exchangeAccounts | ForEach-Object {
            [pscustomobject]@{ address = (Resolve-ExchangeAddressPlaceholders -Value ([string]$_.address) -Map $addressMap -Problems $placeholderProblems -Where 'exchangeVm.accounts'); role = $_.role; credentialFile = $_.credentialFile }
        })
    if ($placeholderProblems.Count -gt 0) { throw ("REFUSING: " + ($placeholderProblems -join ' ') + ' Nothing was written.') }
    Write-Host "The Exchange VM's $($addressMap.Count) addresses: read from their credential files in $CredentialRoot."
}

$guestValues = $guestProperty.Value
if ($SharedMailboxName) {
    if (-not $isExchangeVm) { throw "REFUSING: -SharedMailboxName renders the Exchange VM's second Outlook profile, and '$VMName' is not the Exchange VM. Nothing was written." }
    $guestValues = New-OneAccountValues -Guest $guestValues -ExchangeAccounts $exchangeAccounts -Role 'bystander' -Delegates $SharedMailboxName
}
if ($TestAccountAlone) {
    if (-not $isExchangeVm -or $SharedMailboxName) { throw "REFUSING: -TestAccountAlone renders an Outlook profile of the Exchange VM with the test account alone: not for '$VMName', and not with -SharedMailboxName. Nothing was written." }
    $guestValues = New-OneAccountValues -Guest $guestValues -ExchangeAccounts $exchangeAccounts -Role 'hub'
}
$resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $guestValues -Where "liveTestSettings.$VMName"
if ($resolved.Problems.Count -gt 0) {
    $message = "REFUSING to render live-test settings for '$VMName': $($resolved.Problems.Count) value(s) in the liveTestSettings.$VMName section of $valuesShown are not ready:`n  - " +
        ($resolved.Problems -join "`n  - ") +
        "`nA placeholder is a value only the guest can supply: read it there - over COM, from the TIER profile the live tier runs under - and write it into $valuesShown. Nothing was written."
    throw $message
}

# 4. Render.
$provenance = Get-GitProvenance -Root $repoFull -Inputs @($valuesShown, $templateShown)
$document = New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $VMName -Provenance $provenance -RenderedAtUtc ([datetime]::UtcNow) -TemplateShown $templateShown -ValuesShown $valuesShown -ExchangeGuest:$isExchangeVm
if ($SharedMailboxName) { Add-SharedMailboxFields -Document $document -SharedMailboxName $SharedMailboxName }
if ($TestAccountAlone) { $document['_exchangeGuest'] = $script:TestAccountAloneNote }
$text = (ConvertTo-JsonLiteral -Value $document) + "`n"

# 5. Check the file's text, which is what will be read, and not the values that went into it.
$leftover = @([regex]::Matches($text, $script:TokenPattern) | ForEach-Object { $_.Value } | Sort-Object -Unique)
if ($leftover.Count -gt 0) {
    throw "REFUSING: the rendered file still holds token(s) $($leftover -join ', '). Nothing was written."
}
$parsed = ConvertFrom-JsonText -Text $text -What 'The rendered file'
$assigned = $null
$populations = $null
$convention = Get-ExactProperty $testbed 'corpusIdConvention'
if ($null -ne $convention) {
    $assignedProperty = Get-ExactProperty $convention.Value 'assigned'
    if ($null -ne $assignedProperty) { $assigned = $assignedProperty.Value }
    $populationsProperty = Get-ExactProperty $convention.Value 'populations'
    if ($null -ne $populationsProperty -and (Test-IsJsonObject $populationsProperty.Value)) {
        $populationsAssigned = Get-ExactProperty $populationsProperty.Value 'assigned'
        if ($null -ne $populationsAssigned) { $populations = $populationsAssigned.Value }
    }
}
$problems = New-Object System.Collections.Generic.List[string]
Add-SettingsProblems -Settings $parsed -VMName $VMName -Assigned $assigned -Populations $populations -Problems $problems -ExchangeVmName $exchangeVmName -ExchangeAccounts $exchangeAccounts -SharedMailboxName $SharedMailboxName
if ($problems.Count -gt 0) {
    $message = "REFUSING to write live-test settings for '$VMName': the rendered file breaks $($problems.Count) rule(s) the live tier or its documentation sets:`n  - " +
        ($problems -join "`n  - ") + "`nCorrect the liveTestSettings.$VMName section of $valuesShown. Nothing was written."
    throw $message
}

# 6. Write - after asking again where to, so nothing that changed in between is written through.
$pathProblem = Get-OutputPathProblem -Path $OutPath
if ($null -ne $pathProblem) { throw $pathProblem }
$overwriteProblem = Get-OverwriteProblem -FullPath $outFull -InsideWorkTree $insideWorkTree -Force ([bool]$Force)
if ($null -ne $overwriteProblem) { throw $overwriteProblem }
Write-RenderedFile -FullPath $outFull -Text $text

$readBack = [System.IO.File]::ReadAllText($outFull)
if ($readBack -cne $text) { throw "The file at $outFull does not read back as what was written. Do not copy it anywhere." }
[void](ConvertFrom-JsonText -Text $readBack -What 'The written file')
$hash = (Get-FileHash -LiteralPath $outFull -Algorithm SHA256).Hash

# 7. Say what it is, what it could not check, and what to do with it.
if ($isExchangeVm) {
    Write-Host ''
    Write-Host "Live-test settings for '$VMName' - the Exchange test VM:"
    Write-Host ("  file        {0}" -f $outFull)
    Write-Host ("  sha256      {0}" -f $hash)
    if (([string]$parsed.machineProfile) -ceq 'ExchangeTestAccount') {
        Write-Host ("  profile     {0}   - writes in the test account alone, mail to it alone" -f $parsed.machineProfile)
        Write-Host ("  hub         {0}   - the test account" -f $parsed.testHubStoreDisplayName)
        Write-Host ("  bystanders  {0}   - real mail, censused item by item, never written" -f (@($parsed.bystanderStoreDisplayNames) -join ', '))
        Write-Host ("  indexed     {0}" -f (@($parsed.indexedStoreDisplayNames) -join ', '))
        Write-Host '  no delegate, no population, no probe term, no corpus, no sink'
    }
    else {
        Write-Host ("  profile     {0}   - READ-ONLY: every in-process write and every write-capable MCP tool is refused" -f $parsed.machineProfile)
        Write-Host ("  hub         {0}   - the one mailbox, censused item by item on this read-only machine" -f $parsed.testHubStoreDisplayName)
        Write-Host ("  indexed     {0}" -f (@($parsed.indexedStoreDisplayNames) -join ', '))
        if ($SharedMailboxName) { Write-Host ("  delegate    {0}   - the test account's mailbox as somebody else's: the second Outlook profile" -f $SharedMailboxName) }
        else { Write-Host '  no delegate, no bystander, no population, no probe term, no corpus, no sink' }
    }
    Write-Host ''
    Write-Host 'NOT CHECKED HERE - only the guest can answer these, and a wrong answer refuses the tier:'
    Write-Host '  * that the profile Outlook runs holds exactly the stores named above, under exactly these names'
    Write-Host '  * that they are cached Exchange (the CachedExchange tests read Store.IsCachedExchange) and indexed'
    Write-Host '  * that each sign-in is still valid - Testbed/host/Invoke-ExchangeSignIn.ps1 when it is not'
    Write-Host ''
    Write-Host 'Next - copy it into the guest (PowerShell Direct):'
    Write-Host ("  {0}" -f (Format-CopyToGuestLine -VMName $VMName -RenderedPath $outFull))
    Write-Host ''
    Write-Host 'Then run the filter Testbed/README.md section 4e gives for this profile in session 1, through'
    Write-Host 'Testbed/guest/Register-InteractiveTask.ps1 -RunLevel Limited.'
    exit 0
}
$hub = $parsed.testHubStoreDisplayName
$bystanderList = @($parsed.bystanderStoreDisplayNames)
$grant = Get-IdentityGrant -Settings $parsed
Write-Host ''
Write-Host "Live-test settings for '$VMName':"
Write-Host ("  file        {0}" -f $outFull)
Write-Host ("  sha256      {0}" -f $hash)
Write-Host ("  profile     {0}" -f $parsed.machineProfile)
Write-Host ("  hub         {0}   - the one store the suite may write to" -f $hub)
Write-Host ("  hub pop.    {0}   - rebuilt before every run by Testbed/guest/Reset-HubPopulation.ps1" -f $parsed.hubPopulationManifestPath)
Write-Host ("  watched     {0} store(s): {1}" -f @($parsed.expectedStoreDisplayNames).Count, (@($parsed.expectedStoreDisplayNames) -join ', '))
$indexedList = @($parsed.indexedStoreDisplayNames)
if ($indexedList.Count -gt 0) {
    Write-Host ("  indexed     {0} store(s), in the order the index tests read them: {1}" -f $indexedList.Count, ($indexedList -join ', '))
}
else { Write-Host '  indexed     none - this guest has no index, and the index tests refuse rather than pass here' }
Write-Host ("  bystanders  {0}   - denied every write, and censused" -f ($bystanderList -join ', '))
if (([string]$parsed.probeTerm).Length -gt 0) { Write-Host ("  probeTerm   {0}" -f $parsed.probeTerm) }
if ($null -ne (Get-ExactProperty $parsed 'subjectOnlyProbe')) {
    Write-Host ("  subj. probe '{0}' in {1}, term {2}, sender {3}" -f $parsed.subjectOnlyProbe.folderPath, $parsed.subjectOnlyProbe.storeDisplayName, $parsed.subjectOnlyProbe.subjectTerm, $parsed.subjectOnlyProbe.senderFragment)
}
if ($grant.Count -gt 0) {
    Write-Host ("  identity    {0}   - drafts and contacts of their own: the identity tests write here" -f ($grant -join ', '))
}
else {
    Write-Host '  identity    none - the identity tests will announce PROVED NOTHING'
}
if ($null -ne (Get-ExactProperty $parsed 'corpus')) {
    Write-Host ("  corpus      {0} in '{1}', manifest {2}, windows {3} day(s)" -f $parsed.corpus.corpusId, $parsed.corpus.storeDisplayName, $parsed.corpus.manifestPath, (@($parsed.corpus.windowDays) -join '/'))
}
else { Write-Host '  corpus      none declared - the freshness check is skipped' }
if ($null -ne (Get-ExactProperty $parsed 'mailSink')) {
    Write-Host ("  mailSink    submit {0}:{1}, retrieve {2}:{3}" -f $parsed.mailSink.submitHost, $parsed.mailSink.submitPort, $parsed.mailSink.retrieveHost, $parsed.mailSink.retrievePort)
}
else { Write-Host '  mailSink    none declared - the loader reads that as real transport; do not send until the guest''s sink reports SINK-READY and is declared' }
Write-Host ''
Write-Host 'NOT CHECKED HERE - only the guest can answer these, and a wrong answer refuses the tier:'
Write-Host '  * that the TIER profile mounts every store named above, under exactly these names'
Write-Host '    (a declared store the running profile does not mount is censused, not found, and refused)'
Write-Host '  * that the hub is an account''s delivery store, and that account''s SmtpAddress is the hub''s name'
Write-Host '  * that the hub and bystander POPULATIONS are built and censused -'
Write-Host '    every hub test, and the probe values above, read them'
Write-Host ("  * that {0} exists on the guest and the hub was rebuilt for THIS run -" -f $parsed.hubPopulationManifestPath)
Write-Host '    Testbed/guest/Reset-HubPopulation.ps1 -Execute, first in every run; the frontier test fails on a stale hub'
if ($null -ne (Get-ExactProperty $parsed 'corpus')) {
    Write-Host ("  * that {0} exists on the guest, and the corpus is still fresh - the tier checks both at start" -f $parsed.corpus.manifestPath)
}
Write-Host ''
Write-Host 'Next - copy it into the guest (PowerShell Direct; the guest needs no network):'
Write-Host ("  {0}" -f (Format-CopyToGuestLine -VMName $VMName -RenderedPath $outFull))
Write-Host ''
Write-Host 'Then run the tier in session 1, through Testbed/guest/Register-InteractiveTask.ps1 - never straight'
Write-Host 'over PowerShell Direct, where Outlook cannot finish starting.'
