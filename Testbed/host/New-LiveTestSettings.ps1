#Requires -Version 5.1
<#
    ============================================================================================
    HAS RENDERED ONE REAL GUEST'S FILE - OutlookAI-Unindexed's, on 2026-09-24, 2026-09-27 AND
    2026-10-03 (twice: the second with the throwaway key), each copied into that guest
    (Docs/live-tier-on-the-vm.md sections 4.1 step 8, 4.1a, 4.1d and 4.1e). THE LIVE TIER HAS RUN ON
    IT: four full runs of the unindexed filter there on 2026-10-03, the loader admitting the file
    every time (section 4.1e).
    ============================================================================================

    Corrected 2026-10-03: the lines below were written on 2026-09-24, before any guest's values
    existed, and their "What has NOT run" paragraph is the state of that morning.

    What was executed, on the maintainer's workstation and on no guest:

      * -SelfTest under Windows PowerShell 5.1 and under PowerShell 7: 142 assertions, 0 failures
        on both. It was also run with its live-fixtures rule deliberately broken, and all 15
        assertions about that rule failed - so they are not decorative.
      * 2026-09-24, after the watched/indexed list split and the probe fields: -SelfTest 168
        assertions, 0 failures under both editions, and a synthetic INDEXED-guest render from a
        filled copy of testbed.json in .work/ under both, identical apart from the render time -
        which is also the first run of the git provenance calls under 5.1 with their stderr
        guarded (see Get-GitProvenance).
      * A full render from a SYNTHETIC values file in .work/, under both editions: written, read
        back and parsed again. The two files were byte-identical apart from the render time.
      * The refusal this script exists for. -OutPath was pointed at the main checkout's REAL
        McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json four ways: the
        plain path under both editions (once with -Force), as ..\..\..\ from a worktree, and in
        forward slashes, upper case and a trailing dot. All four were refused by the live-fixtures
        rule before anything was read. The file's LastWriteTime, length and SHA-256, and its
        directory's LastWriteTime and entry count, were identical before and after. This script
        never read its contents and nothing printed them.
      * A render for each of the two guests from Testbed/testbed.json's own sections: both
        refused, each naming all eight of its placeholders, and nothing written.

    What has NOT run: no guest's file has been rendered, because nobody has yet read a guest's
    store names off it - so none has been copied into a guest, and the live tier has never loaded
    one. T1/LiveTestSettingsTemplateTests proves the TEMPLATE renders into something the loader
    accepts; nothing yet proves a GUEST's values do.

    Replace this banner with what it actually did once it has rendered a real guest's file and the
    tier has started on it.

.SYNOPSIS
    Renders one test guest's gitignored live-test-settings.json from the committed template and
    that guest's section of Testbed/testbed.json, checks it the way the live tier will, and
    writes it into gitignored scratch. HOST ONLY. It never writes into a live-fixtures directory.

.DESCRIPTION
    WHY THIS EXISTS. The live tier reads a machine-local settings file naming the machine's
    stores: the hub it may write to, the bystanders nothing may touch, the delegate stores, the
    machine profile, the corpus, the mail sink. Without it the tier has no write allowlist and
    refuses to start - correctly. It names real stores, so it is gitignored and no script could
    supply it; on every guest it had to be written by hand, and a hand-written file is exactly
    where the rules below get broken. So this takes the shape New-AnswerFile.ps1 already has:

      Testbed/live-test-settings.template.json   committed, TOKENS ONLY
      Testbed/testbed.json, liveTestSettings      committed per-guest values, keyed by VM name -
                                                  safe to commit only because a test guest's
                                                  stores are synthetic, named after nothing real
      this script                                 puts the two together for ONE guest, refuses
                                                  anything the tier would refuse, and writes it
                                                  to .work/

    THE HAZARD THIS SCRIPT IS BUILT AROUND. On the host,
    McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json is the maintainer's
    REAL settings file, for his production profile. This script never writes, overwrites, moves,
    reads or prints it, and it REFUSES ANY OUTPUT PATH THAT RESOLVES INTO A DIRECTORY CALLED
    live-fixtures - wider than McpServer/**/live-fixtures/ on purpose. That check runs first,
    before a single file is read, and it runs twice:

      * on the path as spelled, made absolute WITHOUT touching the disk - so '..', relative
        paths, forward slashes, case, trailing dots and spaces, and a '\\?\' or admin-share
        spelling are all refused on their text alone;
      * then on the path WINDOWS reports for the deepest directory that exists
        (GetFinalPathNameByHandle, on a handle opened for no access at all), which is what
        defeats a junction, a symbolic link, a SUBST or mapped drive and an 8.3 short name.
        -SelfTest exercises the junction and short-name cases on a synthetic directory; the
        SUBST and mapped-drive cases rest on that call's documented behaviour and have not been
        exercised here.

    The contents of an existing output file are never read; only what it IS gets asked - a
    directory, a link, a file with more than one name. Inside ANY git working tree it may only
    land under that tree's .work\ - which also keeps it out of the main checkout's tracked files
    when run from a worktree - and an existing file is replaced by writing a new file beside it
    and renaming it over the old NAME, so a hard link or symbolic link at the destination is
    unlinked rather than written through. It refuses those anyway, because one there is almost
    certainly a mistake worth looking at.

    The rendered file reaches the GUEST's live-fixtures directory through
    Testbed/host/Copy-ToGuest.ps1, and this prints the exact command line for it.

    WHAT IT REFUSES, before anything is written and with every reason at once:

      * a guest whose testbed.json values are not ready - any value still beginning '<FILL', any
        field the template needs that the section lacks, any field the section has that the
        template does not (a typo there would be silently ignored by the loader), and any block
        that is neither complete nor null. Each is named.
      * a rendered file with a token left in it, or that does not parse as JSON.
      * everything the live tier itself refuses before it touches a mailbox, checked here so it
        fails in seconds on the host instead of at the top of a guest run: no hub, no store to
        watch, a machineProfile other than Portable (a test guest is Portable by decision - see
        testbed.json's _decided), a partial subjectOnlyProbe, corpus or mailSink block, a delegate
        store inside the identity-draft grant, the hub declared a bystander, a configuration that
        leaves the count tripwire no store it could fail on, and an INDEXED list that names a store
        the census does not watch, a delegate mailbox, or leaves out the hub.
      * and the rules a TEST GUEST's file keeps that the tier does not enforce, because a rendered
        file should not lean on the tier's leniency: every bystander ALSO named in
        expectedStoreDisplayNames - the tier censuses a bystander missing from that list anyway,
        and does not refuse it (Docs/live-tier-on-the-vm.md section 2.10, corrected 2026-09-24 on
        Q77), but outlook_health's reachability check and list_accounts read only that list; the
        corpus store declared a bystander; the hub shaped as an SMTP address, because tests hand
        it to NewDraft as one; every store named as an address ending in .invalid; the indexed
        list ordered hub first and corpus last, with every entry but the corpus named as an
        address; an indexed guest carrying a probe term and a subject-only probe in the hub, and an
        unindexed guest carrying neither and no indexed store; one spelling per store across every
        list; a sink on loopback only; the manifest named corpus-<corpusId>.jsonl; and corpusId,
        seed, anchor and item count agreeing with testbed.json's corpusIdConvention - including the
        indexed guest's minimum corpus size. And, since the per-run hub rebuild (2026-09-24), the
        hub population's manifest named on every guest - hubPopulationManifestPath, an absolute
        path ending corpus-<id>.jsonl for the id corpusIdConvention.populations gives that guest's
        hub, and never the corpus's own manifest: Testbed/guest/Reset-HubPopulation.ps1 rebuilds
        the hub from it, and the frontier test refuses a hub nobody rebuilt by it.

    WHAT IT CANNOT CHECK, and it prints this on every render: whether the guest's TIER profile
    actually mounts every declared store under exactly those names. A declared store the running
    profile does not mount is censused, is not found, and refuses the tier. Only the guest can
    answer that, over COM - which is where the placeholder values have to come from.

    Windows PowerShell 5.1 compatible: no ternary, no '??', no three-argument Join-Path. It also
    runs under PowerShell 7, where ConvertFrom-Json would otherwise turn an ISO-8601 anchor into
    a DateTime; that is prevented, and refused where it cannot be undone exactly.

.PARAMETER VMName
    MANDATORY. The guest to render for - a key of the liveTestSettings section of
    Testbed/testbed.json. No default, for the reason Testbed/README.md section 4a gives: several
    guests coexist, and a default that silently picks one is the mistake this testbed keeps
    making. Here it would be a settings file describing one machine's stores copied onto another.

.PARAMETER OutPath
    Where the rendered file goes. Default: .work\live-test-settings\<VMName>\live-test-settings.json
    under the repository root, which is gitignored. Refused anywhere under a directory called
    live-fixtures, and anywhere inside a git working tree except that tree's .work\.

.PARAMETER Force
    Replace an existing file OUTSIDE every git working tree. Inside one - which means under its
    .work\ - a previous render is replaced without it.

.PARAMETER CredentialRoot
    The Exchange VM only: the checkout whose gitignored live-fixtures hold its credential files, from
    which the addresses its placeholders stand for are read (Q189 (b)). Default: the main checkout of
    -RepoRoot's repository, which is where they live - a worktree has none.

.PARAMETER SharedMailboxName
    The Exchange VM only: render the settings of its SECOND Outlook profile, which holds the real mailbox's
    account alone, so that the test account's mailbox opens there as somebody else's (Q109, Q160, Q203 (d);
    Docs/live-tier-on-the-vm.md section 4.21). Named here as Outlook shows that mailbox: its display name,
    which no committed file holds. The profile is ExchangeGuest - every write refused - the real mailbox is
    the one account, and the named mailbox its one delegate, with the folder in a folder a first run left
    there as delegateNestedFolderProbe. Everything else is what this renders without it.

.PARAMETER TestAccountAlone
    The Exchange VM only: render the settings of the second Outlook profile that holds the test account alone
    (Docs/live-tier-on-the-vm.md section 4.24): ExchangeGuest - every write refused - the test account the one mailbox, and
    the real one not in it, so not named. Not with -SharedMailboxName, which is the other second profile.

.PARAMETER SelfTest
    Run the decision tests and exit. Reads the committed template and testbed.json, and writes
    only a scratch directory under .work\ that it removes again: no guest, no COM, no registry,
    and never a live-fixtures directory other than a synthetic one inside that scratch.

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

# Get-FileHash, on the rendered file, is 5.1's Utility module's; Windows PowerShell 5.1 started from
# PowerShell 7 loads 7's copy of that module instead, which lacks it.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')

# Defaulted HERE rather than in param(): Windows PowerShell 5.1 leaves $PSScriptRoot EMPTY inside
# the param() defaults of an advanced script run with -File (measured 2026-09-24; PowerShell 7 fills
# it), so the usual one-liner there throws before the script starts.
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }

# Every placeholder in testbed.json begins with this. Matched ordinally at the START of a string,
# never with -like: '<' is harmless there, but Testbed/README.md section 4b says why this
# directory does not assert with wildcards at all.
$script:PlaceholderMarker = '<FILL'

# A double-brace token. Its name is the JSON path of its own value.
$script:TokenPattern = '\{\{[A-Za-z0-9_.]+\}\}'

# The directory this script never writes into, anywhere, however it is spelled.
$script:ForbiddenDirectory = 'live-fixtures'

# Where the suite is BUILT on a guest - Testbed/host/Publish-LiveTierPayload.ps1 expands Source.zip
# here, and Tools/Checks/check-testbed-references.ps1 check 8 pins the two values together.
$script:GuestSourceRoot = 'C:\OutlookAI-Q5\src'
$script:GuestSettingsRelative = 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'

# What the rules below know about. The template must name exactly these; -SelfTest asserts it and
# a render refuses a template that has drifted, because a field nobody wrote a rule for is a field
# nobody checked.
$script:TopLevelFields = @('machineProfile', 'testHubStoreDisplayName', 'hubPopulationManifestPath',
    'expectedStoreDisplayNames', 'indexedStoreDisplayNames', 'expectedDelegateStoreDisplayNames',
    'bystanderStoreDisplayNames', 'probeTerm', 'subjectOnlyProbe', 'corpus', 'mailSink')
$script:BlockFields = @{
    subjectOnlyProbe = @('storeDisplayName', 'folderPath', 'subjectTerm', 'senderFragment')
    corpus           = @('storeDisplayName', 'manifestPath', 'corpusId', 'seed', 'anchorUtc', 'itemCount', 'windowDays')
    mailSink         = @('submitHost', 'submitPort', 'retrieveHost', 'retrievePort', 'connectTimeoutMs')
}

# The folder in a folder that T2/LiveSharedMailboxTests leaves in the test account for the second profile's run, and
# the folder that holds it (T1/LiveSharedMailboxSessionTests holds the two names to that class's).
$script:SharedNestedFolder = 'OutlookAI-McpTest-Folder-SharedNested'
$script:SharedParentFolder = 'OutlookAI-McpTest-Folder-Shared'

# A store name shaped like an SMTP address. Matched with -cmatch against a literal pattern, never -like.
$script:AddressPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

# MailSinkSettings says "Loopback, always", and Docs/live-tier-on-the-vm.md section 2.7 says why: a
# listener that needs anything else is a listener bound to 0.0.0.0, which on a test VM is an open relay.
$script:LoopbackHosts = @('127.0.0.1', 'localhost', '::1')

$script:Invariant = [System.Globalization.CultureInfo]::InvariantCulture

# =============================================================================================
# WINDOWS' OWN ANSWER TO "WHERE IS THIS, REALLY". kernel32 only, compiled by Add-Type - which on
# Windows PowerShell 5.1 is the .NET Framework's own csc.exe, so nothing is installed for it (the
# repository's Dependencies rule). C# 5, because that is what that compiler speaks. The open, the
# final path and the file information are Core's own (Q171 (c)): Interop\Win32File.cs of this
# script's own checkout, compiled in the same Add-Type as the probe below, which keeps only what
# Core has no use for.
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
# PURE DECISIONS. Everything this script decides is decided here, from arguments, so -SelfTest
# decides it too. The only ones that touch the disk are the path checks, and those only ask
# Windows about directories; they never open the output file.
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
    A property by its EXACT name. PowerShell's own property lookup ignores case, and a field
    spelled differently from the template's is a typo this script exists to catch rather than
    quietly accept.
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
    Undoes PowerShell 7's date coercion. ConvertFrom-Json there turns "2026-08-19T00:00:00Z" into
    a DateTime, and a DateTime written back out loses its 'Z' - the exact trap
    Testbed/host/TestbedLeasePath.ps1 records. -DateKind String prevents it on 7.5 and later;
    this repairs the rest, and refuses the one case it cannot repair exactly.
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
    A small JSON writer, rather than ConvertTo-Json, for three reasons that each bit somebody: its
    default depth of 2 silently flattens a nested list into the text "System.Object[]"; its layout
    and escaping differ between Windows PowerShell and PowerShell 7, so one input rendered two ways;
    and a one-element list piped through it can come out as a bare string, which the loader then
    refuses as the wrong type. This writes the few shapes a settings file has, identically on both.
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
    Whether the template names exactly the fields the rules below were written for. A difference
    means somebody changed the template (and so the example, which check 8 holds it to) without
    teaching this script - and a field nobody wrote a rule for is a field nobody checked.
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
    Matches a guest's section against the template's fields. Returns ByPath (path -> value),
    Omitted (blocks declared null) and Problems - every problem, not the first, because a guest
    being filled in has several gaps at once and finding them one render at a time is slow.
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
    $document['_what'] = "The live tier's machine-local settings for this guest: the one store it may write to, the stores it must never touch, and what the count tripwire watches. Gitignored where it lands, like every live-test-settings.json. Every field is described in Docs/live-tier-on-the-vm.md section 2.10."
    if ($Resolved.Omitted -contains 'subjectOnlyProbe') {
        $document['_subjectOnlyProbe'] = 'Absent: testbed.json declares no subject-only probe population for this guest - it has no search index, and every test reading one measures the index.'
    }
    if ($Resolved.Omitted -contains 'corpus') {
        $document['_corpus'] = 'Absent: testbed.json declares no corpus for this guest, so the tier skips the corpus freshness check.'
    }
    $testAccount = $ExchangeGuest -and ([string]$Resolved.ByPath['machineProfile']) -ceq 'ExchangeTestAccount'
    if ($testAccount) {
        $document['_exchangeTestAccount'] = 'The Exchange test VM since 2026-10-08: two real Exchange mailboxes in one profile - the maintainer''s dedicated TEST ACCOUNT, the hub, where the suite may write (machineProfile ExchangeTestAccount, the Phase 2 write-safety design of Docs/live-tier-on-the-vm.md section 4.4), and the real mailbox, a read-only bystander the count tripwire watches. Mail goes to the hub alone (the recipient allowlist), every item carries the tag and the run marker the host records, and the sweep takes back only items of a recorded run. No sink, no corpus and no generated population, by decision.'
    }
    elseif ($ExchangeGuest) {
        $document['_exchangeGuest'] = 'The Exchange test VM (Q108 to Q111): one real Exchange mailbox, which is also the hub, and read-only - machineProfile ExchangeGuest refuses every write until the maintainer approves the Phase 2 write-safety design (Testbed/README.md section 4e). No sink, no corpus and no generated population, by decision.'
    }
    if ($Resolved.Omitted -contains 'mailSink' -and $testAccount) {
        $document['_mailSink'] = 'Absent: the Exchange VM has no mail sink, by decision (Q108). Its transport is Exchange itself; a test sends only to the test account (RecipientAllowlist, Q110).'
    }
    elseif ($Resolved.Omitted -contains 'mailSink' -and $ExchangeGuest) {
        $document['_mailSink'] = 'Absent: the Exchange VM has no mail sink, by decision (Q108). Its transport is Exchange itself, and on this read-only machine no test sends.'
    }
    elseif ($Resolved.Omitted -contains 'mailSink') {
        $document['_mailSink'] = "Absent: testbed.json declares no sink for this guest yet. The guests get one (Q71, Docs/live-tier-on-the-vm.md section 1.4), declared once Testbed/guest/Install-MailSink.ps1 -Verify has reported SINK-READY on the guest. The loader reads absent as 'this machine has real transport' - the ambiguity section 2.10 names. With no sink declared, a send would queue in the Outbox: do not send."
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
    Every rule a rendered settings file must satisfy, applied to the PARSED ARTEFACT rather than to
    the values that went into it - what is checked is what will be read. $Assigned is testbed.json's
    corpusIdConvention.assigned, and $Populations its corpusIdConvention.populations.assigned.
#>
<#
    The rules for the Exchange test VM (testbed.json's exchangeVm block; decided by the maintainer
    2026-10-03, Q108 to Q111): ONE real Exchange mailbox, cached and indexed, which is also the hub; no
    PST, no generated population, no mail sink; read-only until the maintainer approves its Phase 2
    write-safety design. Every rule below is that sentence, field by field - and the address is NOT held
    to the .invalid domain a synthetic guest's stores are, because this one is real.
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
        $Problems.Add("machineProfile: '$VMName' is the Exchange test VM (testbed.json's exchangeVm), and its profile is the string 'ExchangeGuest' - read-only until the maintainer approves its Phase 2 write-safety design (Testbed/README.md section 4e). 'Portable' would let the suite write in a real mailbox.")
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
            $Problems.Add("expectedStoreDisplayNames: must name the hub '$hub' and nothing else - the Exchange VM holds that one mailbox and no other store (Q108).")
        }
        if ($indexed.Count -ne 1 -or -not (Test-NameIn -Name $hub -List $indexed)) {
            $Problems.Add("indexedStoreDisplayNames: must name the hub '$hub' and nothing else - the Exchange VM indexes its one mailbox, and the cached-Exchange index tests read it there.")
        }
    }
    if ($SharedMailboxName) { Add-SharedMailboxProblems -Settings $Settings -Hub $hub -Delegates $delegates -Problems $Problems -ExchangeAccounts $ExchangeAccounts -SharedMailboxName $SharedMailboxName }
    elseif ($delegates.Count -gt 0) {
        $Problems.Add('expectedDelegateStoreDisplayNames: must be empty in the profile that holds the test account - its mailbox is somebody else''s only in the second profile, which -SharedMailboxName renders (Q109).')
    }
    if ($bystanders.Count -gt 0) {
        $Problems.Add('bystanderStoreDisplayNames: must be empty - the Exchange VM has no other store, and on a read-only machine the count tripwire censuses the hub itself (LiveStoreCountTripwire.ExemptHub).')
    }

    $population = Get-FieldValue $Settings 'hubPopulationManifestPath'
    if (-not $population.Present) {
        $Problems.Add('hubPopulationManifestPath: missing. On the Exchange VM it is null: no population is generated into a real mailbox before the maintainer approves Phase 2.')
    }
    elseif ($null -ne $population.Value) {
        $Problems.Add('hubPopulationManifestPath: must be null on the Exchange VM - no population is generated into a real mailbox before the maintainer approves Phase 2.')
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
                'mailSink' { $Problems.Add('mailSink: must be absent on the Exchange VM - it has no sink by decision (Q108). A send there goes out through Exchange, which is what Phase 2''s recipient allowlist is for.') }
                'corpus' { $Problems.Add('corpus: must be absent on the Exchange VM - no corpus is generated into a real mailbox.') }
                default { $Problems.Add('subjectOnlyProbe: must be absent on the Exchange VM - its population would have to be generated into a real mailbox, or read out of one.') }
            }
        }
    }
}

<#
    What the second Outlook profile adds to the rules above (-SharedMailboxName, 2026-12-28): its one account is the
    bystander on record - never the test account, whose mailbox is the one delegate here - and the folder in a folder
    a first run left in that mailbox is named, for the one delegate test that reads it.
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

<#
    The section's values as a second profile has them: the account with that role alone, read-only, and the named mailboxes
    its delegates. A new object; the section is left as it is.
#>
function New-OneAccountValues {
    param($Guest, [object[]] $ExchangeAccounts, [string] $Role, [string[]] $Delegates = @())
    $own = @($ExchangeAccounts | Where-Object { $null -ne $_ -and ([string]$_.role) -ceq $Role } | ForEach-Object { [string]$_.address })
    if ($own.Count -ne 1) { throw "REFUSING: testbed.json's exchangeVm.accounts records $($own.Count) accounts with the role $Role, and the second profile holds exactly one." }
    $values = [ordered]@{}
    foreach ($property in $Guest.PSObject.Properties) { $values[$property.Name] = $property.Value }
    $values['machineProfile'] = 'ExchangeGuest'
    $values['testHubStoreDisplayName'] = $own[0]
    $values['expectedStoreDisplayNames'] = @($own[0])
    $values['indexedStoreDisplayNames'] = @($own[0])
    $values['expectedDelegateStoreDisplayNames'] = @($Delegates)
    $values['bystanderStoreDisplayNames'] = @()
    return [pscustomobject]$values
}

# The note of the second profile that holds the test account alone.
function Set-TestAccountAloneNote {
    param([System.Collections.IDictionary] $Document)
    $Document.Remove('_exchangeGuest')
    $Document['_testAccountAlone'] = 'A SECOND Outlook profile of the Exchange test VM (New-LiveTestSettings.ps1 -TestAccountAlone; Docs/live-tier-on-the-vm.md section 4.24): the test account alone. The real mailbox is not in it. machineProfile ExchangeGuest refuses every write.'
}

# What the second profile's file carries that the template has no field for: its note, and the nested folder.
function Add-SharedMailboxFields {
    param([System.Collections.IDictionary] $Document, [string] $SharedMailboxName)
    $Document.Remove('_exchangeGuest')
    $Document['_sharedMailbox'] = 'The SECOND Outlook profile of the Exchange test VM (New-LiveTestSettings.ps1 -SharedMailboxName; Docs/live-tier-on-the-vm.md section 4.21): the real mailbox''s account alone, and the test account''s mailbox opened as somebody else''s, through the Full Access the real mailbox has to it. machineProfile ExchangeGuest refuses every write, in both.'
    $Document['delegateNestedFolderProbe'] = [ordered]@{ storeDisplayName = $SharedMailboxName; folderName = $script:SharedNestedFolder; comParentPath = $script:SharedParentFolder }
}

<#
    The Exchange VM's settings since 2026-10-08, when the maintainer's dedicated test account joined its
    profile ("the account you can use extensively for tests"): machineProfile ExchangeTestAccount, the TEST
    ACCOUNT the writable hub and every other mailbox a read-only bystander. The accounts and their roles are
    testbed.json's exchangeVm.accounts - read off the guest's Outlook over COM - so the file is held to that
    record, field by field: the hub is the account whose role is 'hub', the bystanders are exactly the
    accounts whose role is 'bystander', both are watched and indexed, and nothing else is named. Still no
    delegate (Q109), no generated population, no probe term, no corpus and no sink.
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
        $Problems.Add('expectedDelegateStoreDisplayNames: must be empty in the profile that holds the test account - its mailbox is somebody else''s only in the second profile, which -SharedMailboxName renders (Q109).')
    }

    $machineAccounts = Get-FieldValue $Settings 'hubPopulationManifestPath'
    if (-not $machineAccounts.Present) {
        $Problems.Add('hubPopulationManifestPath: missing. On the Exchange VM it is null: every population a test needs is built by the run and removed again.')
    }
    elseif ($null -ne $machineAccounts.Value) {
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

    # The Exchange VM (testbed.json's exchangeVm; Q108 to Q111) is a different kind of machine with a
    # rule set of its own. Branched on the record AND on the declaration, so neither can carry the
    # other's profile: the Exchange VM may not render as Portable - which would let the suite write in
    # a real mailbox - and no other guest may render as ExchangeGuest.
    $declared = Get-FieldValue $Settings 'machineProfile'
    $declaresExchange = $declared.Present -and $declared.Value -is [string] -and ($declared.Value -ceq 'ExchangeGuest' -or $declared.Value -ceq 'ExchangeTestAccount')
    $isExchangeVm = (-not [string]::IsNullOrEmpty($ExchangeVmName)) -and $VMName -ceq $ExchangeVmName
    if ($isExchangeVm -or $declaresExchange) {
        Add-ExchangeGuestProblems -Settings $Settings -VMName $VMName -IsExchangeVm $isExchangeVm -Problems $Problems -ExchangeAccounts $ExchangeAccounts -SharedMailboxName $SharedMailboxName
        return
    }

    # machineProfile - Portable, spelled as the documented example spells it.
    $machineProfile = Get-FieldValue $Settings 'machineProfile'
    if (-not $machineProfile.Present) {
        $Problems.Add("machineProfile: missing. Absent means Production to the loader, which this template cannot satisfy.")
    }
    elseif ($machineProfile.Value -is [string] -and $machineProfile.Value -ceq 'Portable') { }
    elseif ($machineProfile.Value -is [string] -and $machineProfile.Value -ceq 'Production') {
        $Problems.Add("machineProfile: 'Production' is the maintainer's own machine, which is read-only for live tests (Q74) and whose missing populations REFUSE a run. A test guest is Portable - recorded as a decision in testbed.json's _decided - so a population it lacks is announced as PROVED NOTHING instead, and its probe values come from the generator rather than from real mail.")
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
            $Problems.Add("testHubStoreDisplayName: '$($hubValue.Value)' is not shaped like an SMTP address. It doubles as one - tests call NewDraft(Hub, Hub, ...) and FindAccountBySmtp(Hub) - so the hub store must be named exactly as its account's address (Docs/live-tier-on-the-vm.md section 2.6).")
        }
        else { $hub = $hubValue.Value }
    }

    # hubPopulationManifestPath - the manifest of the population generated into the hub. On a test
    # guest the hub is rebuilt before every run from it (Testbed/guest/Reset-HubPopulation.ps1), and
    # the frontier test reads it to refuse a hub nobody rebuilt - so it is required, and named by the
    # id corpusIdConvention.populations assigns this guest's hub, as every manifest is named by its id.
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
        $Problems.Add("hubPopulationManifestPath: missing. On a test guest it names the hub population's manifest: Testbed/guest/Reset-HubPopulation.ps1 rebuilds the hub from it before every run, and LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier reads it to refuse a hub nobody rebuilt (Docs/live-tier-on-the-vm.md section 3b). Left out, that test cannot tell a stale hub from a fresh one.")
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

    # The guest's own record in corpusIdConvention.assigned - which corpus id it may use, and whether
    # it is the INDEXED guest. Looked up once: the indexed-list rules and the corpus rules both read it.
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

    # The corpus store's name, peeked at here: the indexed list's ORDER is stated against it.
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
            $Problems.Add("bystanderStoreDisplayNames: '$store' is not ALSO in expectedStoreDisplayNames. The tier would still census it - it adds declared bystanders back in, deliberately - but on a test guest every mounted store goes in the watched list, because outlook_health's reachability check and list_accounts exactness read that list and nothing else (Docs/live-tier-on-the-vm.md section 2.10). Name it in both.")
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
    # (watched, never a delegate, the hub included), then the ORDER and NAMING a test guest keeps.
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

    # subjectOnlyProbe - the SF-6 population, which the hub population holds.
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
                    $Problems.Add("subjectOnlyProbe.storeDisplayName: '$storeName' is not in indexedStoreDisplayNames, and every SF-6 test reads it through the index.")
                }
            }
            $folderPath = (Get-FieldValue $block 'folderPath').Value
            if (-not ($folderPath -is [string]) -or $folderPath.Length -eq 0 -or $folderPath.StartsWith('/') -or $folderPath.EndsWith('/') -or $folderPath.Contains('\')) {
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
        $Problems.Add('subjectOnlyProbe: absent on the INDEXED guest. Five SF-6 tests read it, and the hub population holds exactly that population - corpus-plan --population hub prints the four values.')
    }
    if ($guestIndexed -eq $false -and $subjectProbe.Present) {
        $Problems.Add('subjectOnlyProbe: present on a guest with no index. Every test that reads it measures the index; leave it out (null in testbed.json).')
    }

    # Every store named as an address is a synthetic one, under RFC 2606's .invalid - a guest's
    # stores are named after nothing real, and an address that resolved would be one somebody owns.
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
                    $Problems.Add("corpus.storeDisplayName: '$storeName' is not declared in bystanderStoreDisplayNames. No test writes to a corpus; undeclared, it sits inside the identity-draft grant and the identity tests would draft into the measurement corpus (Testbed/README.md section 3b).")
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
                    $Problems.Add("corpus.manifestPath: the file must be named corpus-$corpusId.jsonl, not '$leaf'. Copy-FromGuest.ps1 collects corpus-*.jsonl and nothing else, and the manifest is the only thing that can tear the corpus down (Docs/live-tier-on-the-vm.md section 3).")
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
                $Problems.Add('corpus.windowDays: must list the measurement windows this guest asks about, in days. Empty means every window, including the one-day one, which forces a corpus rebuild every day (Docs/live-tier-on-the-vm.md section 2.10).')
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

            # One corpus, one record. The testbed record assigns each guest its id, and holds the
            # build parameters once a build has produced them. The record itself was looked up
            # above, and a guest with none has already been told so.
            if ($null -ne $entry) {
                $minimum = (Get-FieldValue $entry 'minimumItemCount').Value
                if ((Test-IsInteger $minimum) -and (Test-IsInteger $itemCount) -and [decimal]$itemCount -lt [decimal]$minimum) {
                    $Problems.Add("corpus.itemCount: $itemCount, below the $minimum corpusIdConvention requires for '$($entry.corpusId)'. The index tier's latency bounds are tests only against an index of production scale - see that entry's _minimumItemCount - so this guest's corpus is rebuilt at that size, not rendered at this one.")
                }
                if ($idUsable -and $entry.corpusId -cne $corpusId) {
                    $Problems.Add("corpus.corpusId: '$corpusId' is not the id corpusIdConvention assigns to '$VMName', which is '$($entry.corpusId)'. Two guests sharing an id overwrite each other's manifest (Testbed/README.md section 3).")
                }
                if ($null -eq $entry.seed -or $null -eq $entry.anchor -or $null -eq $entry.itemCount) {
                    $Problems.Add("corpus: corpusIdConvention does not record the build parameters of corpus '$($entry.corpusId)' - its seed, anchor and itemCount are null there, which means not recorded (its status says whether it is built). If it is built, record them there first, from the manifest's header line, so the testbed record and this guest's settings describe one corpus. If it is not, set this guest's corpus to null.")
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
                    $Problems.Add("mailSink.${name}: must be loopback ($($script:LoopbackHosts -join ', ')). A sink reachable any other way is an open relay on a test VM (Docs/live-tier-on-the-vm.md section 2.7).")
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
    The stores a settings file lets the suite write to besides the hub - draft and delete only, for
    the identity tests. Reported on every render, because it is the one list a reader most needs and
    the file never states outright.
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
    Where Windows says a path really is. Walks up to the deepest DIRECTORY that exists - the output
    file itself is never opened, even when it exists - asks for that directory's final path, and
    puts the rest back on. Returns $null when no part of the path exists.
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

    # Without Windows' \\?\ prefix already: Win32File.FinalPath takes it off.
    $final = [OutlookAI.Testbed.LiveSettingsPathProbe]::FinalPath($dir)

    $result = $final
    foreach ($segment in $tail) { $result = [System.IO.Path]::Combine($result, $segment) }
    return [System.IO.Path]::Combine($result, $leaf)
}

<#
    The refusal for an output path, or $null. The live-fixtures rule runs first and on the text
    alone, so the one path that matters most is refused before this asks the disk anything.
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
    Writes a NEW file beside the target and renames it over the target's name. A hard link or a
    symbolic link at the destination is therefore unlinked, never written through - though both are
    refused before this runs. The bytes are ASCII: the writer above escapes everything else.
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
    $full = [System.IO.Path]::GetFullPath($Path)
    $prefix = $Root.TrimEnd('\') + '\'
    if ($full.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $full.Substring($prefix.Length).Replace('\', '/')
    }
    return $full
}

function Get-GitProvenance {
    param([string] $Root, [string[]] $Inputs)
    # Provenance only: a render is right or wrong by its checks, not by this line. So git missing or
    # failing is reported as 'unknown' rather than stopping anything.
    $inside = @($Inputs | Where-Object { -not [System.IO.Path]::IsPathRooted($_) })
    $outside = @($Inputs | Where-Object { [System.IO.Path]::IsPathRooted($_) })

    # WINDOWS POWERSHELL 5.1: with the preference at 'Stop', the FIRST line a native program writes
    # to stderr is a terminating NativeCommandError - whether it is sent to $null, merged with 2>&1 or
    # left alone to a file - and git writes warnings there. PowerShell 7 does not do this. So each git
    # call runs under 'Continue', restored in a finally, and success is judged by $LASTEXITCODE alone.
    # With 'Continue' the redirected lines arrive as ErrorRecord objects rather than strings; 2>$null
    # discards them, and only the success stream is read.
    $text = $null
    try {
        $saved = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        try { $head = @(& git -C $Root rev-parse HEAD 2>$null) }
        finally { $ErrorActionPreference = $saved }
        if ($LASTEXITCODE -ne 0 -or $head.Count -eq 0) { $text = 'an unknown repository commit (git did not answer)' }
        else {
            $text = "repository commit $(([string]$head[0]).Trim())"
            if ($inside.Count -gt 0) {
                $saved = $ErrorActionPreference
                $ErrorActionPreference = 'Continue'
                try { $dirty = @(& git -C $Root status --porcelain -- $inside 2>$null) }
                finally { $ErrorActionPreference = $saved }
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

# =============================================================================================
# SELF-TEST. Reads the committed template and testbed.json; writes only a scratch directory under
# .work\ and removes it. No guest, no COM, no registry, no real live-fixtures directory.
# =============================================================================================

<#
    THE EXCHANGE VM'S ADDRESSES ARE NOT IN testbed.json (Q189 (b), decided by the maintainer
    2026-11-17). Its mailboxes are real, so the record names each by a PLACEHOLDER under the reserved
    .invalid domain - '<role>@exchange-vm.invalid', in exchangeVm.accounts and in the VM's
    liveTestSettings section alike - and the address is read at render time from the account's own
    gitignored credential file: the "account" field of exchangeVm.accounts' credentialFile, in the
    main checkout's live-fixtures, through Get-ExchangeCredential.ps1 -AddressOf, which decrypts
    nothing. The guest's Outlook is the cross-check at run time: T2/LiveMailboxIdentity.cs refuses
    the tier unless the hub the rendered file names is an account signed in there (Q189 (d)).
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

# The Exchange VM's address placeholders a render has to resolve: the guest's own settings', and - for the
# Exchange VM alone - its accounts'. Another guest renders none of the accounts, so only a placeholder in its
# own settings refuses it. Until 2026-11-18 the accounts' were counted for every guest, and every render of
# the Outlook guests refused (found by stream K's runs on master c85becc).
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
        if (-not $role -or -not $file) { throw "REFUSING: every account exchangeVm.accounts records needs a role and a credentialFile (Q189 (b)); one has role '$role' and credentialFile '$file'." }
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

# The main checkout of the repository $Root belongs to - git's common directory's parent - which is
# where the gitignored credential files live; a worktree has none.
function Get-MainCheckout {
    param([string] $Root)
    # WINDOWS POWERSHELL 5.1: see Get-GitProvenance - git runs under 'Continue', judged by its exit code.
    $saved = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $common = @(& git -C $Root rev-parse --path-format=absolute --git-common-dir 2>$null) }
    finally { $ErrorActionPreference = $saved }
    if ($LASTEXITCODE -ne 0 -or $common.Count -eq 0) { throw "REFUSING: $Root is not a git checkout, so the main checkout that holds the Exchange VM's credential files is unknown. Pass -CredentialRoot." }
    return (Split-Path -Parent ([System.IO.Path]::GetFullPath(([string]$common[0]).Trim())))
}

function Invoke-SelfTest {
    Start-SelfTest

    # Assertions compare with -ceq and search with String.Contains. Never -like: see Testbed/README.md
    # section 4b for the false greens a bracket in a -like pattern produced in a sibling script.

    function Test-Refused {
        param([string] $What, $Message, [string] $Needle)
        # Case ignored for the needle only: some needles are paths, and Windows reports a path in the
        # case it is stored in, not the case it was typed in.
        $refused = ($null -ne $Message -and ([string]$Message).StartsWith('REFUSING') -and
            ([string]$Message).IndexOf($Needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
        if (-not $refused -and $null -ne $Message) { Write-Host ("       (message was: {0})" -f $Message) }
        Assert-SelfTestTrue $What $refused
    }

    function Test-HasProblem {
        param([string] $What, [string[]] $Problems, [string] $Needle)
        $hit = $false
        foreach ($problem in $Problems) { if ($problem.Contains($Needle)) { $hit = $true } }
        if (-not $hit) { Write-Host ("       (problems were: {0})" -f ($Problems -join ' | ')) }
        Assert-SelfTestEqual $What $true $hit
    }

    $repoFull = [System.IO.Path]::GetFullPath($RepoRoot).TrimEnd('\')
    $vm = 'OutlookAI-Synthetic'

    # The synthetic guest is a committed fixture, which T1 LiveTestSettingsTemplateTests renders the template with
    # too: one copy of its values for both (the code-sharing survey's T16).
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

    # The unindexed guest's shape: nothing indexed, no probe term, no subject-only probe - rendered,
    # with the probe block left OUT, and accepted for a guest the record calls unindexed.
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
    Write-Host '== the Exchange VM (testbed.json exchangeVm; Q108 to Q111) =='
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
    Test-HasProblem 'a delegate is refused until the shared mailbox exists' (Get-ExchangeProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('Shared Mailbox') }) 'Q109'
    Test-HasProblem 'a bystander is refused' (Get-ExchangeProblems { param($s) $s.bystanderStoreDisplayNames = @('other@example.test') }) 'bystanderStoreDisplayNames: must be empty'
    Test-HasProblem 'a generated population is refused' (Get-ExchangeProblems { param($s) $s.hubPopulationManifestPath = 'C:\OutlookAI-Q5\corpus-hub-x.jsonl' }) 'must be null on the Exchange VM'
    Test-HasProblem 'a probe term is refused' (Get-ExchangeProblems { param($s) $s.probeTerm = 'invoice' }) 'must be empty on the Exchange VM'
    Test-HasProblem 'a sink is refused' (Get-ExchangeProblems { param($s) $s.mailSink = [pscustomobject]@{ submitHost = '127.0.0.1'; submitPort = 25; retrieveHost = '127.0.0.1'; retrievePort = 110; connectTimeoutMs = 2000 } }) 'no sink by decision'
    Test-HasProblem 'a corpus is refused' (Get-ExchangeProblems { param($s) $s.corpus = [pscustomobject]@{ storeDisplayName = 'x' } }) 'corpus: must be absent on the Exchange VM'
    Test-HasProblem 'a hub that is not an address is refused' (Get-ExchangeProblems { param($s) $s.testHubStoreDisplayName = 'Mailbox'; $s.expectedStoreDisplayNames = @('Mailbox'); $s.indexedStoreDisplayNames = @('Mailbox') }) 'not shaped like an SMTP address'
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest (ConvertFrom-JsonText -Text $exchangeText -What 'the synthetic Exchange VM') -Where 'the synthetic Exchange VM'
    Assert-SelfTestEqual 'the Exchange VM''s section resolves with no problem' '' ($resolved.Problems -join ' | ')
    $text = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest)) + "`n"
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered Exchange text'
    Assert-SelfTestEqual 'it renders its profile' 'ExchangeGuest' $parsed.machineProfile
    Assert-SelfTestEqual 'its population path is null in the file' $true ($null -eq $parsed.hubPopulationManifestPath)
    Assert-SelfTestEqual 'its blocks are absent from the file' 'False|False|False' ('{0}|{1}|{2}' -f ($null -ne (Get-ExactProperty $parsed 'corpus')), ($null -ne (Get-ExactProperty $parsed 'mailSink')), ($null -ne (Get-ExactProperty $parsed 'subjectOnlyProbe')))
    Assert-SelfTestEqual 'a note says why it has no sink' $true ([string]$parsed._mailSink).Contains('Q108')
    Assert-SelfTestEqual 'and a note says it is read-only' $true ([string]$parsed._exchangeGuest).Contains('read-only')
    $found = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $exchangeVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm
    Assert-SelfTestEqual 'and the rendered file breaks no rule' '' ($found -join ' | ')

    Write-Host ''
    Write-Host '== the Exchange VM with its test account as the hub (2026-10-08) =='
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
    Test-HasProblem 'a delegate is refused until the shared mailbox exists' (Get-TestAccountProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('Shared Mailbox') }) 'Q109'
    Test-HasProblem 'a sink is refused' (Get-TestAccountProblems { param($s) $s.mailSink = [pscustomobject]@{ submitHost = '127.0.0.1'; submitPort = 25; retrieveHost = '127.0.0.1'; retrievePort = 110; connectTimeoutMs = 2000 } }) 'mailSink: must be absent'
    Test-HasProblem 'no hub on record is refused' (Get-TestAccountProblems { param($s) } -Accounts @([pscustomobject]@{ address = 'real@example.test'; role = 'bystander' })) "exactly one account whose role is 'hub'"
    Test-HasProblem 'the profile on another VM is refused' (Get-TestAccountProblems { param($s) } -ForVm $vm) "and '$vm' is not it"
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest (ConvertFrom-JsonText -Text $testAccountText -What 'the synthetic test-account VM') -Where 'the synthetic test-account VM'
    $text = (ConvertTo-JsonLiteral -Value (New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest)) + "`n"
    $parsed = ConvertFrom-JsonText -Text $text -What 'the rendered test-account text'
    Assert-SelfTestEqual 'it renders the test-account profile' 'ExchangeTestAccount' $parsed.machineProfile
    Assert-SelfTestEqual 'a note says the hub is the test account and the real mailbox a bystander' $true ([string]$parsed._exchangeTestAccount).Contains('read-only bystander')
    Assert-SelfTestEqual 'and no read-only note is left on it' $true ($null -eq (Get-ExactProperty $parsed '_exchangeGuest'))
    $found = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $exchangeVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm -ExchangeAccounts $accounts
    Assert-SelfTestEqual 'and the rendered test-account file breaks no rule' '' ($found -join ' | ')

    Write-Host ''
    Write-Host '== the Exchange VM''s second profile, the test account''s mailbox somebody else''s (2026-12-28) =='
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
    Assert-SelfTestEqual 'a note says what it is, and the first profile''s is not left on it' @('True', 'True') @(([string]$parsed._sharedMailbox).Contains('somebody else'), ($null -eq (Get-ExactProperty $parsed '_exchangeGuest')))
    Assert-SelfTestEqual 'and it breaks no rule' '' ((Get-SharedProblems { param($s) }) -join ' | ')
    Test-HasProblem 'the same file without the name asked for is refused' (Get-SharedProblems { param($s) } -Name '') 'delegateNestedFolderProbe: not a field this script has a rule for'
    Test-HasProblem 'another mailbox than the one asked for is refused' (Get-SharedProblems { param($s) } -Name 'Another Mailbox') 'must name the mailbox given as -SharedMailboxName'
    Test-HasProblem 'an address in its place is refused' (Get-SharedProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('test-account@example.test') } -Name 'test-account@example.test') 'named by its display name'
    Test-HasProblem 'the test account as the profile''s own account is refused' (Get-SharedProblems { param($s) $s.testHubStoreDisplayName = 'test-account@example.test'; $s.expectedStoreDisplayNames = @('test-account@example.test'); $s.indexedStoreDisplayNames = @('test-account@example.test') }) 'is not the account on record as the bystander'
    Test-HasProblem 'a profile that may write is refused' (Get-SharedProblems { param($s) $s.machineProfile = 'ExchangeTestAccount' }) "its profile is the string 'ExchangeGuest'"
    Test-HasProblem 'a missing nested folder is refused' (Get-SharedProblems { param($s) $s.PSObject.Properties.Remove('delegateNestedFolderProbe') }) 'delegateNestedFolderProbe: must name'
    Test-HasProblem 'and so is the second profile on another VM' (Get-SharedProblems { param($s) } -ForVm $vm) "and '$vm' is not it"
    $threw = ''
    try { [void](New-OneAccountValues -Guest $sharedValues -ExchangeAccounts @($accounts[1]) -Role 'bystander' -Delegates $sharedName) } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'no bystander on record is refused' $true $threw.Contains('records 0 accounts with the role bystander')

    Write-Host ''
    Write-Host '== the Exchange VM''s other second profile, the test account alone (2026-12-29) =='
    $aloneValues = New-OneAccountValues -Guest (ConvertFrom-JsonText -Text $testAccountText -What 'the synthetic test-account VM') -ExchangeAccounts $accounts -Role 'hub'
    $resolved = Resolve-GuestValues -Fields $shape.Fields -Guest $aloneValues -Where 'the synthetic profile of the test account alone'
    $document = New-RenderedDocument -Fields $shape.Fields -Resolved $resolved -VMName $exchangeVm -Provenance 'a self-test' -RenderedAtUtc ([datetime]::UtcNow) -ExchangeGuest
    Set-TestAccountAloneNote -Document $document
    $aloneText = (ConvertTo-JsonLiteral -Value $document) + "`n"
    $parsed = ConvertFrom-JsonText -Text $aloneText -What 'the rendered profile of the test account alone'
    Assert-SelfTestEqual 'it is read-only, with the test account its one mailbox' 'ExchangeGuest|test-account@example.test|test-account@example.test|test-account@example.test|0|0' (@($parsed.machineProfile, $parsed.testHubStoreDisplayName, ($parsed.expectedStoreDisplayNames -join '+'), ($parsed.indexedStoreDisplayNames -join '+'), @($parsed.expectedDelegateStoreDisplayNames).Count, @($parsed.bystanderStoreDisplayNames).Count) -join '|')
    Assert-SelfTestEqual 'nothing in it names the real mailbox' $false $aloneText.Contains('real@example.test')
    Assert-SelfTestEqual 'its note says which profile it is of, and the first profile''s is not left on it' @('True', 'True') @(([string]$parsed._testAccountAlone).Contains('-TestAccountAlone'), ($null -eq (Get-ExactProperty $parsed '_exchangeGuest')))
    $found = New-Object System.Collections.Generic.List[string]
    Add-SettingsProblems -Settings $parsed -VMName $exchangeVm -Assigned $assigned -Populations $populations -Problems $found -ExchangeVmName $exchangeVm -ExchangeAccounts $accounts
    Assert-SelfTestEqual 'and it breaks no rule' '' ($found -join ' | ')

    Write-Host ''
    Write-Host '== the Exchange VM''s addresses, read at render time (Q189 (b)) =='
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
    Test-HasProblem 'a hub that is not an address is refused' (Get-RuleProblems { param($s) $s.testHubStoreDisplayName = 'Hub Store'; $s.expectedStoreDisplayNames = @('Hub Store', 'Synthetic Corpus', 'Synthetic Bystander') }) 'not shaped like an SMTP address'
    Test-HasProblem 'a hub with a trailing space is refused' (Get-RuleProblems { param($s) $s.testHubStoreDisplayName = 'hub@render.invalid ' }) 'leading or trailing whitespace'
    Test-HasProblem 'a hub missing from the census list is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('Synthetic Corpus', 'Synthetic Bystander') }) 'does not name the hub'
    Test-HasProblem 'an empty census list is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @() }) 'expectedStoreDisplayNames: is empty'
    Test-HasProblem 'a census list that is not a list is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = 'hub@render.invalid' }) 'must be a list'
    Test-HasProblem 'a store named twice is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus', 'synthetic corpus', 'Synthetic Bystander') }) 'twice'
    Test-HasProblem 'a store name with a slash is refused' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus', 'Synthetic Bystander', 'A/B') }) 'contains a slash'
    Test-HasProblem 'a bystander missing from the census list is refused - the guest convention' (Get-RuleProblems { param($s) $s.expectedStoreDisplayNames = @('hub@render.invalid', 'Synthetic Corpus') }) "'bystander@render.invalid' is not ALSO in expectedStoreDisplayNames"
    Test-HasProblem 'the hub declared a bystander is refused' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @('Synthetic Bystander', 'Synthetic Corpus', 'hub@render.invalid') }) 'names the hub'
    Test-HasProblem 'no bystander at all is refused, in the tier''s own words' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @(); $s.corpus = $null }) 'NO STORE THIS CENSUS WATCHES CAN PRODUCE A FAILURE'
    Test-HasProblem 'a delegate that is also in the census list is refused' (Get-RuleProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('identity@render.invalid') }) 'inside the identity-draft grant'
    Test-HasProblem 'the hub declared a delegate is refused' (Get-RuleProblems { param($s) $s.expectedDelegateStoreDisplayNames = @('hub@render.invalid') }) 'names the hub'
    Test-HasProblem 'a corpus store that is not a bystander is refused' (Get-RuleProblems { param($s) $s.bystanderStoreDisplayNames = @('Synthetic Bystander') }) 'is not declared in bystanderStoreDisplayNames'
    Test-HasProblem 'a corpus store outside the census list is refused' (Get-RuleProblems { param($s) $s.corpus.storeDisplayName = 'Elsewhere'; $s.bystanderStoreDisplayNames = @('Synthetic Bystander', 'Elsewhere') }) "corpus.storeDisplayName: 'Elsewhere' is not in expectedStoreDisplayNames"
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

    # The hub population's manifest - what the per-run rebuild reads, and what the frontier test
    # refuses a stale hub by.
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

# ConvertTo-SelfTestText, by which the self-test compares, is one of the helpers the scripts share,
# dot-sourced from Testbed/guest/ScriptHelpers.ps1 (Q154, S7a).
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# THE RENDER.
# =============================================================================================

# 1. The guest name, before it is used to build any path.
if ($VMName -cnotmatch '^[A-Za-z0-9][A-Za-z0-9-]{0,63}$') {
    throw "REFUSING: '$VMName' is not a VM name this script will use - letters, digits and hyphens only. It becomes part of a path."
}

$repoFull = [System.IO.Path]::GetFullPath($RepoRoot).TrimEnd('\')
if (-not $TemplatePath) { $TemplatePath = Join-Path $repoFull 'Testbed\live-test-settings.template.json' }
if (-not $TestbedJsonPath) { $TestbedJsonPath = Join-Path $repoFull 'Testbed\testbed.json' }
if (-not $OutPath) { $OutPath = Join-Path $repoFull (Join-Path '.work\live-test-settings' (Join-Path $VMName 'live-test-settings.json')) }

# 2. Where it may go - FIRST, before anything is read, so the most dangerous mistake is refused
#    before any other can be reported.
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

# The Exchange VM's real addresses, read now from its credential files (Q189 (b); see
# Get-ExchangeAddressPlaceholders): testbed.json holds only placeholders for them.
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
    Write-Host "The Exchange VM's $($addressMap.Count) addresses: read from their credential files in $CredentialRoot (Q189 (b))."
}

$guestValues = $guestProperty.Value
if ($SharedMailboxName -and $TestAccountAlone) { throw 'REFUSING: -SharedMailboxName and -TestAccountAlone are two Outlook profiles, and one file is of one. Nothing was written.' }
if ($SharedMailboxName -or $TestAccountAlone) {
    if (-not $isExchangeVm) { throw "REFUSING: -SharedMailboxName and -TestAccountAlone render a second Outlook profile of the Exchange VM, and '$VMName' is not the Exchange VM. Nothing was written." }
    $role = 'bystander'
    if ($TestAccountAlone) { $role = 'hub' }
    $guestValues = New-OneAccountValues -Guest $guestValues -ExchangeAccounts $exchangeAccounts -Role $role -Delegates @($SharedMailboxName | Where-Object { $_ })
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
if ($TestAccountAlone) { Set-TestAccountAloneNote -Document $document }
$text = (ConvertTo-JsonLiteral -Value $document) + "`n"

# 5. Check the ARTEFACT - what will be read - rather than the values that went into it.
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
        Write-Host ("  profile     {0}   - writes in the test account alone, mail to it alone (Phase 2 as built, Q137)" -f $parsed.machineProfile)
        Write-Host ("  hub         {0}   - the test account" -f $parsed.testHubStoreDisplayName)
        Write-Host ("  bystanders  {0}   - real mail, censused item by item, never written" -f (@($parsed.bystanderStoreDisplayNames) -join ', '))
        Write-Host ("  indexed     {0}" -f (@($parsed.indexedStoreDisplayNames) -join ', '))
        Write-Host '  no delegate (Q109), no population, no probe term, no corpus, no sink'
    }
    else {
        Write-Host ("  profile     {0}   - READ-ONLY: every in-process write and every write-capable MCP tool is refused" -f $parsed.machineProfile)
        Write-Host ("  hub         {0}   - the one mailbox{1}, censused item by item on this read-only machine" -f $parsed.testHubStoreDisplayName, $(if ($TestAccountAlone) { ', the test account''s' } else { '; real mail' }))
        Write-Host ("  indexed     {0}" -f (@($parsed.indexedStoreDisplayNames) -join ', '))
        if ($SharedMailboxName) { Write-Host ("  delegate    {0}   - the test account's mailbox as somebody else's: the SECOND Outlook profile" -f $SharedMailboxName) }
        else { Write-Host '  no delegate (Q109), no bystander, no population, no probe term, no corpus, no sink' }
    }
    Write-Host ''
    Write-Host 'NOT CHECKED HERE - only the guest can answer these, and a wrong answer refuses the tier:'
    Write-Host '  * that the profile Outlook runs holds exactly this one store, under exactly this name'
    Write-Host '  * that it is cached Exchange (the CachedExchange tests read Store.IsCachedExchange) and indexed'
    Write-Host '  * that its sign-in is still valid - Testbed/host/Invoke-ExchangeSignIn.ps1 when it is not'
    Write-Host ''
    Write-Host 'Next - copy it into the guest (PowerShell Direct):'
    Write-Host ("  {0}" -f (Format-CopyToGuestLine -VMName $VMName -RenderedPath $outFull))
    Write-Host ''
    Write-Host 'Then run the read-only filter of Testbed/README.md section 4e in session 1, through'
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
    Write-Host ("  SF-6 probe  '{0}' in {1}, term {2}, sender {3}" -f $parsed.subjectOnlyProbe.folderPath, $parsed.subjectOnlyProbe.storeDisplayName, $parsed.subjectOnlyProbe.subjectTerm, $parsed.subjectOnlyProbe.senderFragment)
}
if ($grant.Count -gt 0) {
    Write-Host ("  identity    {0}   - draft and delete only: the identity tests write here" -f ($grant -join ', '))
}
else {
    Write-Host '  identity    none - the two identity tests will announce PROVED NOTHING (Docs/live-tier-on-the-vm.md section 2.8b)'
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
Write-Host '  * that the hub and bystander POPULATIONS are built and censused (Docs/live-tier-on-the-vm.md section 3b) -'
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
