#Requires -Version 5.1
<#
    ============================================================================================
    RUN 2026-09-24 ON THE MAINTAINER'S WORKSTATION, THREE TIMES. THE HOST WAS LEFT UNCHANGED.
    ITS PAYLOAD HAS SINCE BEEN INSTALLED ON BOTH GUESTS, AND PRINTED ADDIN-READY THERE.
    ============================================================================================

    On a guest (Docs/live-tier-on-the-vm.md): OutlookAI-Unindexed, 2026-09-24, built from fe65ced -
    Testbed/guest/Install-OutlookAIAddIn.ps1 printed NOT-INSTALLED, then ADDIN-READY twice (section
    4.1 step 4, CP-09-ADDIN-READY); OutlookAI-Indexed from 98e050e the same day (section 4.2 step 4,
    CP-14-ADDIN-READY) and again from af56efc on 2026-09-27 (section 4.2b step 4.4,
    CP-14C-ADDIN-READY), the same verdicts each time.

    What ran, against HEAD fb19ccf, with VS 2026 Community 18.10 (MSBuild 18.10.1, Office
    workload) and Inno Setup 6, while the maintainer's own Outlook was running with its own add-in:

      * RUN 1 REFUSED, TWICE, AND BOTH REFUSALS WERE RIGHT. The target list had been passed as
        `CopyFilesToOutputDirectory%3BVisualStudioForApplicationsBuild`, and MSBuild looked for ONE
        target of that name (MSB4057) - a list takes a real, quoted semicolon; see
        Format-MSBuildProperty. And guard 3 found the throwaway certificate's thumbprint in
        Cert:\CurrentUser\CA: New-SelfSignedCertificate puts a copy of what it makes there as well
        as in My. That copy was removed by hand and Remove-ThrowawayCertificate now sweeps every
        store. Nothing else had been written.
      * RUNS 2 AND 3: guard 1 proven by MSBuild's own evaluation before anything ran; the build
        took 4 seconds with 0 warnings and 0 errors; SignFile signed both manifests with the
        throwaway key; both stand-ins logged and RegisterOfficeAddin never appeared in the
        detailed log; the throwaway certificate was removed from My and CA; and guard 3 compared
        376 host lines - the Outlook add-in registration, every VSTO trust entry, the form-region
        keys, Software\OutlookAI and six certificate stores - IDENTICAL before and after. An
        independent snapshot taken outside the script agreed after all three runs. The installer
        compiled at 41.1 MB; AddIn.zip is 40.6 MB.
      * -SelfTest: 96 assertions, 0 failures, under Windows PowerShell 5.1 and PowerShell 7. Four
        of its rules were broken on purpose in a scratch copy - the registration target left on
        the chain, Override dropped, the %3B list spelling, the forward-slash footprint - and each
        was caught.
      * 2026-09-27, THE LAUNCH MODE Q81 FOUND IN Tools/Switch-AddInBuild.ps1. Windows PowerShell
        5.1 started by Start-Process from PowerShell 7 ran this script for 2 seconds and stopped
        on Get-FileHash, before building anything (OwnEditionModules.ps1 says why). Fixed the
        way that script was, then run end to end from 4dca745 both ways - 5.1 by Start-Process
        from 7 (21 s) and 5.1 started directly from a 7 prompt (18 s): exit 0 both times, guard 3
        UNCHANGED over 358 lines, and a reg export of the add-in registration and of the VSTO
        trust list byte-identical before and after each run. The AddIn.zip the framework's zip
        now writes expands under 5.1's Expand-Archive to the stage's two files, hash for hash.
        -SelfTest 96/0 under PowerShell 7.6.6 and under 5.1 in both launch modes.
      * 2026-09-27, later: the import moved into Testbed/host/OwnEditionModules.ps1, which every host
        script that needs either module now dot-sources.
      * 2026-09-27, later still: an -OutDir holding ',' or ';' is refused before anything runs
        (Get-MSBuildPathProblem says how each breaks MSBuild). Refused in under a second under 5.1
        from 7 and under 7, for both characters, with no directory and no certificate made; then,
        with both changes above, run end to end from 5e1e19e under 5.1 from 7 with the default
        -OutDir: exit 0, guard 3 UNCHANGED over 358 lines, the reg export byte-identical.
        -SelfTest 100/0 under 7 and under 5.1 in both launch modes.

.SYNOPSIS
    Builds the OutlookAI Outlook add-in on the HOST from a NAMED COMMIT, packages it with the
    product's own installer, and stages it for a test guest - WITHOUT registering, trusting or
    loading anything on the host.

.DESCRIPTION
    WHY THIS EXISTS. Two live tests read state that only the add-in writes, the first time it
    runs inside Outlook: T3/Phase7LiveMcpToolShapeTests.Health_OverStdio_OnThisMachine_HasOutlookVersionAndTuning
    (declares Requires=AddInRegistry) and T2/LiveHealthTests.Health_OnThisMachine_ReportsOkWithFullDetail
    (needs it too and does not declare it). Both read HKCU\Software\OutlookAI\Tuning through
    HealthReporting.ReadTuningState. The script-built guests have no add-in, so on a guest both
    fail - not skip. This is the host half of fixing that; the guest half is
    Testbed/guest/Install-OutlookAIAddIn.ps1.

    WHY A BUILD AND NOT A RELEASED INSTALLER. The tests should exercise the code being tested. The
    add-in and the mail server agree about those registry values through ONE file, Core's
    AddIn/AddInServerContract.cs, which both use (Q163 (a)), and the suite on the guest is built
    from a named commit by Testbed/host/Publish-LiveTierPayload.ps1. A released installer would
    pair that suite with whatever add-in shipped last, and a contract change made since would go
    untested - or pass for the wrong reason. So the add-in comes from a commit too, the same way
    the suite does: a `git archive` of it, never the working tree. The manifest this script writes
    records which commit, and the guest script compares it with the suite's.

    WHAT IT PRODUCES, in -OutDir:

      AddIn.zip -> C:\OutlookAI-Q5\addin\   the add-in's own installer (Installer.iss, compiled
                                            here) plus addin-payload.json, the manifest that
                                            pins every hash the guest checks.

    and it IDENTIFIES, never produces, one piece of media:

      vstor_redist.exe -> C:\OutlookAI-Q5\media\   the VSTO runtime redistributable, pinned by the
                                                   same SHA-256 and length every release
                                                   pins. It is staged by a human
                                                   (Testbed/MEDIA.md). The installer compiles it
                                                   in, as every release does, but a SILENT install
                                                   skips it - so the guest script installs it
                                                   itself, from this copy.

    ============================================================================================
    THE HAZARD THIS SCRIPT IS BUILT AROUND: A PLAIN BUILD OF THE ADD-IN REGISTERS IT ON THE HOST.
    ============================================================================================

    Read in the VSTO build targets (MSBuild\Microsoft\VisualStudio\v18.0\OfficeTools\
    Microsoft.VisualStudio.Tools.Office.targets) on 2026-09-24. Every build of a VSTO add-in
    project runs, as part of an ordinary Build:

      RegisterOfficeAddin     -> SetOffice2007AddInRegistration writes
                                 HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI with
                                 Manifest = <this build's output>\OutlookAI.vsto|vstolocal.
                                 THAT IS THE SAME KEY THE INSTALLER WRITES. On the maintainer's
                                 workstation it silently repoints the REAL Outlook at the build
                                 output, from its next start.
      SetInclusionListEntry   -> a VSTO trust entry under HKCU\Software\Microsoft\VSTO\Security\
                                 Inclusion for the build output, signed by the build's key.
      RegisterFormRegions     -> Outlook form-region registrations (none exist in this add-in, so
                                 the real task writes nothing - but it is a writer).

    The measured consequence: the maintainer's workstation carries VSTO trust entries for add-in
    builds under this repository's own agent worktrees, left by builds nobody meant to register.
    None of that is acceptable here: the hard rule is that the add-in is NEVER installed,
    registered or run on the host. So the build runs with THREE independent guards, and the third
    one is the one that counts:

      1. RegisterOfficeAddin IS NOT SCHEDULED. PrepareForRunDependsOn is passed as a GLOBAL
         property, which MSBuild does not let a project file override, set to exactly the chain
         the VSTO targets would have built (CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild)
         minus the registration target.
      2. THE THREE WRITING TASKS ARE REPLACED BY NO-OPS. A generated targets file, imported through
         the documented CustomBeforeMicrosoftCommonTargets hook, declares
         SetOffice2007AddInRegistration, SetInclusionListEntry and RegisterFormRegions as inline
         tasks with Override="true" (MSBuild 17.2+; documented: "the first UsingTask ... is used;
         to override tasks you must define a new UsingTask before the existing one, or specify
         Override="true""). Each logs a TESTBED-NO-HOST-WRITE line naming what it did NOT write,
         and the build log is checked for them afterwards - a stand-in that never ran is a real
         task that did.
      3. THE HOST IS SNAPSHOTTED BEFORE AND AFTER, AND THE SCRIPT FAILS ON ANY TRACE. The keys
         those tasks write, the add-in's own key, and six CurrentUser certificate stores. Any
         value naming this build's directory, the throwaway signing key or its thumbprint is a
         failure, and so is ANY change to the OutlookAI add-in registration - which, if it ever
         happens, is put back to its snapshotted value before the script stops.

    Nothing Microsoft ships is edited, copied or patched: the VSTO targets run unmodified. The
    manifests they produce do not depend on the three tasks (the form-region list they would have
    fed the add-in manifest is empty either way, and the script refuses a source tree that
    declares a form region, because then it would not be).

    SIGNING WITHOUT THE RELEASE KEY. VSTO requires signed manifests. A release is signed with the
    maintainer's own key (THE RELEASE BUILD, below); a testbed build signs with a THROWAWAY
    self-signed certificate made for this one build in Cert:\CurrentUser\My, and deletes it, private
    key included, before the script ends. The guest trusts that build's PUBLIC key, which the
    manifest carries; nobody can sign anything else with it afterwards, because the private half no
    longer exists.

    VERSION. 99.99.99.0 by default - what every developer build of this repository carries
    (Properties/AssemblyInfo.cs, McpServer/Directory.Build.props). It is higher than any release,
    so the add-in's own updater can never decide a release is newer and replace the build under
    test. The commit is the identity; the manifest records it.

    WHAT THE INSTALLER DOES NOT CARRY: the MCP server. The release puts it in {app}\McpServer; the
    live tier never uses that copy - it builds and spawns its own from the suite source - and the
    add-in only needs it to register itself with Claude Code, which a guest does not have. Nor the
    helper that sets up the server's private .NET runtime (Q172): it comes with the server. A test of
    the installed product itself - setup's runtime step, the server it leaves behind - builds with
    -WithServer, and then the installer carries both, as a release's does (-WithServer, below).

    OUTLOOKAI.CORE, AND THE RESTORE (Q167 (a), decided by the maintainer 2026-11-18). The add-in
    references McpServer/OutlookAI.Core for its net48 build (OutlookAI.csproj says how), so the build
    restores first - MSBuild's own /restore, which restores Core's packages in an evaluation of its own
    before the build evaluates anything - and the publish carries OutlookAI.Core.dll and
    System.Reflection.DispatchProxy.dll beside OutlookAI.dll. The add-in's own project has no
    package. The restore writes Core's obj\ inside the build tree and NuGet's own caches under the
    user profile, as any restore does; the guards do not change, and guard 1's evaluation still runs
    no target and restores nothing (Get-MSBuildEvaluationArgumentList). A commit from before the
    reference builds as it did: the restore then finds nothing to do.

    THE RELEASE BUILD (-ReleaseSigningThumbprint). There is no CI any more: on 2026-10-03 the
    maintainer decided that only his own machine builds and tests ("No CI pipelines on github"),
    and Tools/Publish-Release.ps1 builds every release THROUGH THIS SCRIPT, so the three guards
    above stand between a release build and his Outlook as well. The release build differs in
    exactly what the release workflow did differently, and in nothing else:
      * the manifests are signed with THAT certificate - the release key, already in
        Cert:\CurrentUser\My with its private key - and no certificate is created or deleted.
        Guard 3 then counts the key's thumbprint and public key as a trace only on lines the build
        ADDED, because the key is on the host before the build and must still be there after it;
        the build directory still counts wherever it appears;
      * Properties/AssemblyInfo.cs is stamped with -Version, and the flattened OutlookAI.dll must
        carry it - the file the registration loads;
      * so must OutlookAI.Core.dll beside it, when the commit has one: MSBuild's Version property
        carries -Version into Core's build, as the server's publish below carries it into Core's
        other copy, so one release has one version;
      * the MCP server is published into publish\McpServer, framework-dependent, with the same
        version, so the installer carries it, and both of its executables must carry the version;
      * so is the helper that sets up the server's private .NET runtime, OutlookAI.RuntimeSetup,
        into publish\RuntimeSetup - for .NET Framework 4.8, because it runs before any .NET 11 is on
        the machine - and its executable must carry the version too (Q172, 2026-11-18);
      * and RegisterAI, the maintainer's own registrar, which that helper, the add-in and OutlookAI
        Settings run to keep the server registered in the AI apps on the PC
        (Q246, Q250, Q252, 2026-12-15), is copied into publish\RegisterAI from
        the staged media -RegisterAiPath names, held to its pinned SHA-256 and length first;
      * it stops at the UNSIGNED installer: no guest manifest, no AddIn.zip. Signing the installer
        and publishing it are Tools/Publish-Release.ps1's.

    -CompareInstalledTargets RUNS ONE READ-ONLY COMPARISON AND NOTHING ELSE: guard 2's stand-ins
    against the VSTO targets of every Visual Studio on this machine that has the Office workload -
    the comparison the self-test makes, and skips where there is no Visual Studio, as on the build
    VM. A Visual Studio update can change those targets, and a stand-in that no longer covers a
    parameter or a writer reopens Q81's hole without a word. So Tools/Publish-Release.ps1 runs this
    before every release, on the machine that builds it, and refuses to release unless it passes
    (D7 (c), decided by the maintainer 2026-10-03). In this mode a machine with no such Visual
    Studio FAILS rather than skips: a comparison that did not run proves nothing.

    THIS SCRIPT TAKES NO -VMName, AND THAT IS CORRECT - the same rule
    Testbed/host/Publish-GuestPayload.ps1 states. It only builds on the host; naming a guest
    happens in the next command, Testbed/host/Copy-ToGuest.ps1, where -VMName is mandatory.

    WINDOWS POWERSHELL 5.1 AND POWERSHELL 7 BOTH. No ternary, no `??`.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.PARAMETER OutDir
    Where everything lands. Default: .work/testbed-addin-payload under the repository root, which
    is gitignored. Refused anywhere inside a git working tree except under .work/, and refused when
    the full path contains ',' or ';', which MSBuild's command line splits on (see
    Get-MSBuildPathProblem) - before anything is built.

.PARAMETER Ref
    The commit to build. HEAD by default. Uncommitted edits are NOT in the build, on purpose.

.PARAMETER VstoRuntimePath
    The staged VSTO runtime redistributable. Default: .work/media/vstor_redist.exe, the place
    Testbed/MEDIA.md declares. Identified by hash, copied into the build tree for the installer
    compile, never downloaded.

.PARAMETER RegisterAiPath
    The staged RegisterAI.exe (Q246). Default: .work/media/RegisterAI.exe, the place Testbed/MEDIA.md
    declares. Identified by hash and length, copied into publish\RegisterAI for a build that carries
    the server (the release, -WithServer), never downloaded. A build without the server needs none.

.PARAMETER MSBuildPath
    MSBuild.exe to use. Default: found with vswhere, from a Visual Studio that has the Office
    workload - the only kind that carries the VSTO build targets.

.PARAMETER IsccPath
    Inno Setup's ISCC.exe. Default: PATH, then the per-user and per-machine Inno Setup 6 folders.

.PARAMETER Version
    Four-part version stamped on the ClickOnce manifests and the installer. See VERSION above.

.PARAMETER SelfTest
    Run the pure decisions against synthetic inputs and exit. No build, no git, no certificate, no
    registry read. Safe anywhere.

.PARAMETER ReleaseSigningThumbprint
    FOR Tools/Publish-Release.ps1. Build the RELEASE (see THE RELEASE BUILD above): sign with this
    certificate from Cert:\CurrentUser\My, stamp -Version into the add-in and the MCP server, put
    the server in the installer, and stop at the unsigned installer. -Version must then be the
    release's own, never 99.99.99.0.

.PARAMETER WithServer
    A testbed build whose installer carries the MCP server and its runtime helper, as a release's
    does: everything else as without it - the throwaway certificate, 99.99.99.0, the guest manifest
    and AddIn.zip. For a test of the installed product on a guest (Q172, 2026-11-18): setup's runtime
    step, and the server it leaves in {app}\McpServer. A release has them anyway.

.PARAMETER CompareInstalledTargets
    Compare guard 2's stand-ins with the installed VSTO targets and exit: 0 when every Visual Studio
    with the Office workload here passes, 1 when one does not or when there is none. Reads one XML
    file per Visual Studio and writes nothing.

.EXAMPLE
    pwsh -File Testbed/host/Publish-AddInPayload.ps1 -SelfTest
    pwsh -File Testbed/host/Publish-AddInPayload.ps1 -CompareInstalledTargets
    pwsh -File Testbed/host/Publish-AddInPayload.ps1
    pwsh -File Testbed/host/Publish-AddInPayload.ps1 -Ref 1a2b3c4 -VstoRuntimePath D:\media\vstor_redist.exe
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $OutDir,
    [string] $Ref = 'HEAD',
    [string] $VstoRuntimePath,
    [string] $RegisterAiPath,
    [string] $MSBuildPath,
    [string] $IsccPath,
    [string] $Version = '99.99.99.0',
    [int]    $BuildTimeoutMinutes = 20,
    [string] $ReleaseSigningThumbprint,
    [switch] $WithServer,
    [switch] $CompareInstalledTargets,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# The running edition's OWN Security and Utility modules, imported by path - the fix
# Tools/Switch-AddInBuild.ps1 made for Q81, shared by the host scripts through the file below, whose
# header has the measurement. Windows PowerShell 5.1 started by Start-Process from PowerShell 7
# resolves both modules to 7's copies and can use neither: this script stopped on Get-FileHash,
# before it built anything, and the Cert: drive and Get-AuthenticodeSignature were missing too.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')

# Defaulted HERE rather than in param(): Windows PowerShell 5.1 leaves $PSScriptRoot EMPTY inside a
# param() default (the reason Testbed/host/New-LiveTestSettings.ps1 does the same).
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }

# ---------------------------------------------------------------------------------------------
# Everything this script names, in one place.
# ---------------------------------------------------------------------------------------------

# The VSTO runtime redistributable, pinned as every release has pinned it - the same file every
# release compiles into its installer, and Tools/Publish-Release.ps1 builds through this script.
# Microsoft-signed, version 10.0.60917.00.
$VstoRuntimeSha256 = 'CFE1A40BBE4A50022DB2164ABDB0154984E2CECB761A23CDC81CB5754F6E0A18'
$VstoRuntimeBytes  = 41828424
$VstoRuntimeSource = 'https://download.microsoft.com/download/5/d/2/5d24f8f8-efbb-4b63-aa33-3785e3104713/vstor_redist.exe'

# RegisterAI, the maintainer's own registrar (Q246, decided 2026-12-15: "do it the same as browserai"):
# setup's helper, the add-in and OutlookAI Settings run it to keep the mail server registered in the AI
# apps on the PC (Q250, Q252). Staged media like the
# VSTO runtime - never downloaded by a build - at the version and SHA-256 its release's own SHA256SUMS
# lists, which GitHub's asset digest and the file itself matched on 2026-12-28 (Testbed/MEDIA.md). A new
# version is a deliberate edit of these four values from that release's SHA256SUMS.
$RegisterAiVersion = '1.0.1'
$RegisterAiSha256  = '4DA1960787B9F906E2FCE7F7A454AFB27B49C194BED8F66DC2368EA3093DA7D6'
$RegisterAiBytes   = 3994624
$RegisterAiSource  = 'https://github.com/SixFive7/RegisterAI/releases/download/v1.0.1/RegisterAI.exe'
# Where the installer carries it: publish\RegisterAI lands at {app}\RegisterAI, where OutlookAI.Core's
# RegisterAiTool.Under looks for it (T1 InstallerClientRegistrationTests holds the two together).
$RegisterAiPublishFolder = 'RegisterAI'
$RegisterAiFileName = 'RegisterAI.exe'

$StandInSentinel = 'TESTBED-NO-HOST-WRITE'
# The throwaway signing certificate's subject: what a testbed build signs with, and the one thing
# Remove-ThrowawayCertificate matches besides its thumbprint.
$ThrowawaySubject = 'CN=OutlookAI Testbed'

# What every developer build carries (Properties/AssemblyInfo.cs, McpServer/Directory.Build.props),
# and therefore what a release build may never carry.
$DeveloperVersion = '99.99.99.0'

# The two executables the MCP server's publish must produce, each stamped with the release version.
$ServerExecutables = @('OutlookAI.McpServer.exe', 'OutlookAI.ComHost.exe')
# The helper Installer.iss runs from {app}\RuntimeSetup to set up the server's runtime (Q172).
$RuntimeSetupExecutable = 'OutlookAI.RuntimeSetup.exe'
# Where in OutlookAI's folder the packages' own notice files go, as the packages ship them (Q218 (a)).
$PackageNoticesFolder = 'package-notices'

# The one registry key whose change is always a failure, never a warning: it is what makes the
# maintainer's own Outlook load an add-in, and the build is the only thing here that could touch it.
$AddinRegistrationKey = 'Software\Microsoft\Office\Outlook\Addins\OutlookAI'

# The files through which the add-in and the mail server agree: OutlookAI.Core's, in its add-in
# namespace, which both use since the code-sharing refactor's stage S3 - the add-in from the Core.dll
# beside it, built from the same commit. The manifest carries their hashes;
# Testbed/guest/Install-OutlookAIAddIn.ps1 holds the same list.
$ContractFiles = @('McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs', 'McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs')

# What the guest script expects, repeated in the instructions this prints.
$GuestAddInRoot = 'C:\OutlookAI-Q5\addin'
$GuestMediaRoot = 'C:\OutlookAI-Q5\media'
$ManifestFileName = 'addin-payload.json'

# Every program call goes through Invoke-NativeCommand, so that Windows PowerShell 5.1 cannot end
# the script on a program's first stderr line (Q78). It is one of the helpers the scripts share,
# dot-sourced from Testbed/guest/ScriptHelpers.ps1 (Q166 (b), decision 215 (a)), which says why.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
# The add-in build's three guards and their helpers, and the values they rest on, in one copy for this
# script and Tools/Switch-AddInBuild.ps1, the two that may build the add-in (Q81 rule 2; Q154, P07).
. (Join-Path $PSScriptRoot 'AddInBuild.ps1')

# =============================================================================================
# PURE DECISIONS. Everything below this line up to the I/O section decides from its arguments
# alone, so -SelfTest can drive it on any machine.
# =============================================================================================

function Test-IsTestbedGuestIdentity {
    param([string] $ComputerName, [string] $UserName)
    # This script builds on the HOST. A guest has no Visual Studio, and the guest identity is the
    # one Testbed/host/New-AnswerFile.ps1 hands out: OAI-* machines, logged on as vmadmin.
    if ($ComputerName -and $ComputerName.StartsWith('OAI-', [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($UserName -and $UserName -eq 'vmadmin') { return $true }
    return $false
}

# Guard 3. A snapshot is a sorted list of lines; comparing two is set arithmetic.
function Compare-HostSnapshot {
    param([string[]] $Before, [string[]] $After)
    $b = @{}
    foreach ($l in @($Before)) { if ($null -ne $l) { $b[$l] = $true } }
    $a = @{}
    foreach ($l in @($After)) { if ($null -ne $l) { $a[$l] = $true } }
    $added = @()
    foreach ($l in $a.Keys) { if (-not $b.ContainsKey($l)) { $added += $l } }
    $removed = @()
    foreach ($l in $b.Keys) { if (-not $a.ContainsKey($l)) { $removed += $l } }
    return [pscustomobject]@{
        Added   = @($added | Sort-Object)
        Removed = @($removed | Sort-Object)
        Same    = ($added.Count -eq 0 -and $removed.Count -eq 0)
    }
}

# Guard 3's verdict on traces. A THROWAWAY key did not exist before the build, so any line naming it
# afterwards is a trace. The RELEASE key did, and must still be there afterwards - in My, and in
# TrustedPublisher and CA where the installed release put its public half - so for it only lines the
# build ADDED count. The build directory counts wherever it appears, in both modes.
function Find-HostTraces {
    param([string[]] $Before, [string[]] $After, [string] $BuildDirectory, [string] $Thumbprint, [string] $ModulusBase64, [switch] $KeyExistedBefore)
    if (-not $KeyExistedBefore) {
        return @(Find-BuildFootprint -Lines $After -BuildDirectory $BuildDirectory -Thumbprint $Thumbprint -ModulusBase64 $ModulusBase64)
    }
    $added = @((Compare-HostSnapshot -Before $Before -After $After).Added)
    $hits = @(Find-BuildFootprint -Lines $After -BuildDirectory $BuildDirectory) +
        @(Find-BuildFootprint -Lines $added -Thumbprint $Thumbprint -ModulusBase64 $ModulusBase64)
    return @($hits | Where-Object { $null -ne $_ } | Sort-Object -Unique)
}

# The release workflow's "Stamp assembly version", kept by the release build: every AssemblyVersion and
# AssemblyFileVersion attribute gets the release version. Both must be there - a source with only
# one would ship a DLL whose two versions disagree - so a text missing either returns $null.
function Set-AssemblyInfoVersion {
    param([string] $Text, [string] $Version)
    $assembly = [regex]'AssemblyVersion\("[^"]*"\)'
    $file = [regex]'AssemblyFileVersion\("[^"]*"\)'
    if ($assembly.Matches($Text).Count -eq 0 -or $file.Matches($Text).Count -eq 0) { return $null }
    $Text = $assembly.Replace($Text, ('AssemblyVersion("' + $Version + '")'))
    return $file.Replace($Text, ('AssemblyFileVersion("' + $Version + '")'))
}

# The release workflow's "Publish MCP server": framework-dependent on purpose (self-contained would add about
# 70 MB and pass the updater's 50 MB download cap), win-x64, and -p:Version so the server carries
# the add-in's version - one app, one version. No build servers: nothing may outlive the publish.
function Get-ServerPublishArgumentList {
    param([string] $ProjectPath, [string] $Version, [string] $OutputDir)
    $project = $ProjectPath
    if ($project -match '\s') { $project = '"' + $project + '"' }
    $output = $OutputDir
    if ($output -match '\s') { $output = '"' + $output + '"' }
    return @('publish', $project, '-c', 'Release', '-r', 'win-x64', '--self-contained', 'false',
        "-p:Version=$Version", '-o', $output, '--disable-build-servers', '--nologo')
}

# Every program file the installer carries that this repository does not build has its licence notice
# in THIRD-PARTY-NOTICES.txt, which names each one by its place in OutlookAI's folder, on a line of its
# own (Q218 (a), decided by the maintainer 2026-12-15). A package that enters the payload with no notice
# stops the build here, not at a reader who finds its licence missing. A program file is a .dll or an
# .exe, or the add-in's deployment copy of one, which has .deploy added to its name and sits in a folder
# named after the version; the list calls that folder Application Files\OutlookAI_<version>\. OutlookAI's
# own files, OutlookAI*, are under LICENSE, and a file that is no program needs no entry.
function Test-ForeignProgramFile {
    param([string] $RelativePath)
    $leaf = Split-Path -Leaf $RelativePath
    return (($leaf -match '\.(dll|exe)(\.deploy)?$') -and ($leaf -notlike 'OutlookAI*'))
}

# A file's place in the form the list gives it: the deployment folder without its version.
function ConvertTo-NoticePlace {
    param([string] $RelativePath)
    return ($RelativePath -replace '^Application Files\\OutlookAI_[^\\]+\\', 'Application Files\OutlookAI_<version>\')
}

# The files the list does not name, each in the form the list would give it: the program files of
# other makers, and the packages' own notice files copied under package-notices\ (Q218 (a)).
function Get-UnnoticedPayloadFiles {
    param([string[]] $RelativePaths, [string] $NoticesText)
    $missing = @()
    foreach ($relative in $RelativePaths) {
        $isPackageNotice = $relative.StartsWith($PackageNoticesFolder + '\', [System.StringComparison]::OrdinalIgnoreCase)
        if (-not $isPackageNotice -and -not (Test-ForeignProgramFile -RelativePath $relative)) { continue }
        $listed = ConvertTo-NoticePlace -RelativePath $relative
        if (-not [regex]::IsMatch($NoticesText, '(?mi)^  ' + [regex]::Escape($listed) + '\s')) { $missing += $listed }
    }
    return $missing
}

# Whether a tree's Installer.iss puts THIRD-PARTY-NOTICES.txt in OutlookAI's folder, as every commit
# since Q218 (a) does. -Ref can name an older commit, whose installer carries no notices to hold to.
function Test-InstallerCarriesNotices {
    param([string] $InstallerText)
    return [regex]::IsMatch($InstallerText, '(?mi)^[ \t]*Source:[ \t]*"THIRD-PARTY-NOTICES\.txt"')
}

# A package's own notice of the other people's code it may hold - THIRD-PARTY-NOTICES.TXT in
# Microsoft's packages - which NuGet leaves in the package cache and no build copies into its output.
# Setup carries each one as the package ships it, under package-notices\ (Q218 (a); how, by the
# coordinator's decision of 2026-12-15). Copied at build time, never committed: they hold other
# people's e-mail addresses, which Tools/Checks/check-personal-data.ps1 keeps out of this repository.
function Test-PackageNoticeFileName {
    param([string] $Name)
    return [bool]($Name -match '^third-?party-?notices(\.txt|\.md)?$')
}

# The packages a build's restore records - each obj\project.assets.json, parsed - say provide the given
# file names: for each name, in lower case, the runtime files of that name in any target, each with its
# package's key, id/version, and its path in the package. A name two packages provide gives both, so no
# notice is missed; a name none provides - the files from Visual Studio, OutlookAI's own - gives none.
function Get-ProvidedFiles {
    param([object[]] $AssetsRecords, [string[]] $FileNames)
    $found = @{}
    foreach ($n in $FileNames) { $found[$n.ToLowerInvariant()] = [ordered]@{} }
    foreach ($record in $AssetsRecords) {
        if ($null -eq $record -or $null -eq $record.targets) { continue }
        foreach ($target in $record.targets.PSObject.Properties) {
            foreach ($library in $target.Value.PSObject.Properties) {
                if ([string]$library.Value.type -ne 'package') { continue }
                foreach ($section in @('runtime', 'runtimeTargets')) {
                    $files = $library.Value.$section
                    if ($null -eq $files) { continue }
                    foreach ($file in $files.PSObject.Properties) {
                        $name = ($file.Name -split '/')[-1].ToLowerInvariant()
                        if ($found.ContainsKey($name)) { $found[$name]["$($library.Name)|$($file.Name)"] = [pscustomobject]@{ Key = $library.Name; Path = $file.Name } }
                    }
                }
            }
        }
    }
    return $found
}

# Those packages' keys, once each.
function Get-ProvidingPackages {
    param([object[]] $AssetsRecords, [string[]] $FileNames)
    $provided = Get-ProvidedFiles -AssetsRecords $AssetsRecords -FileNames $FileNames
    return @($provided.Values | ForEach-Object { $_.Values } | ForEach-Object { $_.Key } | Sort-Object -Unique)
}

# The folder a package was restored to, by the restore records and the package folders they name.
function Get-PackageFolder {
    param([object[]] $AssetsRecords, [string] $Key)
    foreach ($record in $AssetsRecords) {
        if ($null -eq $record.libraries -or $null -eq $record.packageFolders) { continue }
        $library = $record.libraries.PSObject.Properties[$Key]
        if ($null -eq $library) { continue }
        foreach ($root in $record.packageFolders.PSObject.Properties) {
            $candidate = Join-Path $root.Name ([string]$library.Value.path).Replace('/', '\')
            if (Test-Path -LiteralPath $candidate) { return $candidate }
        }
    }
    throw "No package folder the restore records name holds $Key."
}

# WHERE A FILE OF THE PAYLOAD COMES FROM, as THIRD-PARTY-NOTICES.txt names it in its second column: the
# package and version whose file it is, byte for byte. When no package's file of that name has its bytes, it
# is every package that provides the name, and with none 'Visual Studio', whose tools put the rest there.
# $Provided is Get-ProvidedFiles' for the payload's names.
function Get-PayloadFileOrigins {
    param([object[]] $AssetsRecords, [hashtable] $Provided, [string] $Path)
    $name = ((Split-Path -Leaf $Path) -replace '\.deploy$', '').ToLowerInvariant()
    $candidates = @()
    if ($Provided.ContainsKey($name)) { $candidates = @($Provided[$name].Values) }
    if ($candidates.Count -eq 0) { return @('Visual Studio') }
    $hash = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    $same = @($candidates | Where-Object {
            $file = Join-Path (Get-PackageFolder -AssetsRecords $AssetsRecords -Key $_.Key) $_.Path.Replace('/', '\')
            (Test-Path -LiteralPath $file) -and (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -eq $hash })
    if ($same.Count -gt 0) { $candidates = $same }
    return @($candidates | ForEach-Object { $_.Key -replace '/', ' ' } | Sort-Object -Unique)
}

# THE LIST NAMES THE VERSION THE INSTALLER CARRIES (2026-12-28). $Origins says of each program file of
# another maker, by its place, where it comes from (above). Reported: a listed file whose line names
# something else, and any other place in the notices that names one of those packages with another version -
# the heading over a licence, for one. A file with no line at all is Get-UnnoticedPayloadFiles'. Pure.
function Get-WrongNotices {
    param([System.Collections.IDictionary] $Origins, [string] $NoticesText)
    $problems = @()
    $onAFilesLine = @{}
    foreach ($relative in $Origins.Keys) {
        $listed = ConvertTo-NoticePlace -RelativePath $relative
        $line = [regex]::Match($NoticesText, '(?mi)^  ' + [regex]::Escape($listed) + '[ \t]+(\S+(?: \S+)*)')
        if (-not $line.Success) { continue }
        $onAFilesLine[$line.Groups[1].Index] = $true
        $from = @($Origins[$relative])
        if ($from -notcontains $line.Groups[1].Value) { $problems += "$listed is from $($from -join ' or '), and the list says $($line.Groups[1].Value)" }
    }
    $versions = @{}
    foreach ($from in @($Origins.Values | ForEach-Object { $_ })) {
        $id, $version = $from -split ' (?=\d\S*$)', 2
        if (-not $version) { continue }
        if (-not $versions.ContainsKey($id)) { $versions[$id] = @() }
        if ($versions[$id] -notcontains $version) { $versions[$id] += $version }
    }
    foreach ($id in @($versions.Keys | Sort-Object)) {
        foreach ($m in [regex]::Matches($NoticesText, '(?<![\w.])' + [regex]::Escape($id) + ' (\d+(?:\.\d+)+(?:-[0-9A-Za-z.-]+)?)')) {
            if ($versions[$id] -contains $m.Groups[1].Value -or $onAFilesLine.ContainsKey($m.Index)) { continue }
            $at = $NoticesText.Substring(0, $m.Index).Split("`n").Count
            $problems += "line $at names $($m.Value), and the installer carries $id $($versions[$id] -join ' and ')"
        }
    }
    return $problems
}

# The name a package's notice file gets under package-notices\: after the repository and commit its
# .nuspec names, which the packages built from one tree share - dotnet-dotnet-297acf9.txt - or, for a
# package that names neither, after the package - System.Reflection.DispatchProxy-4.7.1.txt.
function Get-NoticeCopyName {
    param([string] $PackageId, [string] $Version, [string] $RepositoryUrl, [string] $Commit)
    $repository = [regex]::Match([string]$RepositoryUrl, '^https?://github\.com/([^/]+)/([^/]+?)(?:\.git)?/?$', 'IgnoreCase')
    if ($repository.Success -and ([string]$Commit -match '^[0-9A-Fa-f]{7,40}$')) {
        return ('{0}-{1}-{2}.txt' -f $repository.Groups[1].Value, $repository.Groups[2].Value, $Commit.Substring(0, 7).ToLowerInvariant())
    }
    return ('{0}-{1}.txt' -f $PackageId, $Version)
}

# One copy of each distinct notice file, under its name, with every package that carries it. Two
# packages whose files would share a name but not their bytes would overwrite each other, so that is a
# problem, never a copy.
function Get-NoticeCopyPlan {
    param([object[]] $Notices)
    $byName = [ordered]@{}
    $problems = @()
    foreach ($n in @($Notices | Sort-Object Name, Package)) {
        if (-not $byName.Contains($n.Name)) {
            $byName[$n.Name] = [pscustomobject]@{ Name = $n.Name; Source = $n.Source; Hash = $n.Hash; Packages = @($n.Package) }
        }
        elseif ($byName[$n.Name].Hash -ne $n.Hash) {
            $problems += ('{0} and {1} carry different notices that would both be {2}' -f $byName[$n.Name].Packages[0], $n.Package, $n.Name)
        }
        else { $byName[$n.Name].Packages += $n.Package }
    }
    return [pscustomobject]@{ Copies = @($byName.Values); Problems = @($problems) }
}

# Each notice file the packages that provide the given file names carry, found through the restore
# records and the package folders they name: the package, the file, its name under package-notices\
# and its SHA-256. A package with no notice file adds nothing.
function Get-PackageNotices {
    param([object[]] $AssetsRecords, [string[]] $FileNames)
    $notices = @()
    foreach ($key in (Get-ProvidingPackages -AssetsRecords $AssetsRecords -FileNames $FileNames)) {
        $folder = Get-PackageFolder -AssetsRecords $AssetsRecords -Key $key
        $id, $version = $key -split '/', 2
        $files = @(Get-ChildItem -LiteralPath $folder -File | Where-Object { Test-PackageNoticeFileName -Name $_.Name })
        if ($files.Count -eq 0) { continue }
        $url = ''
        $commit = ''
        $nuspec = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.nuspec')
        if ($nuspec.Count -gt 0) {
            $repository = ([xml][System.IO.File]::ReadAllText($nuspec[0].FullName)).package.metadata.repository
            if ($repository) { $url = [string]$repository.url; $commit = [string]$repository.commit }
        }
        $name = Get-NoticeCopyName -PackageId $id -Version $version -RepositoryUrl $url -Commit $commit
        foreach ($f in $files) {
            $notices += [pscustomobject]@{ Package = "$id $version"; Source = $f.FullName; Name = $name; Hash = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash }
        }
    }
    return $notices
}

# The runtime helper: .NET Framework 4.8, for which -r and --self-contained mean nothing - it runs on
# the Framework every supported Windows has, before any .NET 11 is on the machine (Q172).
function Get-RuntimeSetupPublishArgumentList {
    param([string] $ProjectPath, [string] $Version, [string] $OutputDir)
    $project = $ProjectPath
    if ($project -match '\s') { $project = '"' + $project + '"' }
    $output = $OutputDir
    if ($output -match '\s') { $output = '"' + $output + '"' }
    return @('publish', $project, '-c', 'Release', '-f', 'net48',
        "-p:Version=$Version", '-o', $output, '--disable-build-servers', '--nologo')
}

function Test-ThumbprintText { param([string] $Value) return [bool]($Value -match '^[0-9A-Fa-f]{40}$') }

# =============================================================================================
# SELF-TEST
# =============================================================================================
function Invoke-SelfTest {
    Start-SelfTest

    # Compared with -ceq and searched with String.Contains. Never -like: Testbed/README.md
    # section 4b records the false greens a bracket in a -like pattern produced.

    Write-Host '== host identity guard =='
    Assert-SelfTestEqual 'the maintainer workstation is not a guest' $false (Test-IsTestbedGuestIdentity -ComputerName 'DEV-PC' -UserName 'devuser')
    Assert-SelfTestEqual 'an OAI- machine is a guest' $true (Test-IsTestbedGuestIdentity -ComputerName 'OAI-INDEXED' -UserName 'someone')
    Assert-SelfTestEqual 'the prefix is case-insensitive' $true (Test-IsTestbedGuestIdentity -ComputerName 'oai-unindexed' -UserName 'x')
    Assert-SelfTestEqual 'vmadmin anywhere is a guest' $true (Test-IsTestbedGuestIdentity -ComputerName 'DEV-PC' -UserName 'vmadmin')

    Write-Host ''
    Write-Host '== version =='
    Assert-SelfTestEqual 'the developer version is accepted' $true (Test-FourPartVersion '99.99.99.0')
    Assert-SelfTestEqual 'three parts are refused' $false (Test-FourPartVersion '3.1.0')
    Assert-SelfTestEqual 'a part over 65535 is refused' $false (Test-FourPartVersion '1.2.3.70000')
    Assert-SelfTestEqual 'text is refused' $false (Test-FourPartVersion '1.2.3.x')

    Write-Host ''
    Write-Host '== guard 1: RegisterOfficeAddin is not scheduled =='
    $chain = Get-PrepareForRunOverride
    Assert-SelfTestEqual 'the chain is exactly the VSTO one minus registration' 'CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild' $chain
    Assert-SelfTestEqual 'the chain does not name RegisterOfficeAddin' $false ($chain.Contains('RegisterOfficeAddin'))

    Write-Host ''
    Write-Host '== guard 2: the stand-in targets =='
    $targets = Get-NoHostWriteTargets -WrittenBy 'Testbed/host/Publish-AddInPayload.ps1'
    $doc = New-Object System.Xml.XmlDocument
    $parsed = $true
    try { $doc.LoadXml($targets) } catch { $parsed = $false }
    Assert-SelfTestEqual 'the generated targets file is well-formed XML' $true $parsed
    if ($parsed) {
        $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
        $ns.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
        $tasks = $doc.SelectNodes('//m:UsingTask', $ns)
        Assert-SelfTestEqual 'it declares exactly three tasks' 3 $tasks.Count
        foreach ($t in $tasks) {
            $name = $t.GetAttribute('TaskName')
            Assert-SelfTestEqual "$name overrides (Override=true)" 'true' $t.GetAttribute('Override')
            Assert-SelfTestEqual "$name is an inline task" 'RoslynCodeTaskFactory' $t.GetAttribute('TaskFactory')
            $declared = @($t.SelectNodes('m:ParameterGroup/*', $ns) | ForEach-Object { $_.LocalName })
            foreach ($p in $StandInTasks[$name].Parameters) {
                Assert-SelfTestEqual "$name declares $p" $true ($declared -contains $p)
            }
            $code = $t.SelectSingleNode('m:Task/m:Code', $ns).InnerText
            Assert-SelfTestEqual "$name only logs" $true ($code.Contains('Log.LogMessage') -and -not $code.Contains('Registry') -and -not $code.Contains('File.'))
            Assert-SelfTestEqual "$name logs the sentinel" $true ($code.Contains("$StandInSentinel`: $name did not run"))
        }
        Assert-SelfTestEqual 'the output of RegisterFormRegions is declared as an output' 'true' ($doc.SelectSingleNode("//m:UsingTask[@TaskName='RegisterFormRegions']/m:ParameterGroup/m:FormRegionNamesAndMessageClasses", $ns).GetAttribute('Output'))
        $import = $doc.SelectSingleNode('//m:Import', $ns)
        Assert-SelfTestEqual 'the machine hook it replaces is chained, from MSBuild''s own expression' '$(MSBuildExtensionsPath)\v$(MSBuildToolsVersion)\Custom.Before.Microsoft.Common.targets' $import.GetAttribute('Project')
        Assert-SelfTestEqual 'and only when it exists' $true ($import.GetAttribute('Condition').StartsWith('Exists('))
    }

    # Against the REAL VSTO targets, when this machine has them: every attribute the targets pass
    # each writing task must be declared by its stand-in, or MSBuild refuses the call. The same
    # comparison -CompareInstalledTargets makes - which FAILS where this skips (D7 (c)).
    $installedTargets = @(Find-InstalledVstoTargets)
    if ($installedTargets.Count -gt 0) {
        foreach ($r in @(Compare-StandInsWithTargets -TargetsText (Get-Content -LiteralPath $installedTargets[0] -Raw))) {
            Assert-SelfTestEqual $r.What $r.Expected $r.Actual
        }
        Write-Host "       (read: $($installedTargets[0]))"
    }
    else {
        Write-Host '  SKIP the installed-targets comparison: no Visual Studio with the Office workload here.'
    }

    Write-Host ''
    Write-Host '== D7 (c): the comparison itself, on synthetic targets - runs everywhere =='
    $synthetic = @'
<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
  <PropertyGroup><PrepareForRunDependsOn>CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild;RegisterOfficeAddin;</PrepareForRunDependsOn></PropertyGroup>
  <Target Name="RegisterOfficeAddin"><SetOffice2007AddInRegistration Url="u" AddInName="n" Condition="c" /></Target>
  <Target Name="T"><SetInclusionListEntry DeploymentManifestFullPath="d" CertificateThumbprint="t" /><RegisterFormRegions AddInName="n" AssemblyName="a" OfficeApplication="o" /></Target>
</Project>
'@
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic)
    Assert-SelfTestEqual 'targets the stand-ins cover pass every assertion' 0 @($r | Where-Object { [string]$_.Expected -cne [string]$_.Actual }).Count
    Assert-SelfTestEqual 'one assertion pair per stand-in, and two about the chain' 8 $r.Count
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('CertificateThumbprint="t"', 'CertificateThumbprint="t" NewWriterSwitch="x"'))
    Assert-SelfTestEqual 'a parameter the stand-in lacks is named' 'NewWriterSwitch' (@($r | Where-Object { $_.What -eq 'SetInclusionListEntry - the installed targets pass nothing the stand-in lacks' })[0].Actual)
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('RegisterOfficeAddin;', ''))
    Assert-SelfTestEqual 'a chain that lost RegisterOfficeAddin; fails' 'False' ([string](@($r | Where-Object { $_.What -eq 'the installed targets still put RegisterOfficeAddin on PrepareForRun' })[0].Actual))
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('<RegisterFormRegions AddInName="n" AssemblyName="a" OfficeApplication="o" />', ''))
    Assert-SelfTestEqual 'a writer the targets stopped calling fails' 'False' ([string](@($r | Where-Object { $_.What -eq 'RegisterFormRegions - the installed targets do call it' })[0].Actual))

    Write-Host ''
    Write-Host '== the MSBuild command line =='
    $args1 = Get-MSBuildArgumentList -ProjectPath 'C:\b\source\OutlookAI.csproj' -Thumbprint 'ABCDEF' -StandInTargets 'C:\b\NoHostWrite.targets' -ApplicationVersion '99.99.99.0' -FileLog 'C:\b\msbuild.log'
    $joined = $args1 -join ' '
    Assert-SelfTestEqual 'publishes, like every release' $true ($args1 -contains '/t:Publish')
    Assert-SelfTestEqual 'semicolons in DefineConstants are escaped' $true ($args1 -contains '/p:DefineConstants=VSTO40%3BTRACE')
    Assert-SelfTestEqual 'the chain is ONE quoted global property with a REAL semicolon' $true ($args1 -contains '/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"')
    Assert-SelfTestEqual 'and never the %3B spelling, which names one bogus target' $false ($joined.Contains('CopyFilesToOutputDirectory%3B'))
    Assert-SelfTestEqual 'the detailed log is asked for' $true ($joined.Contains('Verbosity=detailed'))
    Assert-SelfTestEqual 'the stand-ins are imported' $true ($args1 -contains '/p:CustomBeforeMicrosoftCommonTargets=C:\b\NoHostWrite.targets')
    Assert-SelfTestEqual 'the throwaway key signs' $true ($args1 -contains '/p:ManifestCertificateThumbprint=ABCDEF')
    Assert-SelfTestEqual 'the IDE''s registering behaviour is pinned off, as in the dev build' $true ($args1 -contains '/p:BuildingInsideVisualStudio=false')
    Assert-SelfTestEqual 'no compiler server' $true ($args1 -contains '/p:UseSharedCompilation=false')
    Assert-SelfTestEqual 'no reused nodes' $true ($args1 -contains '/nodeReuse:false')
    Assert-SelfTestEqual 'nothing registers by name' $false ($joined.Contains('RegisterOfficeAddin'))
    Assert-SelfTestEqual 'the build restores OutlookAI.Core''s packages first (Q167)' $true ($args1 -contains '/restore')
    Assert-SelfTestEqual 'a testbed build sets no Version property - Core keeps the developer version' 0 @($args1 | Where-Object { $_.StartsWith('/p:Version=') }).Count
    $argsRelease = Get-MSBuildArgumentList -ProjectPath 'C:\b\source\OutlookAI.csproj' -Thumbprint 'ABCDEF' -StandInTargets 'C:\b\NoHostWrite.targets' -ApplicationVersion '3.1.1.900' -FileLog 'C:\b\msbuild.log' -AssemblyVersion '3.1.1.900'
    Assert-SelfTestEqual 'a release build carries its version into Core''s build' $true ($argsRelease -contains '/p:Version=3.1.1.900')
    $evalArgs1 = @(Get-MSBuildEvaluationArgumentList -BuildArguments $args1)
    Assert-SelfTestEqual 'guard 1''s evaluation runs no target' 0 @($evalArgs1 | Where-Object { $_.StartsWith('/t:') }).Count
    Assert-SelfTestEqual 'and restores nothing' $false ($evalArgs1 -contains '/restore')
    Assert-SelfTestEqual 'and writes no file log' 0 @($evalArgs1 | Where-Object { $_.StartsWith('/flp:') }).Count
    Assert-SelfTestEqual 'it asks for the chain' '-getProperty:PrepareForRunDependsOn' $evalArgs1[$evalArgs1.Count - 1]
    Assert-SelfTestEqual 'with the build''s own global properties' $true (($evalArgs1 -contains '/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"') -and ($evalArgs1 -contains '/p:CustomBeforeMicrosoftCommonTargets=C:\b\NoHostWrite.targets'))
    $args2 = Get-MSBuildArgumentList -ProjectPath 'C:\a b\OutlookAI.csproj' -Thumbprint 'AB' -StandInTargets 'C:\a b\t.targets' -ApplicationVersion '1.2.3.4' -FileLog 'C:\a b\l.log'
    Assert-SelfTestEqual 'a project path with a space is quoted' '"C:\a b\OutlookAI.csproj"' $args2[0]
    Assert-SelfTestEqual 'a property value with a space is quoted' $true ($args2 -contains '/p:CustomBeforeMicrosoftCommonTargets="C:\a b\t.targets"')
    Assert-SelfTestEqual 'a file log path with a space is quoted whole' $true ($args2 -contains '/flp:"LogFile=C:\a b\l.log;Verbosity=detailed;Encoding=UTF-8"')

    Write-Host ''
    Write-Host '== guard 1 proof: MSBuild''s own evaluation =='
    Assert-SelfTestEqual 'the evaluated chain is accepted' 0 (Test-EvaluatedPrepareForRun "`r`n      CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild`r`n").Count
    Assert-SelfTestEqual 'a chain still carrying RegisterOfficeAddin is refused' $true ((Test-EvaluatedPrepareForRun 'CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild;RegisterOfficeAddin;') -join ' ').Contains('guard 1 did not take')
    Assert-SelfTestEqual 'an empty evaluation is refused' 2 (Test-EvaluatedPrepareForRun '').Count

    Write-Host ''
    Write-Host '== guards 1 and 2, proven from the build log =='
    $vsfab = 'Done building target "VisualStudioForApplicationsBuild" in project "OutlookAI.csproj".'
    $good = "a`r`n$StandInSentinel`: SetInclusionListEntry did not run on the build host; nothing was written.`r`n$StandInSentinel`: RegisterFormRegions did not run on the build host; nothing was written.`r`n$vsfab"
    $v = Test-StandInSentinels -LogText $good
    Assert-SelfTestEqual 'both scheduled stand-ins logged and the manifests were made: accepted' $true $v.Ok
    Assert-SelfTestEqual 'and nothing to note' 0 $v.Notes.Count
    $v = Test-StandInSentinels -LogText $vsfab
    Assert-SelfTestEqual 'a log with no stand-in lines is refused' $false $v.Ok
    Assert-SelfTestEqual 'naming both scheduled tasks' 2 $v.Problems.Count
    $v = Test-StandInSentinels -LogText ($good.Replace($vsfab, ''))
    Assert-SelfTestEqual 'a build that never made the manifests is refused' $true (($v.Problems -join ' ').Contains('never finished'))
    $v = Test-StandInSentinels -LogText ($good + "`r`nTarget ""RegisterOfficeAddin"" in file ""x.targets"":")
    Assert-SelfTestEqual 'the registration TARGET appearing is refused' $true (($v.Problems -join ' ').Contains('guard 1 did not hold'))
    $v = Test-StandInSentinels -LogText ($good + "`r`n$StandInSentinel`: SetOffice2007AddInRegistration did not run on the build host; nothing was written.")
    Assert-SelfTestEqual 'the registration stand-in running is accepted' $true $v.Ok
    Assert-SelfTestEqual 'but noted as guard 1 failing' 1 $v.Notes.Count

    Write-Host ''
    Write-Host '== form regions =='
    Assert-SelfTestEqual 'the designer boilerplate is not a form region' 0 (Find-FormRegionDeclarations -SourceTexts @('internal sealed partial class ThisFormRegionCollection : Microsoft.Office.Tools.Outlook.FormRegionCollectionBase')).Count
    Assert-SelfTestEqual 'a declared form region is found' '[FormRegionMessageClass' ((Find-FormRegionDeclarations -SourceTexts @('[FormRegionMessageClass("IPM.Note")]')) -join ',')

    Write-Host ''
    Write-Host '== the signing key, as the VSTO trust store holds it =='
    $manifest = '<asmv1:assembly xmlns:asmv1="urn:schemas-microsoft-com:asm.v1"><Signature xmlns="http://www.w3.org/2000/09/xmldsig#"><KeyInfo><KeyValue><RSAKeyValue><Modulus>AAEC
AwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue></KeyValue></KeyInfo></Signature><x><RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue></x></asmv1:assembly>'
    Assert-SelfTestEqual 'namespace and line breaks do not matter' '<RSAKeyValue><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' (Get-ManifestSigningKeyXml -ManifestXml $manifest)
    $twoKeys = $manifest.Replace('<x><RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"><Modulus>AAECAwQ=', '<x><RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"><Modulus>BBBBBBB=')
    $threw = $false
    try { $null = Get-ManifestSigningKeyXml -ManifestXml $twoKeys } catch { $threw = $true }
    Assert-SelfTestEqual 'a manifest signed by two keys is refused' $true $threw
    $threw = $false
    try { $null = Get-ManifestSigningKeyXml -ManifestXml '<a/>' } catch { $threw = $true }
    Assert-SelfTestEqual 'an unsigned manifest is refused' $true $threw

    Write-Host ''
    Write-Host '== guard 3: the host snapshot =='
    $before = @('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI|Manifest=String:file:///C:/Source/SixFive7/OutlookAI/bin/Release/OutlookAI.vsto|vstolocal', 'CERT\My\AAAA')
    $same = Compare-HostSnapshot -Before $before -After $before
    Assert-SelfTestEqual 'an unchanged host is the same' $true $same.Same
    $after = @('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI|Manifest=String:file:///C:/w/.work/testbed-addin-payload/source/bin/Release/OutlookAI.vsto|vstolocal', 'CERT\My\AAAA')
    $diff = Compare-HostSnapshot -Before $before -After $after
    Assert-SelfTestEqual 'a repointed registration is a difference' $false $diff.Same
    Assert-SelfTestEqual 'with one line added' 1 $diff.Added.Count
    Assert-SelfTestEqual 'and one removed' 1 $diff.Removed.Count
    $reg = Select-KeyLines -Lines $after -KeyPath 'Software\Microsoft\Office\Outlook\Addins\OutlookAI'
    Assert-SelfTestEqual 'the registration key is selected on its own' 1 $reg.Count
    Assert-SelfTestEqual 'a sibling add-in is not selected' 0 (Select-KeyLines -Lines @('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAIX|Manifest=String:x') -KeyPath 'Software\Microsoft\Office\Outlook\Addins\OutlookAI').Count
    $fp = Find-BuildFootprint -Lines $after -BuildDirectory 'C:\w\.work\testbed-addin-payload' -Thumbprint 'FFFF' -ModulusBase64 ''
    Assert-SelfTestEqual 'the build directory is found in forward-slash form' 1 $fp.Count
    $fp = Find-BuildFootprint -Lines @('CERT\TrustedPublisher\ABCDEF0123') -BuildDirectory 'C:\nowhere' -Thumbprint 'abcdef0123' -ModulusBase64 ''
    Assert-SelfTestEqual 'the throwaway thumbprint is found, any case' 1 $fp.Count
    $fp = Find-BuildFootprint -Lines @('HKCU\Software\Microsoft\VSTO\Security\Inclusion\{g}|PublicKey=String:<RSAKeyValue><Modulus>xPrBMfdqBmy/OOrjKDK+dHjJIpIm85CujHMgp6EKe9PSDSKL</Modulus>') -BuildDirectory '' -Thumbprint '' -ModulusBase64 'xPrBMfdqBmy/OOrjKDK+dHjJIpIm85CujHMgp6EKe9PSDSKLzZrFlPsG'
    Assert-SelfTestEqual 'the throwaway public key is found in a trust entry' 1 $fp.Count
    Assert-SelfTestEqual 'the maintainer own entries are not a footprint' 0 (Find-BuildFootprint -Lines $before -BuildDirectory 'C:\w\.work\testbed-addin-payload' -Thumbprint 'FFFF' -ModulusBase64 'ZZZZ').Count

    Write-Host ''
    Write-Host '== the payload manifest =='
    $okManifest = [pscustomobject]@{
        commit      = ('a' * 40)
        version     = '99.99.99.0'
        installer   = [pscustomobject]@{ file = 'OutlookAI-v99.99.99.0.exe'; sha256 = ('A' * 64) }
        addin       = [pscustomobject]@{ 'OutlookAI.dll' = ('B' * 64); 'OutlookAI.vsto' = ('C' * 64); 'OutlookAI.dll.manifest' = ('D' * 64) }
        signing     = [pscustomobject]@{ publicKeyXml = '<RSAKeyValue><Modulus>AA==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' }
        vstoRuntime = [pscustomobject]@{ sha256 = $VstoRuntimeSha256 }
        contract    = [pscustomobject]@{ 'McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs' = ('E' * 64); 'McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs' = ('F' * 64) }
    }
    Assert-SelfTestEqual 'a complete manifest has no problems' 0 (Test-PayloadManifestShape $okManifest $VstoRuntimeSha256 $ContractFiles).Count
    $bad = $okManifest.PSObject.Copy()
    $bad.commit = 'HEAD'
    Assert-SelfTestEqual 'a symbolic ref is not a commit' $true ((Test-PayloadManifestShape $bad $VstoRuntimeSha256 $ContractFiles) -join ' ').Contains('commit:')
    $bad = $okManifest.PSObject.Copy()
    $bad.contract = [pscustomobject]@{ 'McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs' = ('E' * 64) }
    Assert-SelfTestEqual 'a manifest without every contract hash is refused' $true ((Test-PayloadManifestShape $bad $VstoRuntimeSha256 $ContractFiles) -join ' ').Contains('contract.McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs')

    Write-Host ''
    Write-Host '== the release build (-ReleaseSigningThumbprint) =='
    $info = "using System.Reflection;`r`n[assembly: AssemblyVersion(""99.99.99.0"")]`r`n[assembly: AssemblyFileVersion(""99.99.99.0"")]`r`n"
    $stampedInfo = Set-AssemblyInfoVersion -Text $info -Version '3.1.1.900'
    Assert-SelfTestEqual 'AssemblyVersion is stamped' $true ($stampedInfo.Contains('AssemblyVersion("3.1.1.900")'))
    Assert-SelfTestEqual 'AssemblyFileVersion is stamped' $true ($stampedInfo.Contains('AssemblyFileVersion("3.1.1.900")'))
    Assert-SelfTestEqual 'and nothing else changes' $info.Replace('99.99.99.0', '3.1.1.900') $stampedInfo
    Assert-SelfTestEqual 'a source without AssemblyFileVersion is refused' $true ($null -eq (Set-AssemblyInfoVersion -Text 'AssemblyVersion("1.0.0.0")' -Version '3.1.1.900'))
    Assert-SelfTestEqual 'a source without AssemblyVersion is refused' $true ($null -eq (Set-AssemblyInfoVersion -Text 'AssemblyFileVersion("1.0.0.0")' -Version '3.1.1.900'))
    Assert-SelfTestEqual 'a 40-character thumbprint is accepted' $true (Test-ThumbprintText '2578F7B869383572E751DD6B61B5374C55C6E995')
    Assert-SelfTestEqual 'a short one is refused' $false (Test-ThumbprintText '2578F7B869383572E751DD6B61B5374C55C6E99')
    Assert-SelfTestEqual 'a non-hex one is refused' $false (Test-ThumbprintText '2578F7B869383572E751DD6B61B5374C55C6E99Z')
    $releaseKey = @('CERT\My\2578F7B869383572E751DD6B61B5374C55C6E995|CN=OutlookAI', 'CERT\TrustedPublisher\2578F7B869383572E751DD6B61B5374C55C6E995|CN=OutlookAI')
    Assert-SelfTestEqual 'the release key, there before and after, is no trace' 0 (Find-HostTraces -Before $releaseKey -After $releaseKey -BuildDirectory 'C:\w\.work\release' -Thumbprint '2578F7B869383572E751DD6B61B5374C55C6E995' -KeyExistedBefore).Count
    Assert-SelfTestEqual 'but the same lines ARE a trace of a throwaway key' 2 (Find-HostTraces -Before $releaseKey -After $releaseKey -BuildDirectory 'C:\w\.work\release' -Thumbprint '2578F7B869383572E751DD6B61B5374C55C6E995').Count
    $newTrust = 'HKCU\Software\Microsoft\VSTO\Security\Inclusion\{g}|Thumbprint=String:2578f7b869383572e751dd6b61b5374c55c6e995'
    Assert-SelfTestEqual 'a line the build added naming the release key is a trace' 1 (Find-HostTraces -Before $releaseKey -After ($releaseKey + $newTrust) -BuildDirectory 'C:\w\.work\release' -Thumbprint '2578F7B869383572E751DD6B61B5374C55C6E995' -KeyExistedBefore).Count
    $oldDirTrace = 'HKCU\Software\Microsoft\VSTO\Security\Inclusion\{h}|Url=String:file:///C:/w/.work/release/source/publish/OutlookAI.vsto'
    Assert-SelfTestEqual 'the build directory is a trace even on a line that was already there' 1 (Find-HostTraces -Before @($oldDirTrace) -After @($oldDirTrace) -BuildDirectory 'C:\w\.work\release' -Thumbprint 'FFFF' -KeyExistedBefore).Count
    $publishArgs = Get-ServerPublishArgumentList -ProjectPath 'C:\b\source\McpServer\OutlookAI.McpServer\OutlookAI.McpServer.csproj' -Version '3.1.1.900' -OutputDir 'C:\b\source\publish\McpServer'
    Assert-SelfTestEqual 'the server is published, Release, win-x64' 'publish|-c Release|-r win-x64' ('{0}|{1} {2}|{3} {4}' -f $publishArgs[0], $publishArgs[2], $publishArgs[3], $publishArgs[4], $publishArgs[5])
    Assert-SelfTestEqual 'framework-dependent - self-contained would pass the 50 MB cap' $true (($publishArgs -join ' ').Contains('--self-contained false'))
    Assert-SelfTestEqual 'with the release version' $true ($publishArgs -contains '-p:Version=3.1.1.900')
    Assert-SelfTestEqual 'into publish\McpServer, where Installer.iss picks it up' $true ($publishArgs -contains 'C:\b\source\publish\McpServer')
    Assert-SelfTestEqual 'with no build server left behind' $true ($publishArgs -contains '--disable-build-servers')
    $spaced = Get-ServerPublishArgumentList -ProjectPath 'C:\a b\s.csproj' -Version '1.2.3.4' -OutputDir 'C:\a b\out'
    Assert-SelfTestEqual 'paths with a space are quoted' '"C:\a b\s.csproj"|"C:\a b\out"' ($spaced[1] + '|' + $spaced[10])
    Assert-SelfTestEqual 'the two executables the release must stamp' 'OutlookAI.McpServer.exe,OutlookAI.ComHost.exe' ($ServerExecutables -join ',')
    $setupArgs = Get-RuntimeSetupPublishArgumentList -ProjectPath 'C:\b\source\McpServer\OutlookAI.RuntimeSetup\OutlookAI.RuntimeSetup.csproj' -Version '3.1.1.900' -OutputDir 'C:\b\source\publish\RuntimeSetup'
    Assert-SelfTestEqual 'the runtime helper is published, Release, for .NET Framework 4.8' 'publish|-c Release|-f net48' ('{0}|{1} {2}|{3} {4}' -f $setupArgs[0], $setupArgs[2], $setupArgs[3], $setupArgs[4], $setupArgs[5])
    Assert-SelfTestEqual 'with the release version' $true ($setupArgs -contains '-p:Version=3.1.1.900')
    Assert-SelfTestEqual 'into publish\RuntimeSetup, where Installer.iss runs it from' $true ($setupArgs -contains 'C:\b\source\publish\RuntimeSetup')
    Assert-SelfTestEqual 'with no runtime identifier - a .NET Framework executable has none' $false (($setupArgs -contains '-r') -or (($setupArgs -join ' ').Contains('--self-contained')))
    Assert-SelfTestEqual 'the executable Installer.iss runs' $true ([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Installer.iss')).Contains("{app}\RuntimeSetup\$RuntimeSetupExecutable"))
    Assert-SelfTestEqual 'the staged RegisterAI that matches the pin is accepted' $true ($null -eq (Get-RegisterAiMediaProblem -Exists $true -Path 'C:\m\RegisterAI.exe' -Sha256 $RegisterAiSha256 -Bytes $RegisterAiBytes))
    $missing = [string](Get-RegisterAiMediaProblem -Exists $false -Path 'C:\m\RegisterAI.exe' -Sha256 '' -Bytes 0)
    Assert-SelfTestEqual 'a RegisterAI that is not staged is refused, saying where it comes from' $true ($missing.Contains('NOT STAGED: C:\m\RegisterAI.exe') -and $missing.Contains($RegisterAiSource))
    Assert-SelfTestEqual 'one with another hash is refused, naming both' $true ([string](Get-RegisterAiMediaProblem -Exists $true -Path 'C:\m\RegisterAI.exe' -Sha256 ('0' * 64) -Bytes $RegisterAiBytes)).Contains($RegisterAiSha256)
    Assert-SelfTestEqual 'and one of another length' $true ([string](Get-RegisterAiMediaProblem -Exists $true -Path 'C:\m\RegisterAI.exe' -Sha256 $RegisterAiSha256 -Bytes 1)).Contains('not the pinned file')
    Assert-SelfTestEqual 'the pin is a SHA-256 and the source names its version' $true (($RegisterAiSha256 -match '^[0-9A-F]{64}$') -and $RegisterAiSource.Contains("/v$RegisterAiVersion/"))

    Write-Host ''
    Write-Host '== the licence notices of the payload (Q218 (a)) =='
    $noticesSample = "notices`n  McpServer\Lib.dll     Lib 1.0     MIT`n  setup.exe     Visual Studio`n"
    Assert-SelfTestEqual 'a bundled file the notices name on a line of its own passes' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('McpServer\Lib.dll', 'setup.exe') -NoticesText $noticesSample).Count
    Assert-SelfTestEqual 'one they do not name is reported by its place' 'McpServer\Other.dll' (@(Get-UnnoticedPayloadFiles -RelativePaths @('McpServer\Other.dll') -NoticesText $noticesSample) -join ',')
    Assert-SelfTestEqual 'the same file name in another folder is not enough' 'Lib.dll' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Lib.dll') -NoticesText $noticesSample) -join ',')
    Assert-SelfTestEqual 'a name in passing, not on a line of its own, is not enough' 'Mentioned.dll' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Mentioned.dll') -NoticesText 'as Mentioned.dll says') -join ',')
    Assert-SelfTestEqual 'OutlookAI''s own files need no notice' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('OutlookAI.dll', 'McpServer\OutlookAI.Core.dll', 'RuntimeSetup\OutlookAI.RuntimeSetup.exe') -NoticesText '').Count
    Assert-SelfTestEqual 'nor does a file that is no program' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('McpServer\appsettings.json', 'OutlookAI.vsto', 'OutlookAI.dll.manifest') -NoticesText '').Count
    $deployNotices = "notices`n  Application Files\OutlookAI_<version>\Lib.dll.deploy     Lib 1.0     MIT`n"
    Assert-SelfTestEqual 'a deployment copy is named in the folder the list calls OutlookAI_<version>' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy') -NoticesText $deployNotices).Count
    Assert-SelfTestEqual 'one the list does not name is reported in the form the list would give it' 'Application Files\OutlookAI_<version>\Other.dll.deploy' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\Other.dll.deploy') -NoticesText $deployNotices) -join ',')
    Assert-SelfTestEqual 'the file itself does not cover its deployment copy' 'Application Files\OutlookAI_<version>\Lib.dll.deploy' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy') -NoticesText "notices`n  Lib.dll     Lib 1.0     MIT`n") -join ',')
    Assert-SelfTestEqual 'OutlookAI''s own deployment copies need no notice' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\OutlookAI.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\OutlookAI.Core.dll.deploy') -NoticesText '').Count
    $realNotices = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'THIRD-PARTY-NOTICES.txt'))
    Assert-SelfTestEqual 'the repository''s notices name the files every add-in payload carries' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('setup.exe', 'System.Reflection.DispatchProxy.dll', 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll', 'Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll', 'Application Files\OutlookAI_3_1_1_900\System.Reflection.DispatchProxy.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\Microsoft.Office.Tools.Common.v4.0.Utilities.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll.deploy') -NoticesText $realNotices).Count
    Assert-SelfTestEqual 'and RegisterAI at the release this script pins, in the list and in the text under it' 'True|True' ('{0}|{1}' -f [regex]::IsMatch($realNotices, ('(?m)^  RegisterAI\\RegisterAI\.exe +RegisterAI ' + [regex]::Escape($RegisterAiVersion) + ' ')), $realNotices.Contains("release $RegisterAiVersion of"))
    Assert-SelfTestEqual 'an installer that puts the notices in OutlookAI''s folder is held to them' $true (Test-InstallerCarriesNotices -InstallerText "[Files]`nSource: `"THIRD-PARTY-NOTICES.txt`"; DestDir: `"{app}`"; Flags: ignoreversion`n")
    Assert-SelfTestEqual 'one from before Q218 (a), which does not, is not' $false (Test-InstallerCarriesNotices -InstallerText "[Files]`nSource: `"publish\*`"; DestDir: `"{app}`"`n")
    Assert-SelfTestEqual 'nor is one whose line for them is commented out' $false (Test-InstallerCarriesNotices -InstallerText "[Files]`n; Source: `"THIRD-PARTY-NOTICES.txt`"; DestDir: `"{app}`"`n")
    Assert-SelfTestEqual 'the repository''s Installer.iss puts them there' $true (Test-InstallerCarriesNotices -InstallerText ([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Installer.iss'))))

    Write-Host ''
    Write-Host '== the packages'' own notices, copied as they ship (Q218 (a)) =='
    Assert-SelfTestEqual 'a package''s THIRD-PARTY-NOTICES.TXT is its notice file, in any case' 'True|True|True' ('{0}|{1}|{2}' -f (Test-PackageNoticeFileName 'THIRD-PARTY-NOTICES.TXT'), (Test-PackageNoticeFileName 'ThirdPartyNotices.txt'), (Test-PackageNoticeFileName 'third-party-notices.md'))
    Assert-SelfTestEqual 'its licence is not, nor a name that only starts so' 'False|False' ('{0}|{1}' -f (Test-PackageNoticeFileName 'LICENSE.TXT'), (Test-PackageNoticeFileName 'THIRD-PARTY-NOTICES.TXT.bak'))
    Assert-SelfTestEqual 'a package built from a GitHub tree is named after the tree and its commit' 'dotnet-dotnet-297acf9.txt' (Get-NoticeCopyName -PackageId 'Microsoft.Extensions.Hosting' -Version '11.0.0' -RepositoryUrl 'https://github.com/dotnet/dotnet' -Commit '297acf930fb0f5c07fd4e51d78e521b4ad2e5d1f')
    Assert-SelfTestEqual 'a .git ending and a capital commit change nothing' 'dotnet-runtime-abcdef1.txt' (Get-NoticeCopyName -PackageId 'X' -Version '1.0.0' -RepositoryUrl 'https://github.com/dotnet/runtime.git' -Commit 'ABCDEF1234567')
    Assert-SelfTestEqual 'one that names no tree is named after itself' 'System.Reflection.DispatchProxy-4.7.1.txt' (Get-NoticeCopyName -PackageId 'System.Reflection.DispatchProxy' -Version '4.7.1' -RepositoryUrl '' -Commit '')
    Assert-SelfTestEqual 'and so is one that names a tree but no commit' 'Lib-1.0.0.txt' (Get-NoticeCopyName -PackageId 'Lib' -Version '1.0.0' -RepositoryUrl 'https://github.com/o/lib' -Commit '')
    $recordJson = '{"targets":{"net11.0-windows/win-x64":{"Lib/1.0.0":{"type":"package","runtime":{"lib/net11.0/Lib.dll":{}}},"Native/2.0.0":{"type":"package","runtimeTargets":{"runtimes/win/lib/net11.0/Native.dll":{"assetType":"runtime"}}},"Unused/3.0.0":{"type":"package","runtime":{"lib/net11.0/Unused.dll":{}}},"OutlookAI.Core/1.0.0":{"type":"project","runtime":{"bin/placeholder/OutlookAI.Core.dll":{}}}}},"libraries":{},"packageFolders":{}}'
    $record = $recordJson | ConvertFrom-Json
    Assert-SelfTestEqual 'the packages that provide the payload''s files, from a runtime and a runtime-target asset' 'Lib/1.0.0|Native/2.0.0' ((Get-ProvidingPackages -AssetsRecords @($record) -FileNames @('lib.DLL', 'Native.dll', 'setup.exe')) -join '|')
    Assert-SelfTestEqual 'a project is no package, and a file no package provides gives none' 0 @(Get-ProvidingPackages -AssetsRecords @($record) -FileNames @('OutlookAI.Core.dll', 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll')).Count
    $samePlan = Get-NoticeCopyPlan -Notices @(
        [pscustomobject]@{ Package = 'B 1.0.0'; Source = 'b'; Name = 'o-r-1234567.txt'; Hash = 'H1' },
        [pscustomobject]@{ Package = 'A 1.0.0'; Source = 'a'; Name = 'o-r-1234567.txt'; Hash = 'H1' },
        [pscustomobject]@{ Package = 'C 2.0.0'; Source = 'c'; Name = 'C-2.0.0.txt'; Hash = 'H2' })
    Assert-SelfTestEqual 'one copy of each distinct file, with every package that carries it' 'C-2.0.0.txt:C 2.0.0|o-r-1234567.txt:A 1.0.0,B 1.0.0' (@($samePlan.Copies | ForEach-Object { $_.Name + ':' + ($_.Packages -join ',') }) -join '|')
    Assert-SelfTestEqual 'and no problem' 0 $samePlan.Problems.Count
    $clashPlan = Get-NoticeCopyPlan -Notices @(
        [pscustomobject]@{ Package = 'A 1.0.0'; Source = 'a'; Name = 'o-r-1234567.txt'; Hash = 'H1' },
        [pscustomobject]@{ Package = 'B 1.0.0'; Source = 'b'; Name = 'o-r-1234567.txt'; Hash = 'H9' })
    Assert-SelfTestEqual 'two different files under one name are a problem, not an overwrite' 1 $clashPlan.Problems.Count
    Assert-SelfTestEqual 'nothing to copy gives nothing' 0 (Get-NoticeCopyPlan -Notices @()).Copies.Count
    Assert-SelfTestEqual 'a copied notice the list does not name is reported' 'package-notices\o-r-1234567.txt' (@(Get-UnnoticedPayloadFiles -RelativePaths @('package-notices\o-r-1234567.txt') -NoticesText $noticesSample) -join ',')
    Assert-SelfTestEqual 'one it names passes' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('package-notices\o-r-1234567.txt') -NoticesText "notices`n  package-notices\o-r-1234567.txt     A 1.0.0`n").Count
    Write-Host ''
    Write-Host '== the notices name the version the installer carries (2026-12-28) =='
    $versionNotices = "notices`n  McpServer\Lib.dll     Lib 1.0.0     MIT`n  McpServer\Lib.Core.dll     Lib.Core 1.0.0     MIT`n  setup.exe     Visual Studio     Microsoft's`n  Application Files\OutlookAI_<version>\Lib.dll.deploy     Lib 1.0.0     MIT`n`nLib and Lib.Core 1.0.0 - MIT`n"
    $carried = [ordered]@{ 'McpServer\Lib.dll' = @('Lib 1.0.0'); 'McpServer\Lib.Core.dll' = @('Lib.Core 1.0.0'); 'setup.exe' = @('Visual Studio'); 'Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy' = @('Lib 1.0.0') }
    Assert-SelfTestEqual 'a list that names each file''s package and version passes' 0 @(Get-WrongNotices -Origins $carried -NoticesText $versionNotices).Count
    $newer = [ordered]@{ 'McpServer\Lib.dll' = @('Lib 1.1.0'); 'Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy' = @('Lib 1.1.0') }
    Assert-SelfTestEqual 'a newer version than the list names stops the build, by the file and both versions' @(
        'McpServer\Lib.dll is from Lib 1.1.0, and the list says Lib 1.0.0',
        'Application Files\OutlookAI_<version>\Lib.dll.deploy is from Lib 1.1.0, and the list says Lib 1.0.0') @(Get-WrongNotices -Origins $newer -NoticesText $versionNotices)
    Assert-SelfTestEqual 'and so does the heading over a licence that names the old one' @(
        'McpServer\Lib.Core.dll is from Lib.Core 1.1.0, and the list says Lib.Core 1.0.0',
        'line 7 names Lib.Core 1.0.0, and the installer carries Lib.Core 1.1.0') @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Lib.Core.dll' = @('Lib.Core 1.1.0') }) -NoticesText $versionNotices)
    Assert-SelfTestEqual 'a file that comes from another package now is one too' 'setup.exe is from Lib 1.0.0, and the list says Visual Studio' (@(Get-WrongNotices -Origins ([ordered]@{ 'setup.exe' = @('Lib 1.0.0') }) -NoticesText $versionNotices) -join '|')
    Assert-SelfTestEqual 'where two packages provide the name and neither has the bytes, either passes' 0 @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Lib.dll' = @('Lib 0.9.0', 'Lib 1.0.0') }) -NoticesText $versionNotices).Count
    Assert-SelfTestEqual 'a file the list does not name at all is the other check''s' 0 @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Other.dll' = @('Other 1.0.0') }) -NoticesText $versionNotices).Count
    Assert-SelfTestEqual 'the repository''s notices name RegisterAI at the pinned version, and refuse it at another' '0|1' ('{0}|{1}' -f @(Get-WrongNotices -Origins ([ordered]@{ 'RegisterAI\RegisterAI.exe' = @("RegisterAI $RegisterAiVersion") }) -NoticesText $realNotices).Count, @(Get-WrongNotices -Origins ([ordered]@{ 'RegisterAI\RegisterAI.exe' = @('RegisterAI 99.0.0') }) -NoticesText $realNotices).Count)

    # Real files, in a scratch directory under %TEMP% that is removed afterwards: the one place these
    # cases touch a disk, because what is pinned is reading a package folder and its .nuspec.
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-notices-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        $cache = Join-Path $scratch 'packages'
        foreach ($pkg in @(@('lib', '1.0.0', '<repository type="git" url="https://github.com/o/lib" commit="1234567890abcdef" />', 'notices of Lib'), @('native', '2.0.0', '', 'notices of Native'), @('plain', '3.0.0', '', ''))) {
            $folder = Join-Path $cache (Join-Path $pkg[0] $pkg[1])
            New-Item -ItemType Directory -Force -Path $folder | Out-Null
            [System.IO.File]::WriteAllText((Join-Path $folder ($pkg[0] + '.nuspec')), ('<?xml version="1.0"?><package xmlns="http://schemas.microsoft.com/packaging/2013/05/nuspec.xsd"><metadata><id>{0}</id>{1}</metadata></package>' -f $pkg[0], $pkg[2]))
            if ($pkg[3]) { [System.IO.File]::WriteAllText((Join-Path $folder 'THIRD-PARTY-NOTICES.TXT'), $pkg[3]) }
            [System.IO.File]::WriteAllText((Join-Path $folder 'LICENSE.TXT'), 'licence')
        }
        $diskJson = '{"targets":{"net48":{"Lib/1.0.0":{"type":"package","runtime":{"lib/net48/Lib.dll":{}}},"Native/2.0.0":{"type":"package","runtime":{"lib/net48/Native.dll":{}}},"Plain/3.0.0":{"type":"package","runtime":{"lib/net48/Plain.dll":{}}}}},"libraries":{"Lib/1.0.0":{"type":"package","path":"lib/1.0.0"},"Native/2.0.0":{"type":"package","path":"native/2.0.0"},"Plain/3.0.0":{"type":"package","path":"plain/3.0.0"}},"packageFolders":{"' + $cache.Replace('\', '\\') + '\\":{}}}'
        $found = @(Get-PackageNotices -AssetsRecords @($diskJson | ConvertFrom-Json) -FileNames @('Lib.dll', 'Native.dll', 'Plain.dll'))
        Assert-SelfTestEqual 'the notice files found in the package cache, each named by its tree or its package' 'Lib 1.0.0=o-lib-1234567.txt|Native 2.0.0=Native-2.0.0.txt' (@($found | Sort-Object Package | ForEach-Object { $_.Package + '=' + $_.Name }) -join '|')
        Assert-SelfTestEqual 'each read from its own package folder, with its hash' 'True|True' ('{0}|{1}' -f ($found[0].Source -eq (Join-Path $cache 'lib\1.0.0\THIRD-PARTY-NOTICES.TXT')), ($found[0].Hash -match '^[0-9A-F]{64}$'))
        $thrown = ''
        try { Get-PackageNotices -AssetsRecords @($diskJson.Replace('"path":"plain/3.0.0"', '"path":"gone/3.0.0"') | ConvertFrom-Json) -FileNames @('Plain.dll') | Out-Null } catch { $thrown = $_.Exception.Message }
        Assert-SelfTestEqual 'a package whose folder is gone from the cache stops the build' $true ($thrown.Contains('Plain/3.0.0'))
        # Two versions of one package beside each other, as two projects of one build may restore them.
        $payload = New-Item -ItemType Directory -Force -Path (Join-Path $scratch 'payload')
        foreach ($v in '1.0.0', '1.1.0') {
            $lib = New-Item -ItemType Directory -Force -Path (Join-Path $cache "lib\$v\lib\net48")
            [System.IO.File]::WriteAllText((Join-Path $lib.FullName 'Lib.dll'), "Lib $v")
        }
        foreach ($f in @(@('Lib.dll', 'Lib 1.1.0'), @('Lib.dll.deploy', 'Lib 1.0.0'), @('setup.exe', 'x'))) { [System.IO.File]::WriteAllText((Join-Path $payload.FullName $f[0]), $f[1]) }
        New-Item -ItemType Directory -Force -Path (Join-Path $payload.FullName 'changed') | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $payload.FullName 'changed\Lib.dll'), 'neither')
        $two = $diskJson.Replace('"net48":{', '"net48":{"Lib/1.1.0":{"type":"package","runtime":{"lib/net48/Lib.dll":{}}},').Replace('"libraries":{', '"libraries":{"Lib/1.1.0":{"type":"package","path":"lib/1.1.0"},') | ConvertFrom-Json
        $names = Get-ProvidedFiles -AssetsRecords @($two) -FileNames @('Lib.dll', 'setup.exe')
        $originOf = { param([string] $f) @(Get-PayloadFileOrigins -AssetsRecords @($two) -Provided $names -Path (Join-Path $payload.FullName $f)) -join ' or ' }
        Assert-SelfTestEqual 'a file is of the version whose bytes it has, and so is its deployment copy' 'Lib 1.1.0|Lib 1.0.0' ('{0}|{1}' -f (& $originOf 'Lib.dll'), (& $originOf 'Lib.dll.deploy'))
        Assert-SelfTestEqual 'with the bytes of neither it may be either' 'Lib 1.0.0 or Lib 1.1.0' (& $originOf 'changed\Lib.dll')
        Assert-SelfTestEqual 'and a file no package provides is Visual Studio''s' 'Visual Studio' (& $originOf 'setup.exe')
    }
    finally { if (Test-Path -LiteralPath $scratch) { Remove-Item -LiteralPath $scratch -Recurse -Force } }

    Write-Host ''
    Write-Host '== the output directory =='
    Assert-SelfTestEqual 'under .work is allowed' $false (Test-IsUnderGitWorkTreeButNotWork -Path 'C:\r\.work\testbed-addin-payload' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'elsewhere in the working tree is refused' $true (Test-IsUnderGitWorkTreeButNotWork -Path 'C:\r\Testbed\out' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'outside the working tree is allowed' $false (Test-IsUnderGitWorkTreeButNotWork -Path 'D:\payloads' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'an -OutDir with a comma is refused - MSBuild would split it' $true ([string](Get-MSBuildPathProblem 'C:\w\.work\testbed-addin-payload-A,B')).Contains("contains ','")
    Assert-SelfTestEqual 'and one with a semicolon' $true ([string](Get-MSBuildPathProblem 'C:\w\.work\a;b')).Contains("contains ';'")
    Assert-SelfTestEqual 'a path with both is refused naming both' $true ([string](Get-MSBuildPathProblem 'C:\a,b;c')).Contains("',' and ';'")
    Assert-SelfTestEqual 'a space is accepted - Format-MSBuildProperty quotes it' '' ([string](Get-MSBuildPathProblem 'C:\a b\.work\testbed-addin-payload'))

    Write-Host '== the toolchain refusal belongs to the VSTO check (this file''s own syntax tree) =='
    # edc9dfd inserted the release block between `if ($vstoTargets.Count -gt 0)` and its else, so the
    # else - the "no VSTO targets" refusal - became the release check's and refused EVERY testbed build.
    $ownAst = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref]$null, [ref]$null)
    $refusalIfs = @($ownAst.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.IfStatementAst] -and $null -ne $n.ElseClause -and
                $n.ElseClause.Extent.Text.Contains('vswhere found no VSTO build targets')
            }, $true))
    Assert-SelfTestEqual 'one if statement carries the no-VSTO-targets refusal in its else' 1 $refusalIfs.Count
    $refusalCondition = ''
    if ($refusalIfs.Count -eq 1) { $refusalCondition = $refusalIfs[0].Clauses[0].Item1.Extent.Text }
    Assert-SelfTestEqual 'and its condition is the VSTO targets count, not the release switch' '$vstoTargets.Count -gt 0' $refusalCondition

    Write-Host ''
    Write-Host ''
    Write-Host 'NOT COVERED HERE. Only a real build, and then a guest, can settle these:'
    Write-Host '  * that MSBuild on this machine honours Override="true" and the stand-ins actually run'
    Write-Host '  * that the host snapshot really is unchanged after a build'
    Write-Host '  * that SignFile accepts the throwaway certificate, and that it is gone afterwards'
    Write-Host '  * that the release key signs, and that the MCP server publishes with the release version'
    Write-Host '    - which Tools/Publish-Release.ps1''s dry run shows'
    Write-Host '  * that the installer this produces installs silently and the add-in LOADS on a guest'
    Write-Host '    - which is Testbed/guest/Install-OutlookAIAddIn.ps1''s job, not this script''s'

    return (Complete-SelfTest)
}

# =============================================================================================
# I/O
# =============================================================================================

# What is wrong with the staged RegisterAI, or $null when it is the pinned file (Q246). Pure, so -SelfTest
# holds the refusal's words: a missing file names where it comes from, a wrong one names both hashes.
function Get-RegisterAiMediaProblem {
    param([bool] $Exists, [string] $Path, [string] $Sha256, [long] $Bytes)
    if (-not $Exists) {
        return @"
NOT STAGED: $Path

This is a PRECONDITION, not an artefact - nothing here produces it and nothing here downloads it.
It is RegisterAI $RegisterAiVersion, the maintainer's own registrar, which setup, the add-in and OutlookAI
Settings run to keep the mail server registered in the AI apps on the PC (Q246). Get it from
    $RegisterAiSource
check it against the SHA256SUMS published beside it, put it there (or pass -RegisterAiPath), and
re-run. Testbed/MEDIA.md declares it.
"@
    }
    if ($Sha256 -ne $RegisterAiSha256 -or $Bytes -ne $RegisterAiBytes) {
        return @"
The staged RegisterAI is not the pinned file.

  expected  $RegisterAiSha256, $RegisterAiBytes bytes (RegisterAI $RegisterAiVersion)
  actual    $Sha256, $Bytes bytes
  file      $Path
"@
    }
    return $null
}

function Resolve-Iscc {
    if ($IsccPath) {
        if (-not (Test-Path -LiteralPath $IsccPath)) { throw "-IsccPath does not exist: $IsccPath" }
        return $IsccPath
    }
    $onPath = Get-Command iscc.exe -CommandType Application -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }
    foreach ($c in @(
            (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'),
            (Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6\ISCC.exe'),
            (Join-Path $env:ProgramFiles 'Inno Setup 6\ISCC.exe'))) {
        if (Test-Path -LiteralPath $c) { return $c }
    }
    throw @"
REFUSING TO BUILD: Inno Setup 6's ISCC.exe was not found (PATH, %LOCALAPPDATA%\Programs\Inno Setup 6,
Program Files). It compiles Installer.iss - the product's own installer, the one
every release is built with. Testbed/MEDIA.md says what to install.
Or pass -IsccPath.
"@
}

function Resolve-Dotnet {
    $onPath = @(Get-Command dotnet.exe -CommandType Application -ErrorAction SilentlyContinue)
    if ($onPath.Count -gt 0) { return $onPath[0].Source }
    $c = Join-Path $env:ProgramFiles 'dotnet\dotnet.exe'
    if (Test-Path -LiteralPath $c) { return $c }
    throw 'REFUSING TO BUILD THE RELEASE: dotnet.exe was not found (PATH, Program Files\dotnet). The release publishes the MCP server with the .NET 11 SDK.'
}

# Only ever called when guard 3 has already found the registration changed: puts back exactly
# what the snapshot recorded, and says so. Reversing our own side effect is strictly safer than
# leaving the maintainer's Outlook pointed at a build.
function Restore-AddinRegistration {
    param([string[]] $BeforeLines)
    # The key's OWN values only - not a subkey's, which Select-KeyLines also returns.
    $own = 'HKCU\' + $AddinRegistrationKey + '|'
    $mine = @($BeforeLines | Where-Object { $_ -and $_.StartsWith($own, [System.StringComparison]::OrdinalIgnoreCase) -and -not $_.EndsWith('|<key>') })
    $existedBefore = @(Select-KeyLines -Lines $BeforeLines -KeyPath $AddinRegistrationKey).Count -gt 0
    if (-not $existedBefore) {
        Say "  RESTORE: HKCU\$AddinRegistrationKey did not exist before the build - deleting it"
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($AddinRegistrationKey, $false)
        return
    }
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($AddinRegistrationKey)
    try {
        $wanted = @{}
        foreach ($line in $mine) {
            $afterPipe = $line.Substring($line.IndexOf('|') + 1)
            $name = $afterPipe.Substring(0, $afterPipe.IndexOf('='))
            $rest = $afterPipe.Substring($afterPipe.IndexOf('=') + 1)
            $kind = $rest.Substring(0, $rest.IndexOf(':'))
            $data = $rest.Substring($rest.IndexOf(':') + 1)
            $wanted[$name] = $true
            if ($kind -eq 'DWord') { $key.SetValue($name, [int]$data, [Microsoft.Win32.RegistryValueKind]::DWord) }
            else { $key.SetValue($name, $data, [Microsoft.Win32.RegistryValueKind]::String) }
            Say "  RESTORE: $name = $data"
        }
        foreach ($name in $key.GetValueNames()) {
            if (-not $wanted.ContainsKey($name)) { $key.DeleteValue($name, $false); Say "  RESTORE: removed $name, which the build added" }
        }
    }
    finally { $key.Close() }
}

# =============================================================================================
# MAIN
# =============================================================================================
if ($SelfTest -and ($CompareInstalledTargets -or $ReleaseSigningThumbprint)) { throw '-SelfTest runs alone.' }
if ($CompareInstalledTargets -and $ReleaseSigningThumbprint) { throw '-CompareInstalledTargets runs alone.' }
if ($SelfTest) { exit (Invoke-SelfTest) }
if ($CompareInstalledTargets) { exit (Invoke-InstalledTargetsComparison -ScriptName 'Testbed/host/Publish-AddInPayload.ps1') }

if (Test-IsTestbedGuestIdentity -ComputerName $env:COMPUTERNAME -UserName $env:USERNAME) {
    throw "REFUSING TO RUN on '$env:COMPUTERNAME' as '$env:USERNAME': this is a testbed guest's identity. This script builds on the HOST; the guest half is Testbed/guest/Install-OutlookAIAddIn.ps1."
}
if (-not (Test-FourPartVersion $Version)) { throw "-Version '$Version' is not a four-part version (each part 0-65535)." }

$Release = [bool]$ReleaseSigningThumbprint
$releaseCert = $null
if ($Release) {
    if (-not (Test-ThumbprintText $ReleaseSigningThumbprint)) { throw "-ReleaseSigningThumbprint '$ReleaseSigningThumbprint' is not a 40-character certificate thumbprint." }
    if ($Version -eq $DeveloperVersion) { throw "REFUSING: a release build carries its own -Version. $DeveloperVersion is what every developer build carries, and no updater would ever replace it." }
    $releaseCert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$ReleaseSigningThumbprint" -ErrorAction SilentlyContinue
    if (-not $releaseCert) { throw "REFUSING: the release certificate $ReleaseSigningThumbprint is not in Cert:\CurrentUser\My." }
    if (-not $releaseCert.HasPrivateKey) { throw "REFUSING: Cert:\CurrentUser\My\$ReleaseSigningThumbprint has no private key on this machine, so it cannot sign." }
}

if (-not $OutDir) { $OutDir = Join-Path $RepoRoot '.work\testbed-addin-payload' }
if (-not $VstoRuntimePath) { $VstoRuntimePath = Join-Path $RepoRoot '.work\media\vstor_redist.exe' }
if (-not $RegisterAiPath) { $RegisterAiPath = Join-Path $RepoRoot '.work\media\RegisterAI.exe' }
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
$outDirProblem = Get-MSBuildPathProblem $OutDir
if ($outDirProblem) { throw "REFUSING: $outDirProblem. Nothing was created, signed or built." }

$workTree = (@(Invoke-NativeCommand { & git -C $RepoRoot rev-parse --show-toplevel 2>$null }) | Out-String).Trim().Replace('/', '\')
if (Test-IsUnderGitWorkTreeButNotWork -Path $OutDir -WorkTreeRoot $workTree) {
    throw "REFUSING: -OutDir $OutDir is inside the git working tree $workTree but not under .work\. A build tree there is one 'git add .' away from being committed."
}

$env:MSBUILDDISABLENODEREUSE = '1'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'

$sourceZip = Join-Path $OutDir 'Source.zip'
$sourceDir = Join-Path $OutDir 'source'
$standInPath = Join-Path $OutDir 'NoHostWrite.targets'
$msbuildLog = Join-Path $OutDir 'msbuild.log'
$installerDir = Join-Path $OutDir 'installer'
$stageDir = Join-Path $OutDir 'stage'
$addinZip = Join-Path $OutDir 'AddIn.zip'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

# ---------------------------------------------------------------------------------------------
Say '== Toolchain =='
$msbuild = Resolve-MSBuild
$iscc = Resolve-Iscc
$vstoTargets = @(Find-InstalledVstoTargets)
$msbuildVersion = (@(Invoke-NativeCommand { & $msbuild -version -nologo 2>$null }) | Select-Object -Last 1)
Say "  MSBuild  $msbuild ($msbuildVersion)"
Say "  ISCC     $iscc"
if ($vstoTargets.Count -gt 0) { Say "  VSTO     $($vstoTargets[0])" }
else { throw 'REFUSING TO BUILD: vswhere found no VSTO build targets (OfficeTools\Microsoft.VisualStudio.Tools.Office.targets) in any Visual Studio with the Office workload.' }
# That refusal belongs to the VSTO targets and to nothing else. From edc9dfd until 2026-10-03 the
# release's dotnet lines sat between that if and its else, which bound the else to `if ($Release)`:
# every testbed build stopped here, "found no VSTO build targets", on a machine that has them, and a
# release build on a machine without them was never refused.
# -SelfTest pins the shape from this file's own syntax tree.
$dotnet = $null
if ($Release -or $WithServer) {
    $dotnet = Resolve-Dotnet
    Say "  dotnet   $dotnet"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Media: the VSTO runtime =='
if (-not (Test-Path -LiteralPath $VstoRuntimePath)) {
    throw @"
NOT STAGED: $VstoRuntimePath

This is a PRECONDITION, not an artefact - nothing here produces it and nothing here downloads it.
It is the Visual Studio 2010 Tools for Office runtime redistributable, the same file every
release compiles into its installer. Get it from
    $VstoRuntimeSource
put it there (or pass -VstoRuntimePath), and re-run. Testbed/MEDIA.md declares it.
"@
}
$vstoHash = (Get-FileHash -LiteralPath $VstoRuntimePath -Algorithm SHA256).Hash
$vstoLength = (Get-Item -LiteralPath $VstoRuntimePath).Length
if ($vstoHash -ne $VstoRuntimeSha256 -or $vstoLength -ne $VstoRuntimeBytes) {
    throw @"
The staged VSTO runtime is not the pinned file.

  expected  $VstoRuntimeSha256, $VstoRuntimeBytes bytes
  actual    $vstoHash, $vstoLength bytes
  file      $VstoRuntimePath

The pin is every release's: this script builds them (Tools/Publish-Release.ps1).
"@
}
$vstoSignature = Get-AuthenticodeSignature -LiteralPath $VstoRuntimePath
Say "  $VstoRuntimePath"
Say "  sha256 $vstoHash, $vstoLength bytes - MATCHES the pin"
Say "  signed $($vstoSignature.Status) by $($vstoSignature.SignerCertificate.Subject)"

if ($Release -or $WithServer) {
    Say ''
    Say '== Media: RegisterAI (Q246) =='
    $registerAiExists = Test-Path -LiteralPath $RegisterAiPath -PathType Leaf
    $registerAiHash = ''
    $registerAiLength = 0
    if ($registerAiExists) {
        $registerAiHash = (Get-FileHash -LiteralPath $RegisterAiPath -Algorithm SHA256).Hash
        $registerAiLength = (Get-Item -LiteralPath $RegisterAiPath).Length
    }
    $registerAiProblem = Get-RegisterAiMediaProblem -Exists $registerAiExists -Path $RegisterAiPath -Sha256 $registerAiHash -Bytes $registerAiLength
    if ($registerAiProblem) { throw $registerAiProblem }
    Say "  $RegisterAiPath"
    Say "  sha256 $registerAiHash, $registerAiLength bytes - MATCHES the pin (RegisterAI $RegisterAiVersion)"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Source, from a commit =='
$commit = (@(Invoke-NativeCommand { & git -C $RepoRoot rev-parse --verify "$Ref^{commit}" 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or -not (Test-CommitText $commit)) { throw "git could not resolve '$Ref' to a commit in $RepoRoot - $commit" }
$dirty = @(Invoke-NativeCommand { & git -C $RepoRoot status --porcelain })
if ($dirty.Count -gt 0) {
    Say "  NOTE the working tree has $($dirty.Count) uncommitted change(s). They are NOT in this build - it is"
    Say '       built from a commit on purpose. Commit first if the guest is meant to see them.'
}
foreach ($p in @($sourceZip, $sourceDir, $installerDir, $stageDir)) {
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force }
}
Invoke-NativeCommand { & git -C $RepoRoot archive --format=zip -o $sourceZip $commit }
if ($LASTEXITCODE -ne 0) { throw "git archive failed (exit $LASTEXITCODE)." }
# The framework's own zip rather than Expand-Archive and Compress-Archive, whose module a mixed
# PSModulePath (see OwnEditionModules.ps1, dot-sourced at the top) hands to the other edition -
# measured: 7's Archive 1.2.6 running inside 5.1. As Tools/Switch-AddInBuild.ps1 does.
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($sourceZip, $sourceDir)
Say "  $Ref = $commit"
if ($Release) {
    # The release workflow's "Stamp assembly version" - in the build tree only; the commit keeps 99.99.99.0.
    $assemblyInfo = Join-Path $sourceDir 'Properties\AssemblyInfo.cs'
    $infoBytes = [System.IO.File]::ReadAllBytes($assemblyInfo)
    $infoHasBom = ($infoBytes.Length -ge 3 -and $infoBytes[0] -eq 0xEF -and $infoBytes[1] -eq 0xBB -and $infoBytes[2] -eq 0xBF)
    $stampedInfo = Set-AssemblyInfoVersion -Text ([System.IO.File]::ReadAllText($assemblyInfo)) -Version $Version
    if ($null -eq $stampedInfo) { throw "Properties/AssemblyInfo.cs at $commit has no AssemblyVersion or no AssemblyFileVersion to stamp." }
    [System.IO.File]::WriteAllText($assemblyInfo, $stampedInfo, (New-Object System.Text.UTF8Encoding($infoHasBom)))
    Say "  Properties/AssemblyInfo.cs stamped $Version in the build tree"
}

$project = Join-Path $sourceDir 'OutlookAI.csproj'
if (-not (Test-Path -LiteralPath $project)) { throw "The archive has no OutlookAI.csproj at its root - $sourceDir" }
$addinSources = @(Get-ChildItem -LiteralPath $sourceDir -Filter '*.cs' -File | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }) +
    @(foreach ($d in @('Services', 'TaskPane')) { Get-ChildItem -LiteralPath (Join-Path $sourceDir $d) -Filter '*.cs' -File -ErrorAction SilentlyContinue | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw } })
$regions = Find-FormRegionDeclarations -SourceTexts $addinSources
if ($regions.Count -gt 0) {
    throw "REFUSING TO BUILD: this commit declares an Outlook form region ($($regions -join ', ')). The RegisterFormRegions stand-in would then drop it from the add-in manifest, and the guest would test a different add-in than the one released. Teach this script about form regions first."
}

Copy-Item -LiteralPath $VstoRuntimePath -Destination (New-Item -ItemType Directory -Force -Path (Join-Path $sourceDir 'Redist')).FullName -Force

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Guard 3, before: snapshotting the host =='
$before = Get-HostSnapshot
Say "  $(@($before).Count) line(s) across $($WatchedRegistry.Count) HKCU key(s) and $($WatchedCertStores.Count) certificate store(s)"

Set-Content -LiteralPath $standInPath -Value (Get-NoHostWriteTargets -WrittenBy 'Testbed/host/Publish-AddInPayload.ps1') -Encoding UTF8

$cert = $null
$thumb = $null
$built = $false
$buildProblems = @()
$signingKeyXml = $null
try {
    Say ''
    if ($Release) {
        Say '== The release signing certificate - already here; nothing is created and nothing deleted =='
        $cert = $releaseCert
        $thumb = [string]$cert.Thumbprint
        Say "  Cert:\CurrentUser\My\$thumb  $($cert.Subject), valid until $($cert.NotAfter.ToString('yyyy-MM-dd'))"
    }
    else {
        Say '== A throwaway signing certificate, for this build only =='
        $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $ThrowawaySubject `
            -FriendlyName "OutlookAI testbed build $commit - throwaway, deleted after signing" `
            -CertStoreLocation 'Cert:\CurrentUser\My' -NotAfter (Get-Date).AddYears(10)
        $thumb = [string]$cert.Thumbprint
        Say "  Cert:\CurrentUser\My\$thumb"
    }

    # A release stamps its version into OutlookAI.Core.dll as well (THE RELEASE BUILD, above).
    $coreVersion = $null
    if ($Release) { $coreVersion = $Version }
    $msbuildArgs = Get-MSBuildArgumentList -ProjectPath $project -Thumbprint $thumb -StandInTargets $standInPath `
        -ApplicationVersion $Version -FileLog $msbuildLog -AssemblyVersion $coreVersion

    Say ''
    Say '== Guard 1, proven before anything runs: MSBuild evaluates the chain =='
    # The same global properties, evaluated only: no target executes and nothing is restored.
    $evalArgs = Get-MSBuildEvaluationArgumentList -BuildArguments $msbuildArgs
    $eval = Invoke-Logged -FilePath $msbuild -ArgumentList $evalArgs -LogStem (Join-Path $OutDir 'msbuild-evaluate') -TimeoutMinutes 5 -WorkingDirectory $sourceDir
    $evaluated = ''
    if (Test-Path -LiteralPath $eval.Out) { $evaluated = (Get-Content -LiteralPath $eval.Out -Raw) }
    $chainProblems = @()
    if ($eval.ExitCode -ne 0) { $chainProblems += "MSBuild could not evaluate the project (exit $($eval.ExitCode)); see $($eval.Out)" }
    else { $chainProblems += @(Test-EvaluatedPrepareForRun $evaluated) }
    if ($chainProblems.Count -gt 0) {
        Show-LogTail $eval.Out 20
        throw ('REFUSING TO BUILD: ' + ($chainProblems -join ' '))
    }
    Say "  PrepareForRunDependsOn = $(($evaluated -replace '\s', ''))"

    Say ''
    Say '== Build (the release''s "Build and Publish", with guards 1 and 2) =='
    Say "  msbuild $($msbuildArgs -join ' ')"
    $build = Invoke-Logged -FilePath $msbuild -ArgumentList $msbuildArgs -LogStem (Join-Path $OutDir 'msbuild-console') -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $sourceDir
    if ($build.TimedOut -or $build.ExitCode -ne 0) {
        Show-LogTail $build.Out 40
        $buildProblems += "MSBuild exited $($build.ExitCode) (timed out: $($build.TimedOut)). Full log: $msbuildLog"
    }
    else {
        $logText = ''
        if (Test-Path -LiteralPath $msbuildLog) { $logText = Get-Content -LiteralPath $msbuildLog -Raw }
        $sentinels = Test-StandInSentinels -LogText $logText
        foreach ($n in $sentinels.Notes) { Say "  NOTE $n" }
        if (-not $sentinels.Ok) { $buildProblems += $sentinels.Problems }
        else { Say '  both scheduled stand-ins logged; the registration target was not scheduled' }

        # The release workflow's "Flatten VSTO payload next to the manifest (|vstolocal)", line for line.
        $publish = Join-Path $sourceDir 'publish'
        $appFiles = Join-Path $publish 'Application Files'
        $verDirs = @(Get-ChildItem -LiteralPath $appFiles -Directory -ErrorAction SilentlyContinue)
        if ($verDirs.Count -ne 1) { $buildProblems += "Expected exactly one versioned folder under $appFiles, found $($verDirs.Count)." }
        else {
            Get-ChildItem -LiteralPath $verDirs[0].FullName -File | Where-Object { $_.Name -ne 'OutlookAI.vsto' } | ForEach-Object {
                Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $publish ($_.Name -replace '\.deploy$', '')) -Force
            }
            foreach ($required in @('OutlookAI.vsto', 'OutlookAI.dll.manifest', 'OutlookAI.dll')) {
                if (-not (Test-Path -LiteralPath (Join-Path $publish $required))) { $buildProblems += "Missing after flatten: publish\$required" }
            }
            # The release workflow's check: the assembly next to the manifest is the one the registration
            # loads, so any version but the release's is a dead add-in.
            if ($Release -and (Test-Path -LiteralPath (Join-Path $publish 'OutlookAI.dll'))) {
                $dllVersion = (Get-Item -LiteralPath (Join-Path $publish 'OutlookAI.dll')).VersionInfo.FileVersion
                if ($dllVersion -ne $Version) { $buildProblems += "The flattened OutlookAI.dll is $dllVersion, not $Version." }
                else { Say "  publish\OutlookAI.dll carries $dllVersion" }
            }
            # And the Core beside it, which a commit from before Q167 does not have.
            if ($Release -and (Test-Path -LiteralPath (Join-Path $publish 'OutlookAI.Core.dll'))) {
                $coreDllVersion = (Get-Item -LiteralPath (Join-Path $publish 'OutlookAI.Core.dll')).VersionInfo.FileVersion
                if ($coreDllVersion -ne $Version) { $buildProblems += "The flattened OutlookAI.Core.dll is $coreDllVersion, not $Version - the release's Version did not reach Core's build." }
                else { Say "  publish\OutlookAI.Core.dll carries $coreDllVersion" }
            }
            # The PUBLIC half only, DER - what the release workflow's Export-Certificate -Type CERT wrote. The
            # installer imports it into the guest user's TrustedPublisher store, as it does for users.
            [System.IO.File]::WriteAllBytes((Join-Path $publish 'OutlookAI.cer'),
                $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
            $signingKeyXml = Get-ManifestSigningKeyXml -ManifestXml (Get-Content -LiteralPath (Join-Path $publish 'OutlookAI.vsto') -Raw)
            $built = ($buildProblems.Count -eq 0)
        }
    }
}
finally {
    # Never the release key: it was here before the build and stays.
    if ($thumb -and -not $Release) { Remove-ThrowawayCertificate -Thumbprint $thumb -Subject $ThrowawaySubject }
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Guard 3, after: nothing of this build may remain on the host =='
$after = Get-HostSnapshot
$modulus = $null
if ($signingKeyXml) { $modulus = [regex]::Match($signingKeyXml, '<Modulus>([^<]+)</Modulus>').Groups[1].Value }
$footprints = @(Find-HostTraces -Before $before -After $after -BuildDirectory $OutDir -Thumbprint $thumb -ModulusBase64 $modulus -KeyExistedBefore:$Release)
$regBefore = @(Select-KeyLines -Lines $before -KeyPath $AddinRegistrationKey)
$regAfter = @(Select-KeyLines -Lines $after -KeyPath $AddinRegistrationKey)
$regDiff = Compare-HostSnapshot -Before $regBefore -After $regAfter
$allDiff = Compare-HostSnapshot -Before $before -After $after
$hostFailures = @()
if ($footprints.Count -gt 0) {
    $hostFailures += 'traces of this build are on the host:'
    $hostFailures += @($footprints | ForEach-Object { '    ' + $_ })
}
if (-not $regDiff.Same) {
    $hostFailures += "the OutlookAI add-in registration CHANGED during the build (HKCU\$AddinRegistrationKey):"
    $hostFailures += @($regDiff.Removed | ForEach-Object { '    was: ' + $_ })
    $hostFailures += @($regDiff.Added | ForEach-Object { '    now: ' + $_ })
    Restore-AddinRegistration -BeforeLines $before
}
if ($hostFailures.Count -gt 0) {
    foreach ($l in $hostFailures) { Say "  FAIL $l" }
    throw 'REFUSING TO STAGE: the host was touched by the build (above). Nothing was packaged.'
}
if (-not $allDiff.Same) {
    Say '  WARN something else under the watched keys changed while the build ran. Nothing of this build is in'
    Say '       it, so the likeliest writer is the maintainer''s own Outlook; read it anyway:'
    foreach ($l in $allDiff.Removed) { Say "         - $l" }
    foreach ($l in $allDiff.Added) { Say "         + $l" }
}
else {
    Say "  UNCHANGED: $(@($after).Count) line(s), identical before and after"
}
if (-not $built) {
    foreach ($p in $buildProblems) { Say "  FAIL $p" }
    throw 'The build did not produce a usable add-in (above). The host is untouched; nothing was packaged.'
}

# ---------------------------------------------------------------------------------------------
if ($Release -or $WithServer) {
    Say ''
    Say '== MCP server (the release''s "Publish MCP server", into the same tree) =='
    $serverOut = Join-Path $sourceDir 'publish\McpServer'
    $serverProject = Join-Path $sourceDir 'McpServer\OutlookAI.McpServer\OutlookAI.McpServer.csproj'
    $publishArgs = Get-ServerPublishArgumentList -ProjectPath $serverProject -Version $Version -OutputDir $serverOut
    Say "  dotnet $($publishArgs -join ' ')"
    $serverPublish = Invoke-Logged -FilePath $dotnet -ArgumentList $publishArgs -LogStem (Join-Path $OutDir 'dotnet-publish') -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $sourceDir
    if ($serverPublish.TimedOut -or $serverPublish.ExitCode -ne 0) {
        Show-LogTail $serverPublish.Out 40
        throw "dotnet publish of the MCP server exited $($serverPublish.ExitCode) (timed out: $($serverPublish.TimedOut))."
    }
    # Both executables: the COM host rides in by ProjectReference, and nothing else would notice
    # one that went missing or unstamped - the installer's mail tools would fail on their first call.
    foreach ($name in $ServerExecutables) {
        $exe = Join-Path $serverOut $name
        if (-not (Test-Path -LiteralPath $exe)) { throw "$name is missing from the MCP server publish output." }
        $stamped = (Get-Item -LiteralPath $exe).VersionInfo.FileVersion
        if ($stamped -ne $Version) { throw "$name is stamped $stamped, not $Version." }
        Say "  $name $stamped"
    }

    # The helper Installer.iss runs to set up the server's private .NET runtime (Q172).
    $setupOut = Join-Path $sourceDir 'publish\RuntimeSetup'
    $setupProject = Join-Path $sourceDir 'McpServer\OutlookAI.RuntimeSetup\OutlookAI.RuntimeSetup.csproj'
    $setupArgs = Get-RuntimeSetupPublishArgumentList -ProjectPath $setupProject -Version $Version -OutputDir $setupOut
    Say "  dotnet $($setupArgs -join ' ')"
    $setupPublish = Invoke-Logged -FilePath $dotnet -ArgumentList $setupArgs -LogStem (Join-Path $OutDir 'dotnet-publish-runtimesetup') -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $sourceDir
    if ($setupPublish.TimedOut -or $setupPublish.ExitCode -ne 0) {
        Show-LogTail $setupPublish.Out 40
        throw "dotnet publish of the runtime helper exited $($setupPublish.ExitCode) (timed out: $($setupPublish.TimedOut))."
    }
    $setupExe = Join-Path $setupOut $RuntimeSetupExecutable
    if (-not (Test-Path -LiteralPath $setupExe)) { throw "$RuntimeSetupExecutable is missing from the runtime helper's publish output." }
    $setupStamped = (Get-Item -LiteralPath $setupExe).VersionInfo.FileVersion
    if ($setupStamped -ne $Version) { throw "$RuntimeSetupExecutable is stamped $setupStamped, not $Version." }
    Say "  $RuntimeSetupExecutable $setupStamped"

    # RegisterAI, which that helper runs (Q246): the staged file, checked again once copied.
    $registerAiOut = New-Item -ItemType Directory -Force -Path (Join-Path $sourceDir ('publish\' + $RegisterAiPublishFolder))
    $registerAiCopy = Join-Path $registerAiOut.FullName $RegisterAiFileName
    Copy-Item -LiteralPath $RegisterAiPath -Destination $registerAiCopy -Force
    if ((Get-FileHash -LiteralPath $registerAiCopy -Algorithm SHA256).Hash -ne $RegisterAiSha256) { throw "The copy of RegisterAI at $registerAiCopy does not hash to the pin." }
    Say "  $RegisterAiPublishFolder\$RegisterAiFileName $RegisterAiVersion"
    $payloadMb = [math]::Round((Get-ChildItem -LiteralPath (Join-Path $sourceDir 'publish') -Recurse -File | Measure-Object Length -Sum).Sum / 1MB, 2)
    Say "  total uncompressed payload $payloadMb MB"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Licence notices: every program file of another maker is named in THIRD-PARTY-NOTICES.txt (Q218 (a)) =='
$noticesPath = Join-Path $sourceDir 'THIRD-PARTY-NOTICES.txt'
$carriesNotices = (Test-InstallerCarriesNotices -InstallerText ([System.IO.File]::ReadAllText((Join-Path $sourceDir 'Installer.iss')))) -and (Test-Path -LiteralPath $noticesPath)
if (-not $carriesNotices) {
    if ($Release) { throw "REFUSING TO BUILD: the installer of $commit does not put THIRD-PARTY-NOTICES.txt in OutlookAI's folder, and a release carries it (Q218 (a))." }
    Say "  SKIPPED: the installer of $commit does not carry THIRD-PARTY-NOTICES.txt - a commit from before Q218 (a)"
}
else {
    $publishRoot = Join-Path $sourceDir 'publish'
    # The packages' own notices (Q218 (a)): each distinct one, byte for byte, from the package cache
    # this build restored from - found through the restore records the builds above left.
    $assetsRecords = @(Get-ChildItem -LiteralPath $sourceDir -Recurse -File -Filter 'project.assets.json' |
        Where-Object { -not $_.FullName.StartsWith($publishRoot + '\', [System.StringComparison]::OrdinalIgnoreCase) } |
        ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) | ConvertFrom-Json })
    $programNames = @(Get-ChildItem -LiteralPath $publishRoot -Recurse -File | Where-Object { Test-ForeignProgramFile -RelativePath $_.Name } |
        ForEach-Object { $_.Name -replace '\.deploy$', '' } | Sort-Object -Unique)
    $plan = Get-NoticeCopyPlan -Notices @(Get-PackageNotices -AssetsRecords $assetsRecords -FileNames $programNames)
    if ($plan.Problems.Count -gt 0) { throw ('REFUSING TO BUILD: ' + ($plan.Problems -join '; ') + ' (Q218 (a)).') }
    $noticesOut = Join-Path $publishRoot $PackageNoticesFolder
    foreach ($c in $plan.Copies) {
        New-Item -ItemType Directory -Force -Path $noticesOut | Out-Null
        $copy = Join-Path $noticesOut $c.Name
        Copy-Item -LiteralPath $c.Source -Destination $copy -Force
        if ((Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash -ne $c.Hash) { throw "The copy of $($c.Source) at $copy is not the package's file." }
        Say ('  {0}\{1} - the notice {2} package(s) carry: {3}' -f $PackageNoticesFolder, $c.Name, @($c.Packages).Count, (@($c.Packages) -join ', '))
    }
    $payloadFiles = @(Get-ChildItem -LiteralPath $publishRoot -Recurse -File | ForEach-Object { $_.FullName.Substring($publishRoot.Length + 1) })
    $unnoticed = @(Get-UnnoticedPayloadFiles -RelativePaths $payloadFiles -NoticesText ([System.IO.File]::ReadAllText($noticesPath)))
    if ($unnoticed.Count -gt 0) {
        throw ("REFUSING TO BUILD: the installer would carry {0} file(s) of other makers that THIRD-PARTY-NOTICES.txt does not name: {1}. Add each by its place in OutlookAI's folder - a program file with its package's licence reproduced in full, a package's own notice with the packages that carry it (Q218 (a))." -f $unnoticed.Count, ($unnoticed -join ', '))
    }
    $foreign = @($payloadFiles | Where-Object { Test-ForeignProgramFile -RelativePath $_ })
    $origins = [ordered]@{}
    $provided = Get-ProvidedFiles -AssetsRecords $assetsRecords -FileNames $programNames
    foreach ($f in $foreign) { $origins[$f] = @(Get-PayloadFileOrigins -AssetsRecords $assetsRecords -Provided $provided -Path (Join-Path $publishRoot $f)) }
    $registerAiPlace = "$RegisterAiPublishFolder\$RegisterAiFileName"
    if ($origins.Contains($registerAiPlace)) { $origins[$registerAiPlace] = @("RegisterAI $RegisterAiVersion") }
    $wrong = @(Get-WrongNotices -Origins $origins -NoticesText ([System.IO.File]::ReadAllText($noticesPath)))
    if ($wrong.Count -gt 0) {
        throw ('REFUSING TO BUILD: THIRD-PARTY-NOTICES.txt names another version or source than the installer carries, in {0} place(s): {1}. Correct each, and look whether the licence reproduced there is still that version''s (Q218 (a)).' -f $wrong.Count, ($wrong -join '; '))
    }
    Say "  OK  $($foreign.Count) program file(s) of other makers and $(@($plan.Copies).Count) package notice(s), every one named there, each file with the version it is"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Installer (the release''s "Create installer", from the same tree) =='
New-Item -ItemType Directory -Force -Path $installerDir | Out-Null
$isccArgs = @("/DMyAppVersion=$Version", ('"/O' + $installerDir + '"'), ('"' + (Join-Path $sourceDir 'Installer.iss') + '"'))
$compile = Invoke-Logged -FilePath $iscc -ArgumentList $isccArgs -LogStem (Join-Path $OutDir 'iscc') -TimeoutMinutes 10 -WorkingDirectory $sourceDir
$installer = Join-Path $installerDir "OutlookAI-v$Version.exe"
if ($compile.TimedOut -or $compile.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $installer)) {
    Show-LogTail $compile.Out 40
    throw "ISCC exited $($compile.ExitCode) and did not produce $installer."
}
Say "  $installer  $([math]::Round((Get-Item -LiteralPath $installer).Length / 1MB, 1)) MB"

if ($Release) {
    Say ''
    Say "RELEASE BUILD DONE, UNSIGNED: $installer"
    Say "  sha256 $((Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash)"
    Say '  Signing and publishing it are Tools/Publish-Release.ps1''s. No guest manifest and no AddIn.zip were made.'
    exit 0
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Manifest and package =='
$publish = Join-Path $sourceDir 'publish'
$manifest = [ordered]@{
    schema      = 1
    producedBy  = 'Testbed/host/Publish-AddInPayload.ps1'
    commit      = $commit
    ref         = $Ref
    version     = $Version
    builtUtc    = [DateTime]::UtcNow.ToString('o')
    installer   = [ordered]@{
        file   = [System.IO.Path]::GetFileName($installer)
        sha256 = (Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash
        bytes  = (Get-Item -LiteralPath $installer).Length
    }
    addin       = [ordered]@{
        'OutlookAI.dll'          = (Get-FileHash -LiteralPath (Join-Path $publish 'OutlookAI.dll') -Algorithm SHA256).Hash
        'OutlookAI.vsto'         = (Get-FileHash -LiteralPath (Join-Path $publish 'OutlookAI.vsto') -Algorithm SHA256).Hash
        'OutlookAI.dll.manifest' = (Get-FileHash -LiteralPath (Join-Path $publish 'OutlookAI.dll.manifest') -Algorithm SHA256).Hash
    }
    signing     = [ordered]@{
        subject          = 'CN=OutlookAI Testbed'
        thumbprint       = $thumb
        publicKeyXml     = $signingKeyXml
        privateKeyExists = $false
    }
    vstoRuntime = [ordered]@{
        file   = 'vstor_redist.exe'
        sha256 = $VstoRuntimeSha256
        bytes  = $VstoRuntimeBytes
    }
    # The files the add-in and the mail server agree through, as this commit has them. The guest
    # compares them with the suite it will run: equal means the tests read the names this add-in
    # writes, whatever commits the two were built from.
    contract    = [ordered]@{}
    toolchain   = [ordered]@{
        msbuild = [string]$msbuildVersion
        iscc    = (Split-Path -Leaf (Split-Path -Parent $iscc))
    }
    hostUntouched = [ordered]@{
        linesCompared = @($after).Count
        footprints    = 0
        registrationUnchanged = $true
    }
}
foreach ($rel in $ContractFiles) {
    $manifest.contract[$rel] = (Get-FileHash -LiteralPath (Join-Path $sourceDir ($rel.Replace('/', '\'))) -Algorithm SHA256).Hash
}
if ($WithServer) {
    $manifest['registerAi'] = [ordered]@{
        file    = "$RegisterAiPublishFolder\$RegisterAiFileName"
        version = $RegisterAiVersion
        sha256  = $RegisterAiSha256
        bytes   = $RegisterAiBytes
    }
}
$shape = Test-PayloadManifestShape ([pscustomobject]($manifest | ConvertTo-Json -Depth 6 | ConvertFrom-Json)) $VstoRuntimeSha256 $ContractFiles
if ($shape.Count -gt 0) { throw ('The manifest this script just built is malformed: ' + ($shape -join '; ')) }

New-Item -ItemType Directory -Force -Path $stageDir | Out-Null
Copy-Item -LiteralPath $installer -Destination $stageDir -Force
Set-Content -LiteralPath (Join-Path $stageDir $ManifestFileName) -Value ($manifest | ConvertTo-Json -Depth 6) -Encoding UTF8
if (Test-Path -LiteralPath $addinZip) { Remove-Item -LiteralPath $addinZip -Force }
# The stage folder's CONTENTS at the root of the zip, as Compress-Archive of stage\* made them.
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $addinZip)
Say "  AddIn.zip  $([math]::Round((Get-Item -LiteralPath $addinZip).Length / 1MB, 1)) MB  (commit $commit)"

# ---------------------------------------------------------------------------------------------
Say ''
Say 'Copy in - one machine at a time, and say which (Testbed/README.md section 4a):'
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $addinZip -Destination C:\OutlookAI-Q5\AddIn.zip"
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $VstoRuntimePath -Destination $GuestMediaRoot\vstor_redist.exe"
Say ''
Say 'Then on the guest - PowerShell Direct is fine for the unpacking, NOT for the two phases, which run in'
Say 'session 1: the install elevated (the task''s default), the first run NOT elevated (Testbed/README.md section 1,'
Say 'steps 5b and 7c - on the unindexed guest, the first run only once its index exclusion is in place):'
Say "  Expand-Archive C:\OutlookAI-Q5\AddIn.zip -DestinationPath $GuestAddInRoot -Force"
Say "  .\Register-InteractiveTask.ps1 -Script ""& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase Install -Execute"""
Say "  .\Register-InteractiveTask.ps1 -RunLevel Limited -Script ""& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute"""
Say ''
Say 'BOTH GUESTS need it: Phase7LiveMcpToolShapeTests.Health_OverStdio_... declares only Requires=AddInRegistry,'
Say 'so it runs - and fails without the add-in - on the unindexed guest as well as the indexed one.'
