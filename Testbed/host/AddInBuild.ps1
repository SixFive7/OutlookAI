# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The guards of an add-in build and the helpers around them, for the two scripts that may build the
    add-in: Testbed/host/Publish-AddInPayload.ps1 and Tools/Switch-AddInBuild.ps1. Not run on its own:
    both dot-source it, after Testbed/guest/ScriptHelpers.ps1, whose Invoke-NativeCommand and Say it uses.

.DESCRIPTION
    A plain build of a VSTO add-in registers it in the Outlook of the machine that builds it. On a
    workstation that points somebody's own Outlook at a build output. Three guards keep a build from doing
    that, and prove it: 1. the target that registers the add-in is not scheduled; 2. the three build tasks
    that write the registry are replaced by stand-ins that write nothing; 3. the registry and the
    certificate stores are compared before and after the build.

        Testbed/host/*.ps1     . (Join-Path $PSScriptRoot 'AddInBuild.ps1')
        Tools/*.ps1            . (Join-Path $PSScriptRoot '..\Testbed\host\AddInBuild.ps1')

    Besides its functions it defines what the guards rest on: $PrepareForRunChain (guard 1), $StandInTasks
    (guard 2), $WatchedRegistry and $WatchedCertStores (guard 3). Each script keeps its own
    $StandInSentinel, which tells its build log's lines from the other's, the subject of its throwaway
    certificate, and its -MSBuildPath, which Resolve-MSBuild reads. It hands the functions its own path, for
    the header of the stand-in file and for -CompareInstalledTargets, and the name of the parameter under
    which every path it gives MSBuild lies.

    Dot-sourcing it builds and writes nothing. Tools/Checks/check-powershell-51.ps1 check 4 holds every
    function in it to one copy. ASCII only, because Windows PowerShell 5.1 reads a file without a byte order
    mark as ANSI.
#>

# ---------------------------------------------------------------------------------------------
# What the guards rest on.
# ---------------------------------------------------------------------------------------------

# What the VSTO targets give PrepareForRun, minus RegisterOfficeAddin, which registers the add-in.
# The common targets' own default is CopyFilesToOutputDirectory alone.
$PrepareForRunChain = @('CopyFilesToOutputDirectory', 'VisualStudioForApplicationsBuild')

# The three VSTO build tasks that write the build machine's registry, and every parameter the
# targets pass each of them. A stand-in that lacks one stops the build with MSB4064.
$StandInTasks = [ordered]@{
    'SetOffice2007AddInRegistration' = @{
        Parameters = @('Url', 'AddInName', 'OfficeApplication', 'FriendlyName', 'Description', 'LoadBehavior', 'Unregister', 'SolutionID', 'IsDocument')
        Output     = $null
        Writes     = 'HKCU\Software\Microsoft\Office\<app>\Addins\<name> - the add-in registration Outlook loads from'
        Scheduled  = $false
    }
    'SetInclusionListEntry' = @{
        Parameters = @('DeploymentManifestFullPath', 'CertificateThumbprint', 'Unregister')
        Output     = $null
        Writes     = 'HKCU\Software\Microsoft\VSTO\Security\Inclusion\<guid> - a VSTO trust entry for the build output'
        Scheduled  = $true
    }
    'RegisterFormRegions' = @{
        Parameters = @('AddInName', 'AssemblyName', 'OfficeApplication', 'Unregister')
        Output     = 'FormRegionNamesAndMessageClasses'
        Writes     = 'HKCU\Software\Microsoft\Office\Outlook\FormRegions\<message class> - Outlook form-region registrations'
        Scheduled  = $true
    }
}

# What guard 3 compares: keys under HKCU, and CurrentUser certificate stores.
$WatchedRegistry = @(
    'Software\Microsoft\Office\Outlook\Addins',
    'Software\Microsoft\VSTO',
    'Software\Microsoft\Office\Outlook\FormRegions',
    'Software\Microsoft\Office\15.0\Outlook\FormRegions',
    'Software\Microsoft\Office\16.0\Outlook\FormRegions',
    'Software\Microsoft\Office\17.0\Outlook\FormRegions',
    'Software\OutlookAI'
)
$WatchedCertStores = @('My', 'TrustedPublisher', 'Root', 'CA', 'TrustedPeople', 'Disallowed')

# ---------------------------------------------------------------------------------------------
# Guard 1: RegisterOfficeAddin is not scheduled.
# ---------------------------------------------------------------------------------------------

function Get-PrepareForRunOverride {
    return ($PrepareForRunChain -join ';')
}

# Guard 1's proof before anything runs. $EvaluatedValue is what MSBuild's own evaluation of the
# project, with the build's global properties, says PrepareForRun will depend on.
function Test-EvaluatedPrepareForRun {
    param([string] $EvaluatedValue)
    $v = ''
    if ($EvaluatedValue) { $v = ($EvaluatedValue -replace '\s', '') }
    $parts = @($v.Split(';') | Where-Object { $_ })
    $problems = @()
    if ($parts -contains 'RegisterOfficeAddin') { $problems += 'RegisterOfficeAddin is still on PrepareForRun - guard 1 did not take.' }
    if (-not ($parts -contains 'VisualStudioForApplicationsBuild')) { $problems += 'VisualStudioForApplicationsBuild is missing - the build would produce no signed manifests.' }
    if (-not ($parts -contains 'CopyFilesToOutputDirectory')) { $problems += 'CopyFilesToOutputDirectory is missing - the build would produce no output.' }
    return $problems
}

# ---------------------------------------------------------------------------------------------
# Guard 2: stand-ins for the three writing tasks.
# ---------------------------------------------------------------------------------------------

# The targets file of one build. The body of every stand-in is a single log line, so there is
# nothing in it that can write anything. -WrittenBy is the script that writes the file, named in
# its header; the stand-ins log the caller's $StandInSentinel.
function Get-NoHostWriteTargets {
    param([Parameter(Mandatory = $true)] [string] $WrittenBy)
    $blocks = @()
    foreach ($name in $StandInTasks.Keys) {
        $spec = $StandInTasks[$name]
        $params = @()
        foreach ($p in $spec.Parameters) {
            $params += "      <$p ParameterType=`"System.String`" />"
        }
        if ($spec.Output) {
            $params += "      <$($spec.Output) ParameterType=`"Microsoft.Build.Framework.ITaskItem[]`" Output=`"true`" />"
        }
        $what = $spec.Writes.Replace('<', '&lt;').Replace('>', '&gt;')
        $blocks += @"
  <!-- The real $name writes: $what -->
  <UsingTask TaskName="$name" TaskFactory="RoslynCodeTaskFactory" AssemblyFile="`$(MSBuildToolsPath)\Microsoft.Build.Tasks.Core.dll" Override="true">
    <ParameterGroup>
$($params -join "`r`n")
    </ParameterGroup>
    <Task>
      <Code Type="Fragment" Language="cs"><![CDATA[
Log.LogMessage(MessageImportance.High, "$StandInSentinel`: $name did not run on the build host; nothing was written.");
]]></Code>
    </Task>
  </UsingTask>
"@
    }

    return @"
<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
  <!--
    WRITTEN BY $WrittenBy FOR ONE BUILD. NOT PART OF THE REPOSITORY.

    A plain build of a VSTO add-in REGISTERS it on the machine that builds it, and on the
    maintainer's workstation that repoints the real Outlook at a build output. These stand-ins
    replace the three VSTO build tasks that write the build machine's registry with tasks that
    only say they did not run. Override="true" makes them win whatever the import order
    (MSBuild 17.2+). The VSTO targets themselves run unmodified.

    This file is imported IN PLACE OF the machine's own CustomBeforeMicrosoftCommonTargets hook,
    so it imports that hook itself, from the same expression Microsoft.Common.CurrentVersion.targets
    uses to find it - a machine that has one keeps it.
  -->
  <Import Project="`$(MSBuildExtensionsPath)\v`$(MSBuildToolsVersion)\Custom.Before.Microsoft.Common.targets" Condition="Exists('`$(MSBuildExtensionsPath)\v`$(MSBuildToolsVersion)\Custom.Before.Microsoft.Common.targets')" />
$($blocks -join "`r`n")
</Project>
"@
}

# Guards 1 and 2, proven from the build's own detailed log. VisualStudioForApplicationsBuild must
# have finished, because it makes and signs the manifests; RegisterOfficeAddin must not appear at
# all; and each scheduled stand-in must have said so. The registration stand-in is not scheduled:
# when it ran, guard 1 failed and only guard 2 caught it, which is a note.
function Test-StandInSentinels {
    param([string] $LogText)
    $problems = @()
    $notes = @()
    if (-not $LogText) { $LogText = '' }
    $lower = $LogText.ToLowerInvariant()
    if (-not $lower.Contains('done building target "visualstudioforapplicationsbuild"')) {
        $problems += 'VisualStudioForApplicationsBuild never finished, so no signed manifests were made - or the log is not detailed enough to say.'
    }
    if ($lower.Contains('target "registerofficeaddin"')) {
        $problems += 'the RegisterOfficeAddin TARGET appears in the build log: guard 1 did not hold.'
    }
    foreach ($name in $StandInTasks.Keys) {
        $line = "$StandInSentinel`: $name did not run"
        $seen = $LogText.Contains($line)
        if ($StandInTasks[$name].Scheduled -and -not $seen) {
            $problems += "the $name stand-in never logged. Either the real task ran - and may have written the host's registry - or the build stopped before it; guard 3 decides which."
        }
        if (-not $StandInTasks[$name].Scheduled -and $seen) {
            $notes += "the $name stand-in RAN, so RegisterOfficeAddin was still scheduled: guard 1 did not hold and guard 2 caught it."
        }
    }
    return [pscustomobject]@{ Ok = ($problems.Count -eq 0); Problems = $problems; Notes = $notes }
}

function Find-FormRegionDeclarations {
    param([string[]] $SourceTexts)
    $hits = @()
    foreach ($text in $SourceTexts) {
        if (-not $text) { continue }
        foreach ($needle in @('[FormRegionMessageClass', '[FormRegionName', 'FormRegionFactory', 'IFormRegionFactory')) {
            if ($text.Contains($needle)) { $hits += $needle }
        }
    }
    return @($hits | Sort-Object -Unique)
}

# With a form region in the add-in, RegisterFormRegions has an output and its stand-in would change
# the add-in's manifest. This add-in has none, and a build with one is refused. Read are the files the
# project compiles, wherever they lie.
function Assert-NoFormRegion {
    param([Parameter(Mandatory = $true)] [string] $ProjectPath)
    $project = [xml][System.IO.File]::ReadAllText($ProjectPath)
    $texts = @()
    foreach ($item in $project.GetElementsByTagName('Compile')) {
        $file = Join-Path (Split-Path -Parent $ProjectPath) $item.GetAttribute('Include')
        if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { throw "REFUSING TO BUILD: $ProjectPath compiles '$($item.GetAttribute('Include'))', which is not a file this script can read for form regions." }
        $texts += [System.IO.File]::ReadAllText($file)
    }
    if ($texts.Count -eq 0) { throw "REFUSING TO BUILD: $ProjectPath names no file to compile." }
    $regions = @(Find-FormRegionDeclarations -SourceTexts $texts)
    if ($regions.Count -gt 0) {
        throw "REFUSING TO BUILD: this commit declares an Outlook form region ($($regions -join ', ')). The RegisterFormRegions stand-in would drop it from the add-in's manifest. Teach Testbed/host/AddInBuild.ps1 about form regions first."
    }
}

# ---------------------------------------------------------------------------------------------
# The MSBuild command line.
# ---------------------------------------------------------------------------------------------

# One argument for MSBuild.exe. A value with spaces is quoted. A semicolon inside a value needs one
# of two spellings, and they are not interchangeable:
#   * in a single value (DefineConstants) %3B, which MSBuild unescapes when a task reads it;
#   * in a list (PrepareForRunDependsOn) a real semicolon inside double quotes, because a list of
#     targets is split before it is unescaped. With %3B there MSBuild looks for one target called
#     "CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild" and stops with MSB4057.
function Format-MSBuildProperty {
    param([string] $Name, [string] $Value, [switch] $List)
    if ($List) { return "/p:$Name=`"$Value`"" }
    $v = $Value.Replace(';', '%3B')
    if ($v -match '\s') { return "/p:$Name=`"$v`"" }
    return "/p:$Name=$v"
}

# The build of the add-in, for a release too, with guards 1 and 2. BuildingInsideVisualStudio is
# pinned to false: inside Visual Studio OutlookAI.csproj lets the VSTO tasks register the build,
# and a value from the environment could otherwise turn that on.
function Get-MSBuildArgumentList {
    param(
        [Parameter(Mandatory = $true)] [string] $ProjectPath,
        [Parameter(Mandatory = $true)] [string] $Thumbprint,
        [Parameter(Mandatory = $true)] [string] $StandInTargets,
        [Parameter(Mandatory = $true)] [string] $ApplicationVersion,
        [Parameter(Mandatory = $true)] [string] $FileLog,
        # The version of OutlookAI.Core.AddIn.dll, which MSBuild stamps from a property. The add-in's own
        # comes from Properties/AssemblyInfo.cs, which the release stamps itself.
        [string] $AssemblyVersion
    )

    $projectArg = $ProjectPath
    if ($projectArg -match '\s') { $projectArg = '"' + $projectArg + '"' }

    $list = @(
        $projectArg,
        '/t:Publish',
        # The packages of OutlookAI.Core.AddIn, restored in an evaluation of its own before the build's.
        '/restore',
        (Format-MSBuildProperty 'Configuration' 'Release'),
        (Format-MSBuildProperty 'ApplicationVersion' $ApplicationVersion),
        (Format-MSBuildProperty 'PublishDir' 'publish\'),
        (Format-MSBuildProperty 'DefineConstants' 'VSTO40;TRACE'),
        # The throwaway key - or, for a release, the release key (-ReleaseSigningThumbprint).
        (Format-MSBuildProperty 'ManifestCertificateThumbprint' $Thumbprint),
        # Guards 1 and 2, and never the registering behaviour of Visual Studio.
        (Format-MSBuildProperty 'PrepareForRunDependsOn' (Get-PrepareForRunOverride) -List),
        (Format-MSBuildProperty 'CustomBeforeMicrosoftCommonTargets' $StandInTargets),
        (Format-MSBuildProperty 'BuildingInsideVisualStudio' 'false'),
        # No compiler server and no reused nodes, so that nothing outlives the build and holds a file.
        (Format-MSBuildProperty 'UseSharedCompilation' 'false'),
        '/nodeReuse:false',
        '/m:1',
        '/nologo',
        '/v:minimal'
    )

    if ($AssemblyVersion) { $list += (Format-MSBuildProperty 'Version' $AssemblyVersion) }

    # Detailed, because the proof reads which targets ran, and only a detailed log names every one.
    $flp = "LogFile=$FileLog;Verbosity=detailed;Encoding=UTF-8"
    if ($flp -match '\s') { $flp = '"' + $flp + '"' }
    $list += "/flp:$flp"
    return $list
}

# For guard 1's proof: the build's own arguments, so the same global properties, without the target,
# the restore, the logger and the verbosity. -getProperty with no target evaluates the project and
# runs nothing; /restore would run the Restore target first.
function Get-MSBuildEvaluationArgumentList {
    param([Parameter(Mandatory = $true)] [string[]] $BuildArguments)
    $kept = @($BuildArguments | Where-Object {
            -not $_.StartsWith('/t:') -and $_ -ne '/restore' -and -not $_.StartsWith('/flp:') -and $_ -ne '/v:minimal'
        })
    return @($kept + '-getProperty:PrepareForRunDependsOn')
}

# MSBuild's command line cuts a /p: switch into separate properties at every ',' and ';' outside
# quotes. Seen with MSBuild 18.10:
#   * ','  /p:X=C:\a,b\t.targets stops with MSB1006, "Property is not valid";
#   * ';'  Format-MSBuildProperty writes it as %3B, but the /flp: switch has no such escape: with a
#          ';' in its path the detailed log goes, without an error, to a file cut off at the ';', and
#          guards 1 and 2 are proven from that log.
# Every path a build script gives MSBuild - the project, the stand-in targets, the log - lies under
# one of its parameters, -ParameterName. So a ',' or ';' there is refused before anything is
# archived, signed or built. -Where says where that parameter points by default, when it has a
# default. $null when the path is fine.
function Get-MSBuildPathProblem {
    param([string] $Path, [string] $ParameterName = '-OutDir', [string] $Where = '')
    $separators = @(@(',', ';') | Where-Object { $Path.Contains($_) })
    if ($separators.Count -eq 0) { return $null }
    $named = ($separators | ForEach-Object { "'$_'" }) -join ' and '
    return "$ParameterName '$Path' contains $named, which MSBuild's command line reads as a separator - a ',' stops the build on MSB1006 ('Property is not valid'), a ';' sends the detailed log this script proves its guards from somewhere else. Every path this build hands MSBuild lies under $ParameterName$Where; choose one with no ',' or ';' in it"
}

function Test-IsUnderGitWorkTreeButNotWork {
    param([string] $Path, [string] $WorkTreeRoot)
    if (-not $WorkTreeRoot) { return $false }
    $p = $Path.TrimEnd('\') + '\'
    $root = $WorkTreeRoot.TrimEnd('\') + '\'
    if (-not $p.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) { return $false }
    $work = $root + '.work\'
    return (-not $p.StartsWith($work, [System.StringComparison]::OrdinalIgnoreCase))
}

# The MSBuild of a Visual Studio with the Office/SharePoint development workload - or the calling
# script's -MSBuildPath, when it names one.
function Resolve-MSBuild {
    if ($MSBuildPath) {
        if (-not (Test-Path -LiteralPath $MSBuildPath)) { throw "-MSBuildPath does not exist: $MSBuildPath" }
        return $MSBuildPath
    }
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (-not (Test-Path -LiteralPath $vswhere)) {
        throw @"
REFUSING TO BUILD: vswhere.exe is not on this machine, so there is no Visual Studio to build with.

The add-in is a VSTO project and only MSBuild with Visual Studio's Office/SharePoint development
workload can build it - the toolchain every release is built with.
Testbed/MEDIA.md says what to install. Or pass -MSBuildPath.
"@
    }
    $roots = @(Invoke-NativeCommand { & $vswhere -latest -products * -requires Microsoft.VisualStudio.Workload.Office -property installationPath 2>$null })
    if ($roots.Count -eq 0 -or -not $roots[0]) {
        throw @"
REFUSING TO BUILD: no Visual Studio on this machine has the Office/SharePoint development workload
(Microsoft.VisualStudio.Workload.Office). Without it there are no VSTO build targets, and the add-in
cannot be built. Add the workload in the Visual Studio Installer, or pass -MSBuildPath.
"@
    }
    $candidate = Join-Path $roots[0] 'MSBuild\Current\Bin\amd64\MSBuild.exe'
    if (-not (Test-Path -LiteralPath $candidate)) { $candidate = Join-Path $roots[0] 'MSBuild\Current\Bin\MSBuild.exe' }
    if (-not (Test-Path -LiteralPath $candidate)) { throw "Visual Studio at $($roots[0]) has no MSBuild.exe under MSBuild\Current\Bin." }
    return $candidate
}

# ---------------------------------------------------------------------------------------------
# Guard 3: this machine, compared before and after.
# ---------------------------------------------------------------------------------------------

function Format-RegistryData($Value, [Microsoft.Win32.RegistryValueKind] $Kind) {
    if ($null -eq $Value) { return '<null>' }
    switch ($Kind) {
        'Binary' { return (($Value | ForEach-Object { '{0:X2}' -f $_ }) -join '') }
        'MultiString' { return ($Value -join '|') }
        default { return [string]$Value }
    }
}

# Read-only. Every value under every watched key, one line each.
function Get-RegistryLines {
    param([string[]] $Keys)
    $lines = @()
    foreach ($rel in $Keys) {
        $root = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($rel, $false)
        if ($null -eq $root) { continue }
        $stack = New-Object System.Collections.Stack
        $stack.Push(@($rel, $root))
        while ($stack.Count -gt 0) {
            $pair = $stack.Pop()
            $path = $pair[0]
            $key = $pair[1]
            try {
                $lines += ('HKCU\' + $path + '|<key>')
                foreach ($name in $key.GetValueNames()) {
                    $kind = $key.GetValueKind($name)
                    $data = $key.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                    $lines += ('HKCU\' + $path + '|' + $name + '=' + $kind + ':' + (Format-RegistryData $data $kind))
                }
                foreach ($sub in $key.GetSubKeyNames()) {
                    $child = $key.OpenSubKey($sub, $false)
                    if ($null -ne $child) { $stack.Push(@(($path + '\' + $sub), $child)) }
                }
            }
            finally {
                $key.Close()
            }
        }
    }
    return @($lines | Sort-Object)
}

function Get-CertLines {
    param([string[]] $Stores)
    $lines = @()
    foreach ($s in $Stores) {
        $store = New-Object System.Security.Cryptography.X509Certificates.X509Store($s, [System.Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser)
        try {
            $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
            foreach ($c in $store.Certificates) { $lines += ('CERT\' + $s + '\' + $c.Thumbprint) }
        }
        catch {
            $lines += ('CERT\' + $s + '|unreadable:' + $_.Exception.Message)
        }
        finally {
            $store.Close()
        }
    }
    return @($lines | Sort-Object)
}

function Get-HostSnapshot {
    return @((Get-RegistryLines -Keys $WatchedRegistry) + (Get-CertLines -Stores $WatchedCertStores))
}

# Two snapshots, compared as sets of lines in any case.
function Compare-HostSnapshot {
    param([string[]] $Before, [string[]] $After)
    $b = @{}
    foreach ($l in @($Before)) { if ($null -ne $l) { $b[$l] = $true } }
    $a = @{}
    foreach ($l in @($After)) { if ($null -ne $l) { $a[$l] = $true } }
    $added = @($a.Keys | Where-Object { -not $b.ContainsKey($_) } | Sort-Object)
    $removed = @($b.Keys | Where-Object { -not $a.ContainsKey($_) } | Sort-Object)
    return [pscustomobject]@{ Added = $added; Removed = $removed; Same = ($added.Count -eq 0 -and $removed.Count -eq 0) }
}

# The lines that hold a trace of this build: its directory, with either slash and in any case, the
# throwaway certificate's thumbprint, or its public modulus.
function Find-BuildFootprint {
    param([string[]] $Lines, [string] $BuildDirectory, [string] $Thumbprint, [string] $ModulusBase64)
    $needles = @()
    if ($BuildDirectory) {
        $d = $BuildDirectory.TrimEnd('\', '/')
        $needles += $d.ToLowerInvariant()
        $needles += $d.Replace('\', '/').ToLowerInvariant()
    }
    if ($Thumbprint) { $needles += $Thumbprint.ToLowerInvariant() }
    if ($ModulusBase64) {
        # The start of it is enough, and survives a value that is wrapped differently.
        $m = ($ModulusBase64 -replace '\s', '')
        if ($m.Length -gt 48) { $m = $m.Substring(0, 48) }
        $needles += $m.ToLowerInvariant()
    }
    $hits = @()
    foreach ($line in @($Lines)) {
        if ($null -eq $line) { continue }
        $low = $line.ToLowerInvariant()
        foreach ($n in $needles) {
            if ($n -and $low.Contains($n)) { $hits += $line; break }
        }
    }
    return @($hits)
}

# The lines of a snapshot that belong to one key.
function Select-KeyLines {
    param([string[]] $Lines, [string] $KeyPath)
    $prefix = ('HKCU\' + $KeyPath + '\').ToLowerInvariant()
    $exact = ('HKCU\' + $KeyPath + '|').ToLowerInvariant()
    $out = @()
    foreach ($l in @($Lines)) {
        if ($null -eq $l) { continue }
        $low = $l.ToLowerInvariant()
        if ($low.StartsWith($prefix) -or $low.StartsWith($exact)) { $out += $l }
    }
    return @($out)
}

# Called when guard 3 found the add-in's registration changed. It is put back only when it names this
# build's folder, because then this build changed it. Any other change is somebody's own - a release
# that was installed, or Tools/Switch-AddInBuild.ps1 - and stays as it is. Only the values that differ
# from the snapshot are written.
function Restore-AddinRegistration {
    param([string[]] $BeforeLines, [string] $KeyPath, [string] $BuildDirectory)
    $own = 'HKCU\' + $KeyPath + '|'
    $was = @($BeforeLines | Where-Object { $_ -and $_.StartsWith($own, [System.StringComparison]::OrdinalIgnoreCase) })
    $now = @(Get-RegistryLines -Keys @($KeyPath) | Where-Object { $_.StartsWith($own, [System.StringComparison]::OrdinalIgnoreCase) })
    if (@(Find-BuildFootprint -Lines $now -BuildDirectory $BuildDirectory).Count -eq 0) {
        Say "  NOT PUT BACK: HKCU\$KeyPath does not name this build's folder, so this build did not change it. Look with Tools/Switch-AddInBuild.ps1 -Status what Outlook loads now."
        return
    }
    if ($was.Count -eq 0) {
        Say "  RESTORE: HKCU\$KeyPath did not exist before the build - deleting it"
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($KeyPath, $false)
        return
    }
    $diff = Compare-HostSnapshot -Before $was -After $now
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($KeyPath)
    try {
        foreach ($line in $diff.Added) {
            $name = $line.Substring($own.Length, $line.IndexOf('=') - $own.Length)
            $key.DeleteValue($name, $false)
            Say "  RESTORE: removed what the build wrote to $name"
        }
        foreach ($line in $diff.Removed) {
            $value = [regex]::Match($line.Substring($own.Length), '^(.*?)=(\w+):(.*)$', 'Singleline')
            $name = $value.Groups[1].Value
            $data = $value.Groups[3].Value
            if ($value.Groups[2].Value -eq 'DWord') { $key.SetValue($name, [int]$data, [Microsoft.Win32.RegistryValueKind]::DWord) }
            elseif ($value.Groups[2].Value -eq 'String') { $key.SetValue($name, $data, [Microsoft.Win32.RegistryValueKind]::String) }
            else { Say "  NOT PUT BACK: $name, a value of the kind $($value.Groups[2].Value), was $data"; continue }
            Say "  RESTORE: $name = $data"
        }
    }
    finally { $key.Close() }
}

# Removes the throwaway certificate, private key included, from every store guard 3 watches. Not from
# My alone: New-SelfSignedCertificate -CertStoreLocation Cert:\CurrentUser\My also puts a copy in
# Cert:\CurrentUser\CA (seen with PowerShell 7.6.6 on Windows 11). Only a certificate with both this
# build's thumbprint and the -Subject of the script's throwaway certificates goes, so that no
# certificate of the person whose PC this is can match.
function Remove-ThrowawayCertificate {
    param([Parameter(Mandatory = $true)] [string] $Thumbprint, [Parameter(Mandatory = $true)] [string] $Subject)
    $my = "Cert:\CurrentUser\My\$Thumbprint"
    if (Test-Path -LiteralPath $my) {
        Remove-Item -LiteralPath $my -DeleteKey -ErrorAction SilentlyContinue
    }
    foreach ($s in $WatchedCertStores) {
        $store = New-Object System.Security.Cryptography.X509Certificates.X509Store($s, [System.Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser)
        try {
            $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
            $mine = @($store.Certificates | Where-Object { $_.Thumbprint -eq $Thumbprint -and $_.Subject -eq $Subject })
            foreach ($c in $mine) {
                $store.Remove($c)
                Say "  removed the copy New-SelfSignedCertificate left in Cert:\CurrentUser\$s"
            }
        }
        catch {
            Say "  !! could not open Cert:\CurrentUser\$s to clean it: $($_.Exception.Message)"
        }
        finally {
            $store.Close()
        }
    }
    $left = @()
    foreach ($s in $WatchedCertStores) {
        if (Test-Path -LiteralPath "Cert:\CurrentUser\$s\$Thumbprint") { $left += $s }
    }
    if ($left.Count -gt 0) {
        Say "  !! the throwaway certificate is STILL in: $($left -join ', ') - guard 3 will refuse. Remove it by thumbprint $Thumbprint."
    }
    else {
        Say "  throwaway certificate deleted from the CurrentUser stores a build writes to ($($WatchedCertStores -join ', ')), private key included"
    }
}

# ---------------------------------------------------------------------------------------------
# The stand-ins against Visual Studio's own VSTO targets.
# ---------------------------------------------------------------------------------------------

# Compares the stand-ins with the text of one VSTO targets file. Each result is one assertion: What,
# Expected, Actual. Every parameter the targets pass a writing task is one its stand-in declares, the
# targets still call each writing task, and they still put RegisterOfficeAddin and
# VisualStudioForApplicationsBuild on PrepareForRun. An update of Visual Studio that breaks one of
# these would let a build register the add-in again.
function Compare-StandInsWithTargets {
    param([Parameter(Mandatory = $true)] [string] $TargetsText)
    $vsto = [xml]$TargetsText
    $results = @()
    foreach ($name in $StandInTasks.Keys) {
        $used = @()
        foreach ($node in $vsto.GetElementsByTagName($name)) {
            foreach ($attr in $node.Attributes) { if ($attr.Name -ne 'Condition') { $used += $attr.Name } }
        }
        $used = @($used | Sort-Object -Unique)
        $missing = @($used | Where-Object { $StandInTasks[$name].Parameters -notcontains $_ })
        $results += [pscustomobject]@{ What = "$name - the installed targets pass nothing the stand-in lacks"; Expected = ''; Actual = ($missing -join ',') }
        $results += [pscustomobject]@{ What = "$name - the installed targets do call it"; Expected = $true; Actual = ($used.Count -gt 0) }
    }
    $results += [pscustomobject]@{ What = 'the installed targets still put RegisterOfficeAddin on PrepareForRun'; Expected = $true; Actual = $TargetsText.Contains('RegisterOfficeAddin;') }
    $results += [pscustomobject]@{ What = 'and still run VisualStudioForApplicationsBuild from it'; Expected = $true; Actual = $TargetsText.Contains('VisualStudioForApplicationsBuild;') }
    return $results
}

function Find-InstalledVstoTargets {
    $found = @()
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (-not (Test-Path -LiteralPath $vswhere)) { return $found }
    $roots = @(Invoke-NativeCommand { & $vswhere -all -products * -requires Microsoft.VisualStudio.Workload.Office -property installationPath 2>$null })
    foreach ($root in $roots) {
        if (-not $root) { continue }
        $dir = Join-Path $root 'MSBuild\Microsoft\VisualStudio'
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        $found += @(Get-ChildItem -LiteralPath $dir -Directory -ErrorAction SilentlyContinue |
                ForEach-Object { Join-Path $_.FullName 'OfficeTools\Microsoft.VisualStudio.Tools.Office.targets' } |
                Where-Object { Test-Path -LiteralPath $_ })
    }
    return $found
}

# -CompareInstalledTargets: the comparison with every VSTO targets file on this machine. 0 when each
# passes; 1 when one fails or when there is none, because a comparison that did not run proves
# nothing. -ScriptName is the calling script's, for the first line.
function Invoke-InstalledTargetsComparison {
    param([Parameter(Mandatory = $true)] [string] $ScriptName)
    Write-Host "$ScriptName -CompareInstalledTargets under PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    $paths = @(Find-InstalledVstoTargets)
    if ($paths.Count -eq 0) {
        Write-Host '  FAIL no Visual Studio with the Office workload on this machine, so the stand-ins were compared with nothing.'
        return 1
    }
    $checks = 0
    $failures = 0
    foreach ($p in $paths) {
        Write-Host "  == $p"
        foreach ($r in @(Compare-StandInsWithTargets -TargetsText (Get-Content -LiteralPath $p -Raw))) {
            $checks++
            if ([string]$r.Expected -ceq [string]$r.Actual) { Write-Host "  OK   $($r.What)" }
            else {
                $failures++
                Write-Host "  FAIL $($r.What) - expected [$($r.Expected)], got [$($r.Actual)]"
            }
        }
    }
    Write-Host "$checks assertion(s) across $($paths.Count) targets file(s), $failures failure(s)."
    if ($failures -gt 0) { return 1 }
    return 0
}
