# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Switch-AddInBuild.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions, and looks up in the script's text what it cannot run. Nothing is built, registered or copied outside a scratch folder.
#>

# $ScriptPath is the script it tests. Returns 0 when every check held.
function Invoke-SelfTest([string] $ScriptPath) {
    Start-SelfTest

    Write-Host "Tools/Switch-AddInBuild.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    Write-Host ''
    Write-Host '== Installer.iss, the real one =='
    $issPath = Join-Path $RepoRoot 'Installer.iss'
    $spec = Get-InstallerSpec ([System.IO.File]::ReadAllText($issPath))
    Assert-SelfTestEqual 'the uninstall entry is the AppId plus _is1' '{78AF2871-0CEB-4451-B80D-455552E37C91}_is1' $spec.UninstallKeyName
    Assert-SelfTestEqual 'the add-in key carries four values' 'Manifest,LoadBehavior,FriendlyName,Description' (($spec.AddinValues | ForEach-Object { $_.Name }) -join ',')
    Assert-SelfTestEqual 'Manifest is the installer''s |vstolocal template' 'file:///{app}\OutlookAI.vsto|vstolocal' (@($spec.AddinValues | Where-Object { $_.Name -eq 'Manifest' })[0].Template)
    Assert-SelfTestEqual 'LoadBehavior is a DWORD 3' 'DWord:3' ((@($spec.AddinValues | Where-Object { $_.Name -eq 'LoadBehavior' }) | ForEach-Object { "$($_.Kind):$($_.Template)" }) -join '')
    Assert-SelfTestEqual 'the slow-add-in exemption is written for 16.0 alone' '16.0' (($spec.DoNotDisable | ForEach-Object { $_.Version } | Sort-Object) -join ',')
    Assert-SelfTestEqual 'InstallDir is skipped - it must keep naming the installed release' 'Software\OutlookAI|InstallDir' (($spec.Skipped | ForEach-Object { "$($_.Subkey)|$($_.Name)" }) -join ',')
    $target = Get-TargetRegistration $spec 'C:\Users\u\AppData\Local\OutlookAI\Setup'
    Assert-SelfTestEqual 'expanded for the installed release, exactly as Inno writes it' 'file:///C:\Users\u\AppData\Local\OutlookAI\Setup\OutlookAI.vsto|vstolocal' $target['Manifest'].Data
    Assert-SelfTestEqual 'a trailing backslash on InstallLocation does not double up' 'file:///C:\x\OutlookAI.vsto|vstolocal' (Get-TargetRegistration $spec 'C:\x\')['Manifest'].Data
    Assert-SelfTestEqual 'LoadBehavior expands to the integer 3' 'DWord 3' ("{0} {1}" -f $target['LoadBehavior'].Kind, $target['LoadBehavior'].Data)

    Write-Host ''
    Write-Host '== Installer.iss, shapes that must be refused =='
    $good = "AppId={{11111111-2222-3333-4444-555555555555}`r`n[Registry]`r`nRoot: HKCU; Subkey: ""Software\Microsoft\Office\Outlook\Addins\OutlookAI""; ValueType: string; ValueName: ""Manifest""; ValueData: ""file:///{app}\OutlookAI.vsto|vstolocal""; Flags: uninsdeletekey`r`nRoot: HKCU; Subkey: ""Software\Microsoft\Office\Outlook\Addins\OutlookAI""; ValueType: dword; ValueName: ""LoadBehavior""; ValueData: ""3""`r`nRoot: HKCU; Subkey: ""Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList""; ValueType: dword; ValueName: ""OutlookAI""; ValueData: ""1""`r`n[Code]`r`nRoot: nonsense that is not registry"
    Assert-SelfTestEqual 'a minimal file parses' '{11111111-2222-3333-4444-555555555555}_is1' (Get-InstallerSpec $good).UninstallKeyName
    Assert-SelfTestThrows 'no AppId is refused' { Get-InstallerSpec ($good.Replace('AppId=', 'Id=')) } 'AppId'
    Assert-SelfTestThrows 'a [Registry] line it cannot read is refused, not skipped' { Get-InstallerSpec ($good.Replace('[Code]', 'Root: HKCU; Subkey: "x"; broken')) } 'cannot read'
    $delete = 'Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Status"; Flags: deletevalue dontcreatekey'
    Assert-SelfTestEqual 'a line that takes a value of its own key away writes nothing' 0 @((Get-InstallerSpec ($good.Replace('[Code]', "$delete`r`n[Code]"))).Skipped).Count
    Assert-SelfTestThrows 'one that takes a value of the registration away is refused' { Get-InstallerSpec ($good.Replace('[Code]', $delete.Replace('Software\OutlookAI\Mcp', 'Software\Microsoft\Office\Outlook\Addins\OutlookAI'))) } 'cannot read'
    Assert-SelfTestThrows 'a registration that is not |vstolocal is refused' { Get-InstallerSpec ($good.Replace('|vstolocal', '')) } 'vstolocal'
    Assert-SelfTestThrows 'an HKLM line is refused' { Get-InstallerSpec ($good.Replace('Root: HKCU; Subkey: "Software\Microsoft\Office\16.0', 'Root: HKLM; Subkey: "Software\Microsoft\Office\16.0')) } 'HKLM'
    Assert-SelfTestThrows 'a constant other than {app} is refused' { Expand-SpecData -Template '{localappdata}\x' -AppDir 'C:\a' } '{app}'

    Write-Host ''
    Write-Host '== manifest values, trust URLs and keys =='
    Assert-SelfTestEqual 'the installer spelling reads back as a path' 'C:\Users\u\AppData\Local\OutlookAI\Setup\OutlookAI.vsto' (ConvertFrom-ManifestValue 'file:///C:\Users\u\AppData\Local\OutlookAI\Setup\OutlookAI.vsto|vstolocal')
    Assert-SelfTestEqual 'the build task''s spelling reads back as the same path' 'C:\Source\SixFive7\OutlookAI\bin\Release\OutlookAI.vsto' (ConvertFrom-ManifestValue 'file:///C:/Source/SixFive7/OutlookAI/bin/Release/OutlookAI.vsto|vstolocal')
    Assert-SelfTestEqual 'an escaped space is unescaped' 'C:\a b\OutlookAI.vsto' (ConvertFrom-ManifestValue 'file:///C:/a%20b/OutlookAI.vsto|vstolocal')
    Assert-SelfTestEqual 'the trust URL of the installer spelling is the one the VSTO runtime writes' 'file:///C:/Users/u/AppData/Local/OutlookAI/Setup/OutlookAI.vsto' (ConvertTo-InclusionUrl 'file:///C:\Users\u\AppData\Local\OutlookAI\Setup\OutlookAI.vsto|vstolocal')
    Assert-SelfTestEqual 'the trust URL of a plain path' 'file:///C:/a b/OutlookAI.vsto' (ConvertTo-InclusionUrl 'C:\a b\OutlookAI.vsto')
    Assert-SelfTestEqual 'URLs compare case-insensitively, as the runtime does on a DOS path' $true (Test-SameInclusionUrl 'file:///c:/USERS/x.vsto' 'file:///C:/Users/x.vsto')
    Assert-SelfTestEqual 'a different folder is a different URL' $false (Test-SameInclusionUrl 'file:///C:/a/x.vsto' 'file:///C:/b/x.vsto')
    $k1 = '<RSAKeyValue><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'
    $k2 = '<RSAKeyValue><Modulus>BQYHCAk=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'
    Assert-SelfTestEqual 'a leading zero byte is the same key' $true (Test-SameRsaKey '<RSAKeyValue><Modulus>AQIDBA==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' $k1)
    Assert-SelfTestEqual 'another modulus is another key' $false (Test-SameRsaKey $k1 $k2)
    $fakeManifest = { param($key) "<asmv1:assembly xmlns:asmv1=""urn:schemas-microsoft-com:asm.v1""><Signature xmlns=""http://www.w3.org/2000/09/xmldsig#""><KeyInfo><KeyValue>$key</KeyValue></KeyInfo></Signature></asmv1:assembly>" }
    Assert-SelfTestEqual 'the signing key is read out of a manifest' $k1 (Get-ManifestSigningKeyXml -ManifestXml (& $fakeManifest $k1))
    Assert-SelfTestThrows 'an unsigned manifest is refused' { Get-ManifestSigningKeyXml -ManifestXml '<a/>' } 'not signed'
    Assert-SelfTestEqual 'a folder name carries the time and twelve hex of the commit' '20260927-153000-0123456789ab' (New-DevBuildFolderName -CommitSha '0123456789abcdef0123456789abcdef01234567' -When (New-Object DateTime(2026, 9, 27, 15, 30, 0)))
    $selfAst = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$null)
    $guardedBody = @($selfAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-GuardedBuild' }, $true))[0].Body.Extent.Text
    $installBody = @($selfAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Install-DevBuild' }, $true))[0].Body.Extent.Text
    $claimAt = $guardedBody.IndexOf('$claimed = New-RunDirectory -Parent $WorkRoot -RunId $FolderName')
    Assert-SelfTestEqual 'the build claims its folder with New-RunDirectory once its refusals have passed, never with New-Item -Force' 'True|True|False' ('{0}|{1}|{2}' -f ($claimAt -gt 0), ($claimAt -gt $guardedBody.IndexOf('REFUSING TO BUILD: no VSTO build targets')), $guardedBody.Contains('New-Item -ItemType Directory -Force -Path $BuildDir'))
    Assert-SelfTestEqual 'and says which folder it got, and gives back its name' 'True|True' ('{0}|{1}' -f $guardedBody.Contains('Say "  folder   $BuildDir"'), $guardedBody.Contains('FolderName = $claimed.RunId'))
    Assert-SelfTestEqual 'the dev build''s folder is claimed too, with no second name to try, never with New-Item -Force' 'True|False' ('{0}|{1}' -f $installBody.Contains('New-RunDirectory -Parent $DevRoot -RunId $FolderName -MaxTries 1'), $installBody.Contains('New-Item -ItemType Directory -Force -Path $folder'))
    $mainCode = [System.IO.File]::ReadAllText($ScriptPath)
    $mainCode = $mainCode.Substring($mainCode.LastIndexOf('if ($SelfTest) {'))
    Assert-SelfTestEqual 'and it takes the name the build claimed, not the one the build started from' 'True|True' ('{0}|{1}' -f $mainCode.Contains('Invoke-GuardedBuild -CommitInfo $commitInfo -WorkRoot $WorkRoot -FolderName $folderName'), $mainCode.Contains('-DevRoot $DevBuildsRoot -FolderName $built.FolderName'))
    # The script's own line that makes its three folders whole, from a PowerShell folder that is not the process's.
    $rootsLine = @($selfAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$RepoRoot, $DevBuildsRoot, $WorkRoot' }, $true))
    Assert-SelfTestEqual 'one line of the script makes its folders whole paths' 1 $rootsLine.Count
    Push-Location -LiteralPath $env:SystemRoot
    try {
        foreach ($spelling in @('Tools\out', (Join-Path $env:SystemRoot 'Tools\out'), (Join-Path $env:SystemRoot '.work\..\Tools\out'))) {
            $whole = & {
                $RepoRoot = $env:SystemRoot; $DevBuildsRoot = 'DevCopies'; $WorkRoot = $spelling
                . ([scriptblock]::Create($rootsLine[0].Extent.Text))
                [pscustomobject]@{ DevBuilds = $DevBuildsRoot; Work = $WorkRoot }
            }
            Assert-SelfTestEqual "a work folder written as $spelling is refused inside the checkout, and dev builds get a whole path" 'True|True' ('{0}|{1}' -f (Test-IsUnderGitWorkTreeButNotWork -Path $whole.Work -WorkTreeRoot $env:SystemRoot), (Test-SamePath $whole.DevBuilds (Join-Path $env:SystemRoot 'DevCopies')))
        }
    }
    finally { Pop-Location }
    Assert-SelfTestEqual 'the usual folders are fine' $true ($null -eq (Get-RootProblem -Repository 'C:\r' -DevBuilds 'C:\u\DevBuilds' -Work 'C:\r\.work\switch-addin-build'))
    Assert-SelfTestEqual 'dev builds inside the repository are refused' $true ([string](Get-RootProblem -Repository 'C:\r' -DevBuilds 'C:\r\DevBuilds' -Work 'C:\w')).Contains('inside the repository')
    Assert-SelfTestEqual 'and where builds happen' $true ([string](Get-RootProblem -Repository 'C:\r' -DevBuilds 'C:\u' -Work 'C:\u\work')).Contains('overlap')
    Assert-SelfTestEqual 'and under a name that an address reads as another' $true ([string](Get-RootProblem -Repository 'C:\r' -DevBuilds 'C:\u\Build%20A' -Work 'C:\w')).Contains("'%20'")
    Assert-SelfTestEqual 'LoadBehavior 2 is read as a failed load' $true ((Get-LoadBehaviorMeaning 2).Contains('fails'))
    Assert-SelfTestEqual 'a hard-disable blob naming the add-in is found' $true (Test-DisabledItemsMention @(, ([System.Text.Encoding]::Unicode.GetBytes('file:///C:/x/OutlookAI.vsto|vstolocal'))))

    Write-Host ''
    Write-Host '== classification =='
    Assert-SelfTestEqual 'the installed manifest is the installed release' 'installed' (Get-BuildClass -VstoPath 'C:\U\Setup\OutlookAI.vsto' -InstalledVsto 'c:\u\setup\OutlookAI.vsto' -DevRoot 'C:\U\DevBuilds')
    Assert-SelfTestEqual 'a folder under DevBuilds is a dev build' 'dev-build' (Get-BuildClass -VstoPath 'C:\U\DevBuilds\x\OutlookAI.vsto' -InstalledVsto 'C:\U\Setup\OutlookAI.vsto' -DevRoot 'C:\U\DevBuilds')
    Assert-SelfTestEqual 'bin\Release is a build folder' 'build-folder' (Get-BuildClass -VstoPath 'C:\Source\OutlookAI\bin\Release\OutlookAI.vsto' -InstalledVsto 'C:\U\Setup\OutlookAI.vsto' -DevRoot 'C:\U\DevBuilds')
    Assert-SelfTestEqual 'a sibling that merely starts with the DevBuilds name is not under it' 'build-folder' (Get-BuildClass -VstoPath 'C:\U\DevBuildsX\OutlookAI.vsto' -InstalledVsto '' -DevRoot 'C:\U\DevBuilds')
    Assert-SelfTestEqual 'nothing registered is none' 'none' (Get-BuildClass -VstoPath $null -InstalledVsto 'C:\U\Setup\OutlookAI.vsto' -DevRoot 'C:\U\DevBuilds')

    Write-Host ''
    Write-Host '== the build guards (Testbed/host/AddInBuild.ps1''s, which Testbed/host/Publish-AddInPayload.ps1 builds with too) =='
    Assert-SelfTestEqual 'guard 1: the chain is the VSTO one minus registration' 'CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild' (Get-PrepareForRunOverride)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml((Get-NoHostWriteTargets -WrittenBy 'Tools/Switch-AddInBuild.ps1'))
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
    $tasks = @($doc.SelectNodes('//m:UsingTask', $ns))
    Assert-SelfTestEqual 'guard 2: three stand-ins' 3 $tasks.Count
    foreach ($t in $tasks) {
        $name = $t.GetAttribute('TaskName')
        Assert-SelfTestEqual "$name overrides" 'true' $t.GetAttribute('Override')
        $declared = @($t.SelectNodes('m:ParameterGroup/*', $ns) | ForEach-Object { $_.LocalName })
        $missing = @($StandInTasks[$name].Parameters | Where-Object { $declared -notcontains $_ })
        Assert-SelfTestEqual "$name declares every parameter" '' ($missing -join ',')
        $code = $t.SelectSingleNode('m:Task/m:Code', $ns).InnerText
        Assert-SelfTestEqual "$name only logs its sentinel" $true ($code.Contains("$StandInSentinel`: $name did not run") -and -not $code.Contains('Registry') -and -not $code.Contains('File.'))
    }
    # The comparison that -CompareInstalledTargets makes too. There, no Visual Studio is a failure; here it is a skip.
    $installedTargets = @(Find-InstalledVstoTargets)
    if ($installedTargets.Count -gt 0) {
        foreach ($r in @(Compare-StandInsWithTargets -TargetsText (Get-Content -LiteralPath $installedTargets[0] -Raw))) { Assert-SelfTestEqual $r.What $r.Expected $r.Actual }
        Write-Host "       (read: $($installedTargets[0]))"
    }
    else { Write-Host '  SKIP the installed-targets comparison: no Visual Studio with the Office workload here.' }
    # Made-up targets with the chain and every writing task's call, which the shared comparison checks.
    $synthetic = '<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003"><PropertyGroup><PrepareForRunDependsOn>CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild;RegisterOfficeAddin;</PrepareForRunDependsOn></PropertyGroup><Target Name="RegisterOfficeAddin"><SetOffice2007AddInRegistration Url="u" AddInName="n" Condition="c" /></Target><Target Name="T"><SetInclusionListEntry DeploymentManifestFullPath="d" CertificateThumbprint="t" Condition="c" /><RegisterFormRegions AddInName="n" AssemblyName="a" /></Target></Project>'
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic)
    Assert-SelfTestEqual 'the comparison, on made-up targets: covered parameters pass' 0 @($r | Where-Object { [string]$_.Expected -cne [string]$_.Actual }).Count
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('AssemblyName="a"', 'AssemblyName="a" NewWriterSwitch="x"'))
    Assert-SelfTestEqual 'the comparison, on made-up targets: a parameter the stand-in lacks is named' 'NewWriterSwitch' (@($r | Where-Object { $_.What -eq 'RegisterFormRegions - the installed targets pass nothing the stand-in lacks' })[0].Actual)
    $a1 = Get-MSBuildArgumentList -ProjectPath 'C:\b\source\OutlookAI.csproj' -Thumbprint 'ABCDEF' -StandInTargets 'C:\b\NoHostWrite.targets' -ApplicationVersion $DevVersion -FileLog 'C:\b\msbuild.log'
    Assert-SelfTestEqual 'the chain is one quoted global property with a real semicolon' $true ($a1 -contains '/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"')
    Assert-SelfTestEqual 'DefineConstants semicolons are escaped' $true ($a1 -contains '/p:DefineConstants=VSTO40%3BTRACE')
    Assert-SelfTestEqual 'the IDE''s registering behaviour is pinned off' $true ($a1 -contains '/p:BuildingInsideVisualStudio=false')
    Assert-SelfTestEqual 'the dev version is stamped' $true ($a1 -contains "/p:ApplicationVersion=$DevVersion")
    Assert-SelfTestEqual 'nothing names the registration target' $false (($a1 -join ' ').Contains('RegisterOfficeAddin'))
    Assert-SelfTestEqual 'the build restores OutlookAI.Core.AddIn first' $true ($a1 -contains '/restore')
    $e1 = @(Get-MSBuildEvaluationArgumentList -BuildArguments $a1)
    Assert-SelfTestEqual 'guard 1''s evaluation runs no target, restores nothing and writes no file log' 0 @($e1 | Where-Object { $_.StartsWith('/t:') -or $_ -eq '/restore' -or $_.StartsWith('/flp:') }).Count
    Assert-SelfTestEqual 'it asks for the chain, with the build''s own global properties' $true (($e1[$e1.Count - 1] -eq '-getProperty:PrepareForRunDependsOn') -and ($e1 -contains '/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"') -and ($e1 -contains '/p:BuildingInsideVisualStudio=false'))
    Assert-SelfTestEqual 'an evaluated chain without registration is accepted' 0 @(Test-EvaluatedPrepareForRun "CopyFilesToOutputDirectory;`r`n VisualStudioForApplicationsBuild;").Count
    Assert-SelfTestEqual 'a chain still carrying RegisterOfficeAddin is refused' $true ((Test-EvaluatedPrepareForRun 'CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild;RegisterOfficeAddin') -join ' ').Contains('did not take')
    $vsfab = 'Done building target "VisualStudioForApplicationsBuild" in project "OutlookAI.csproj".'
    $goodLog = "$StandInSentinel`: SetInclusionListEntry did not run on the build host; nothing was written.`r`n$StandInSentinel`: RegisterFormRegions did not run on the build host; nothing was written.`r`n$vsfab"
    Assert-SelfTestEqual 'a log with both scheduled stand-ins is accepted' $true (Test-StandInSentinels $goodLog).Ok
    Assert-SelfTestEqual 'a log without them is refused' $false (Test-StandInSentinels $vsfab).Ok
    Assert-SelfTestEqual 'the registration target in the log is refused' $false (Test-StandInSentinels ($goodLog + "`r`nTarget ""RegisterOfficeAddin"" in file")).Ok
    Assert-SelfTestEqual 'a declared form region is found' '[FormRegionMessageClass' ((Find-FormRegionDeclarations @('[FormRegionMessageClass("IPM.Note")]')) -join ',')
    Assert-SelfTestEqual 'the build directory is a footprint in forward-slash form' 1 @(Find-BuildFootprint -Lines @('HKCU\Software\Microsoft\VSTO\Security\Inclusion\{g}|Url=String:file:///C:/w/.work/switch-addin-build/x/source/bin/Release/OutlookAI.vsto') -BuildDirectory 'C:\w\.work\switch-addin-build\x' -Thumbprint '' -ModulusBase64 '').Count
    Assert-SelfTestEqual 'a WorkRoot elsewhere in the working tree is refused' $true (Test-IsUnderGitWorkTreeButNotWork -Path 'C:\r\Tools\out' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'a WorkRoot under .work is allowed' $false (Test-IsUnderGitWorkTreeButNotWork -Path 'C:\r\.work\switch-addin-build' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'a WorkRoot with a comma is refused - MSBuild would split it' $true ([string](Get-MSBuildPathProblem 'C:\w\.work\sw-A,B')).Contains("contains ','")
    Assert-SelfTestEqual 'and one with a semicolon' $true ([string](Get-MSBuildPathProblem 'C:\w\.work\sw-A;B')).Contains("contains ';'")
    Assert-SelfTestEqual 'a WorkRoot with both is refused naming both' $true ([string](Get-MSBuildPathProblem 'C:\a,b;c')).Contains("',' and ';'")
    Assert-SelfTestEqual 'a space is accepted - the arguments quote it' '' ([string](Get-MSBuildPathProblem 'C:\a b\.work\switch-addin-build'))

    Write-Host ''
    Write-Host '== OutlookAI.csproj keeps its own guard against registering =='
    $projText = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'OutlookAI.csproj'))
    $proj = New-Object System.Xml.XmlDocument
    $proj.LoadXml($projText)
    $pns = New-Object System.Xml.XmlNamespaceManager($proj.NameTable)
    $pns.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
    $vstoImport = $proj.SelectSingleNode("//m:Import[contains(@Project,'Microsoft.VisualStudio.Tools.Office.targets')]", $pns)
    Assert-SelfTestEqual 'the project imports the VSTO targets' $true ($null -ne $vstoImport)
    foreach ($name in @('SetOffice2007AddInRegistration', 'SetInclusionListEntry')) {
        $ut = $proj.SelectSingleNode("//m:UsingTask[@TaskName='$name']", $pns)
        Assert-SelfTestEqual "the project stands in $name" $true ($null -ne $ut)
        if ($null -eq $ut -or $null -eq $vstoImport) { continue }
        Assert-SelfTestEqual "$name - only outside Visual Studio" "'`$(BuildingInsideVisualStudio)' != 'true'" $ut.GetAttribute('Condition')
        Assert-SelfTestEqual "$name - NOT an override, so this script's and the testbed's stand-ins still win" '' $ut.GetAttribute('Override')
        $precedes = $false
        $n = $ut
        while ($null -ne $n) { if ($n -eq $vstoImport) { $precedes = $true; break }; $n = $n.NextSibling }
        Assert-SelfTestEqual "$name - declared BEFORE the VSTO import, so the first-declared rule makes it win" $true $precedes
        $declared = @($ut.SelectNodes('m:ParameterGroup/*', $pns) | ForEach-Object { $_.LocalName })
        $missing = @($StandInTasks[$name].Parameters | Where-Object { $declared -notcontains $_ })
        Assert-SelfTestEqual "$name - declares every parameter the targets pass" '' ($missing -join ',')
    }
    Assert-SelfTestEqual 'the project takes RegisterOfficeAddin off PrepareForRun, unescaped' $true ($projText.Contains("<PrepareForRunDependsOn>`$([MSBuild]::Unescape(`$(PrepareForRunDependsOn.Replace('RegisterOfficeAddin', ''))))</PrepareForRunDependsOn>"))
    Assert-SelfTestEqual 'and the clean-time unregistration off VSTOClean' $true ($projText.Contains("UnregisterOfficeAddin', ''))))</VSTOCleanDependsOn>"))

    Write-Host ''
    Write-Host '== every registry write, against a scratch key =='
    $realKeys = @($AddinKeyRel, $InclusionKeyRel, ($UninstallRootRel + '\' + $spec.UninstallKeyName)) + @($spec.DoNotDisable | ForEach-Object { $_.Subkey })
    $realBefore = Get-RegistryLines -Keys $realKeys
    $runId = [guid]::NewGuid().ToString('N')
    $scratchKey = "$SelfTestRootRel\$runId"
    $scratchDir = Join-Path ($WorkRoot + '-selftest') $runId
    $script:SelfTestActive = $true
    try {
        Assert-SelfTestThrows 'while it runs, a write to the REAL registration is refused before it happens' { Set-KeyValue $AddinKeyRel 'Manifest' 'String' 'x' } 'SELF-TEST SAFETY'
        Assert-SelfTestThrows 'and so is one to the real trust store' { Remove-KeyTree $InclusionKeyRel } 'SELF-TEST SAFETY'
        $L = New-Layout -ScratchRoot $scratchKey
        $setup = Join-Path $scratchDir 'Setup'
        $publish = Join-Path $scratchDir 'publish'
        $devRoot = Join-Path $scratchDir 'DevBuilds'
        foreach ($d in @($setup, $publish)) { New-Item -ItemType Directory -Force -Path $d | Out-Null }
        [System.IO.File]::WriteAllText((Join-Path $setup $ManifestFileName), (& $fakeManifest $k1))
        [System.IO.File]::WriteAllText((Join-Path $setup 'OutlookAI.dll.manifest'), '<x/>')
        [System.IO.File]::WriteAllText((Join-Path $setup 'OutlookAI.dll'), 'not a real assembly')
        [System.IO.File]::WriteAllText((Join-Path $publish $ManifestFileName), (& $fakeManifest $k2))
        [System.IO.File]::WriteAllText((Join-Path $publish 'OutlookAI.dll.manifest'), '<x/>')
        [System.IO.File]::WriteAllText((Join-Path $publish 'OutlookAI.dll'), 'not a real assembly')
        New-Item -ItemType Directory -Force -Path (Join-Path $publish 'Application Files\OutlookAI_99_99_99_0') | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $publish 'Application Files\OutlookAI_99_99_99_0\OutlookAI.dll.deploy'), 'x')

        # A PC in miniature: registered at a build folder, the installed release and two build folders
        # trusted, another add-in's entry, no exemption.
        $uninstall = $L.UninstallRoot + '\' + $spec.UninstallKeyName
        Set-KeyValue $uninstall 'InstallLocation' 'String' ($setup + '\')
        Set-KeyValue $uninstall 'DisplayVersion' 'String' '3.0.1.321'
        $buildUrl = 'file:///C:/Source/SixFive7/OutlookAI/bin/Release/OutlookAI.vsto'
        Set-KeyValue $L.AddinKey 'Manifest' 'String' ($buildUrl + '|vstolocal')
        Set-KeyValue $L.AddinKey 'LoadBehavior' 'DWord' 3
        Set-KeyValue $L.AddinKey 'FriendlyName' 'String' 'OutlookAI'
        Set-KeyValue $L.AddinKey 'Description' 'String' 'OutlookAI'
        $eSetup = (Add-InclusionEntry $L.InclusionKey (ConvertTo-InclusionUrl (Join-Path $setup $ManifestFileName)) $k1).Name
        $first = (Add-InclusionEntry $L.InclusionKey $buildUrl $k2).Name
        $second = Add-InclusionEntry $L.InclusionKey ($buildUrl.Replace('/C:/', '/c:/')) $k1
        $eRelease = $second.Name
        $eDebug = (Add-InclusionEntry $L.InclusionKey 'file:///C:/Source/SixFive7/OutlookAI/bin/Debug/OutlookAI.vsto' $k1).Name
        $eOther = (Add-InclusionEntry $L.InclusionKey 'file:///C:/Users/u/source/repos/Other/bin/Debug/Other.vsto' $k2).Name
        Assert-SelfTestEqual 'a second entry for the same URL (another case) replaces the first, as the runtime does' "$first|1" ("{0}|{1}" -f ($second.Removed -join ','), @(Get-InclusionEntries $L.InclusionKey | Where-Object { Test-SameInclusionUrl $_.Url $buildUrl }).Count)

        $s0 = Get-StatusReport -Layout $L -Spec $spec -DevRoot $devRoot
        Assert-SelfTestEqual 'status: registered at a build folder' 'build-folder' $s0.Class
        Assert-SelfTestEqual 'status: the installed release is found from its uninstall entry' '3.0.1.321' $s0.Installed.DisplayVersion
        Assert-SelfTestEqual 'status: the installed release loads without a prompt' $true $s0.InstalledTrust.Trusted
        Assert-SelfTestEqual 'status: another add-in''s entry is counted, not listed' 1 $s0.OtherAddinEntries

        # Guard 3's repair: a build that pointed the registration at itself and trusted itself. The binary
        # value is somebody's own, and no kind this script writes.
        $thisBuild = 'C:\w\.work\switch-addin-build\x'
        $own = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($L.AddinKey, $true)
        try { $own.SetValue('Theirs', [byte[]](1, 2, 255), [Microsoft.Win32.RegistryValueKind]::Binary) } finally { $own.Close() }
        $beforeBuild = Get-RegistryLines -Keys @($L.AddinKey)
        Set-KeyValue $L.AddinKey 'Manifest' 'String' 'file:///C:/w/.work/switch-addin-build/x/source/bin/Release/OutlookAI.vsto|vstolocal'
        Set-KeyValue $L.AddinKey 'LoadBehavior' 'DWord' 2
        Set-KeyValue $L.AddinKey 'Extra' 'String' 'added by a build'
        $null = Add-InclusionEntry $L.InclusionKey 'file:///C:/w/.work/switch-addin-build/x/source/bin/Release/OutlookAI.vsto' $k2
        Restore-AddinRegistration -BeforeLines $beforeBuild -KeyPath $L.AddinKey -BuildDirectory $thisBuild
        Assert-SelfTestEqual 'guard 3 repair: the registration is put back value for value' (($beforeBuild) -join ';') ((Get-RegistryLines -Keys @($L.AddinKey)) -join ';')
        # Somebody else's change while a build ran: a release that was installed, or this script's own switch.
        $installedMeanwhile = New-Layout -ScratchRoot "$scratchKey\meanwhile"
        Set-KeyValue $installedMeanwhile.AddinKey 'Manifest' 'String' 'file:///C:\u\Setup\OutlookAI.vsto|vstolocal'
        Set-KeyValue $installedMeanwhile.AddinKey 'LoadBehavior' 'DWord' 3
        foreach ($earlier in @(@(), @("HKCU\$($installedMeanwhile.AddinKey)|<key>", "HKCU\$($installedMeanwhile.AddinKey)|Manifest=String:file:///C:\u\DevBuilds\x\OutlookAI.vsto|vstolocal"))) {
            Restore-AddinRegistration -BeforeLines $earlier -KeyPath $installedMeanwhile.AddinKey -BuildDirectory $thisBuild
            $kept = Get-KeyValues $installedMeanwhile.AddinKey
            Assert-SelfTestEqual "guard 3 repair: a registration that names no build stays as somebody set it, with $($earlier.Count) line(s) before" 'file:///C:\u\Setup\OutlookAI.vsto|vstolocal|3' ('{0}|{1}' -f $kept['Manifest'].Data, $kept['LoadBehavior'].Data)
        }
        Set-KeyValue $installedMeanwhile.AddinKey 'Manifest' 'String' "file:///$thisBuild\OutlookAI.vsto|vstolocal"
        Restore-AddinRegistration -BeforeLines @() -KeyPath $installedMeanwhile.AddinKey -BuildDirectory $thisBuild
        Assert-SelfTestEqual 'guard 3 repair: a registration only the build made goes' $true ($null -eq (Get-KeyValues $installedMeanwhile.AddinKey))
        $gone = @(Remove-BuildTrustFootprints -InclusionKey $L.InclusionKey -BuildDirectory $thisBuild)
        Assert-SelfTestEqual 'guard 3 repair: the trust entry naming the build directory is removed, and only it' '1 4' ("{0} {1}" -f $gone.Count, @(Get-InclusionEntries $L.InclusionKey).Count)

        # Install a dev build from a (fake) publish folder.
        $prov = [pscustomobject]@{ Commit = ('a' * 40); Ref = 'HEAD'; Subject = 'self-test'; BuiltUtc = [DateTime]::UtcNow.ToString('o'); HostProof = [ordered]@{ linesCompared = 0 } }
        $inst = Install-DevBuild -Layout $L -Spec $spec -PublishDir $publish -SigningKeyXml $k2 -DevRoot $devRoot -FolderName 'selftest-build' -Provenance $prov -ExpectedDllVersion ''
        $devVsto = Join-Path (Join-Path $devRoot 'selftest-build') $ManifestFileName
        $reg = Get-KeyValues $L.AddinKey
        Assert-SelfTestEqual 'install: Manifest names the DevBuilds copy, in the installer''s spelling' ('file:///' + $devVsto + '|vstolocal') $reg['Manifest'].Data
        Assert-SelfTestEqual 'install: LoadBehavior is a DWORD 3' 'DWord 3' ("{0} {1}" -f $reg['LoadBehavior'].Kind, $reg['LoadBehavior'].Data)
        Assert-SelfTestEqual 'install: FriendlyName and Description are the installer''s' 'OutlookAI|OutlookAI' ("{0}|{1}" -f $reg['FriendlyName'].Data, $reg['Description'].Data)
        Assert-SelfTestEqual 'install: the whole publish tree was copied' $true (Test-Path -LiteralPath (Join-Path (Join-Path $devRoot 'selftest-build') 'Application Files\OutlookAI_99_99_99_0\OutlookAI.dll.deploy'))
        $entry = @(Get-InclusionEntries $L.InclusionKey | Where-Object { $_.Name -eq $inst.TrustEntry })
        Assert-SelfTestEqual 'install: one trust entry for the copy''s URL' (ConvertTo-InclusionUrl $devVsto) ($entry | ForEach-Object { $_.Url })
        Assert-SelfTestEqual 'install: with the build''s key' $true (Test-SameRsaKey ($entry | ForEach-Object { $_.PublicKey }) $k2)
        $dnd = @(Get-DoNotDisableChanges $L $spec)
        Assert-SelfTestEqual 'install: the missing exemption was written' 0 @($dnd | Where-Object { -not $_.Same }).Count
        Assert-SelfTestEqual 'install: HKCU\Software\OutlookAI was never written' $false (Test-Path -LiteralPath ("Registry::HKEY_CURRENT_USER\" + $L.Prefix + 'Software\OutlookAI'))
        $rec = Get-Content -LiteralPath $inst.Record -Raw | ConvertFrom-Json
        Assert-SelfTestEqual 'record: status registered' 'registered' $rec.status
        Assert-SelfTestEqual 'record: it names the registration it replaced' ($buildUrl + '|vstolocal') $rec.replaced.values.Manifest.data
        Assert-SelfTestEqual 'record: and what that was' 'build-folder' $rec.replaced.was
        Assert-SelfTestEqual 'record: and the trust entry it wrote' $inst.TrustEntry $rec.trust.entry
        $s1 = Get-StatusReport -Layout $L -Spec $spec -DevRoot $devRoot
        Assert-SelfTestEqual 'status: now a dev build' 'dev-build' $s1.Class
        Assert-SelfTestEqual 'status: which loads without a prompt' $true $s1.Trust.Trusted
        Assert-SelfTestEqual 'status: and names its commit' ('a' * 40) $s1.Record.commit
        Assert-SelfTestThrows 'install: the same folder is never reused' { Install-DevBuild -Layout $L -Spec $spec -PublishDir $publish -SigningKeyXml $k2 -DevRoot $devRoot -FolderName 'selftest-build' -Provenance $prov -ExpectedDllVersion '' } 'already exists'
        Assert-SelfTestThrows 'install: a build signed by another key is refused' { Install-DevBuild -Layout $L -Spec $spec -PublishDir $publish -SigningKeyXml $k1 -DevRoot $devRoot -FolderName 'selftest-other' -Provenance $prov -ExpectedDllVersion '' } 'not signed by'
        New-Item -ItemType Directory -Force -Path (Join-Path $publish 'McpServer') | Out-Null
        Assert-SelfTestThrows 'install: a build that carries the MCP server is refused' { Install-DevBuild -Layout $L -Spec $spec -PublishDir $publish -SigningKeyXml $k2 -DevRoot $devRoot -FolderName 'selftest-mcp' -Provenance $prov -ExpectedDllVersion '' } 'McpServer'
        Remove-Item -LiteralPath (Join-Path $publish 'McpServer') -Recurse -Force

        # A PC with no installed release, and a folder written from where PowerShell stands.
        $bare = New-Layout -ScratchRoot "$scratchKey\bare"
        Push-Location -LiteralPath $scratchDir
        try { $null = Install-DevBuild -Layout $bare -Spec $spec -PublishDir $publish -SigningKeyXml $k2 -DevRoot 'DevRelative' -FolderName 'selftest-relative' -Provenance $prov -ExpectedDllVersion '' }
        finally { Pop-Location }
        $whole = Join-Path $scratchDir 'DevRelative\selftest-relative\OutlookAI.vsto'
        $bareStatus = Get-StatusReport -Layout $bare -Spec $spec -DevRoot (Join-Path $scratchDir 'DevRelative')
        Assert-SelfTestEqual 'install: a relative folder is registered and trusted by its whole path' ("file:///$whole|vstolocal", $true) @($bareStatus.ManifestValue, $bareStatus.Trust.Trusted)
        Assert-SelfTestEqual 'status: with no installed release it says what -Restore needs, as -Restore itself does' $true (Get-StatusVerdict $bareStatus).Contains('-Restore cannot run yet: there is no installed release')
        Assert-SelfTestEqual 'status: with one it names -Restore' $true (Get-StatusVerdict $s1).Contains('-Restore -Execute puts the installed release back.')

        # An installed release that lacks its DLL is nothing to go back to.
        $scratchBefore = Get-RegistryLines -Keys @($scratchKey)
        Move-Item -LiteralPath (Join-Path $setup 'OutlookAI.dll') -Destination (Join-Path $scratchDir 'away.dll')
        Assert-SelfTestThrows 'restore refuses an installed release that Outlook could not load' { Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot -Apply } 'lacks OutlookAI.dll'
        Assert-SelfTestEqual 'and leaves the working dev build and its trust as they were' (($scratchBefore) -join ';') ((Get-RegistryLines -Keys @($scratchKey)) -join ';')
        Set-KeyValue $bare.AddinKey 'Manifest' 'String' "file:///$setup\OutlookAI.vsto|vstolocal"
        Assert-SelfTestEqual 'status: a registered folder without the DLL is broken' $true (Get-StatusVerdict (Get-StatusReport -Layout $bare -Spec $spec -DevRoot $devRoot)).StartsWith('BROKEN: the registered folder lacks OutlookAI.dll,')
        Move-Item -LiteralPath (Join-Path $scratchDir 'away.dll') -Destination (Join-Path $setup 'OutlookAI.dll')

        # Restore: the dry run first, which must write nothing.
        $scratchBefore = Get-RegistryLines -Keys @($scratchKey)
        $plan = Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot
        Assert-SelfTestEqual 'restore dry run: writes nothing' (($scratchBefore) -join ';') ((Get-RegistryLines -Keys @($scratchKey)) -join ';')
        Assert-SelfTestEqual 'restore dry run: one registration value to change' 'Manifest' (($plan.Changes.Values | Where-Object { -not $_.Same } | ForEach-Object { $_.Name }) -join ',')
        Assert-SelfTestEqual 'restore dry run: the dev build''s trust entry goes' $inst.TrustEntry (($plan.Remove | ForEach-Object { $_.Name }) -join ',')
        Assert-SelfTestEqual 'restore dry run: the build folders'' entries stay without -RemoveBuildTrust' 3 $plan.Keep.Count
        $done = Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot -Apply
        $reg = Get-KeyValues $L.AddinKey
        Assert-SelfTestEqual 'restore: Manifest is the installed release, exactly as Inno writes it' ('file:///' + $setup + '\OutlookAI.vsto|vstolocal') $reg['Manifest'].Data
        Assert-SelfTestEqual 'restore: the dev build''s trust entry is gone' 0 @(Get-InclusionEntries $L.InclusionKey | Where-Object { $_.Name -eq $inst.TrustEntry }).Count
        Assert-SelfTestEqual 'restore: the installed release''s, the build folders'' and the other add-in''s entries stay' 4 @(Get-InclusionEntries $L.InclusionKey).Count
        Assert-SelfTestEqual 'restore: the audit record was written' $true ([bool]$done.Audit -and (Test-Path -LiteralPath $done.Audit))
        Assert-SelfTestEqual 'restore: the dev build''s own record says restored' 'restored' (Get-Content -LiteralPath $inst.Record -Raw | ConvertFrom-Json).status
        $s2 = Get-StatusReport -Layout $L -Spec $spec -DevRoot $devRoot
        Assert-SelfTestEqual 'status: the installed release again' 'installed' $s2.Class
        Assert-SelfTestEqual 'status: loading without a prompt' $true $s2.Trust.Trusted
        $again = Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot -Apply
        Assert-SelfTestEqual 'restore again: nothing left to change' 0 $again.Changes.Pending
        $withBuild = Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot -RemoveBuildTrustEntries -Apply
        Assert-SelfTestEqual '-RemoveBuildTrust: removes bin\Release and bin\Debug' (@($eRelease, $eDebug) | Sort-Object) (@($withBuild.Remove | ForEach-Object { $_.Name }) | Sort-Object)
        $left = @(Get-InclusionEntries $L.InclusionKey | ForEach-Object { $_.Name } | Sort-Object)
        Assert-SelfTestEqual '-RemoveBuildTrust: keeps the installed release''s and never touches another add-in''s' (@($eSetup, $eOther) | Sort-Object) $left

        Remove-KeyTree $uninstall
        Assert-SelfTestThrows 'restore refuses with no uninstall entry' { Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot } 'no installed release'
        Set-KeyValue $uninstall 'InstallLocation' 'String' ($scratchDir + '\NotThere\')
        Assert-SelfTestThrows 'restore refuses when the installed manifest is missing' { Invoke-Restore -Layout $L -Spec $spec -DevRoot $devRoot } 'lacks OutlookAI.vsto'
    }
    finally {
        $script:SelfTestActive = $false
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($scratchKey, $false)
        $parent = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($SelfTestRootRel, $false)
        if ($null -ne $parent) {
            $empty = ($parent.SubKeyCount -eq 0 -and $parent.ValueCount -eq 0)
            $parent.Close()
            if ($empty) { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($SelfTestRootRel, $false) }
        }
        if (Test-Path -LiteralPath $scratchDir) { Remove-Item -LiteralPath $scratchDir -Recurse -Force }
        $selfRoot = $WorkRoot + '-selftest'
        if ((Test-Path -LiteralPath $selfRoot) -and @(Get-ChildItem -LiteralPath $selfRoot -Force).Count -eq 0) { Remove-Item -LiteralPath $selfRoot -Force }
    }
    Assert-SelfTestEqual 'the scratch key is gone' $false (Test-Path -LiteralPath ("Registry::HKEY_CURRENT_USER\$scratchKey"))
    Assert-SelfTestEqual 'the scratch folder is gone' $false (Test-Path -LiteralPath $scratchDir)
    $realAfter = Get-RegistryLines -Keys $realKeys
    $realDiff = Compare-HostSnapshot -Before $realBefore -After $realAfter
    Assert-SelfTestEqual "the REAL registration, trust, uninstall and exemption keys are identical ($(@($realBefore).Count) lines)" $true $realDiff.Same

    Write-Host ''
    Write-Host 'NOT COVERED HERE. Only a real run can settle these:'
    Write-Host '  * that a build succeeds and leaves the host unchanged     (-BuildOnly settles it)'
    Write-Host '  * that Outlook loads the registered dev build with no trust prompt, at its next start'
    Write-Host '  * that Outlook loads the installed release again after -Restore'
    return (Complete-SelfTest)
}
