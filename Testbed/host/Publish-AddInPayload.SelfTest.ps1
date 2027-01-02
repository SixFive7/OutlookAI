# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Publish-AddInPayload.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions, and looks up in the script's text what it cannot run. Nothing is built, and nothing is written outside a scratch folder.
#>

# $ScriptPath is the script it tests. Returns 0 when every check held.
function Invoke-SelfTest([string] $ScriptPath) {
    Start-SelfTest

    # Compared with -ceq and searched with String.Contains, never with -like: a bracket in a -like
    # pattern is a character class, and such a check passes on text it does not hold.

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
    Assert-SelfTestEqual 'every version that starts with 99 is a developer build to the add-in, so no release' 'True|True|False' ('{0}|{1}|{2}' -f (Test-IsDeveloperVersion '99.99.99.0'), (Test-IsDeveloperVersion '99.0.0.1'), (Test-IsDeveloperVersion '3.2.0.1100'))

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

    # Against the real VSTO targets, when this machine has them: every attribute the targets pass each
    # writing task must be declared by its stand-in, or MSBuild refuses the call. -CompareInstalledTargets
    # makes the same comparison, and fails where this skips.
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
    Write-Host '== the comparison with the VSTO targets, on made-up ones - runs everywhere =='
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
    Assert-SelfTestEqual 'the build restores OutlookAI.Core.AddIn first' $true ($args1 -contains '/restore')
    Assert-SelfTestEqual 'a testbed build sets no Version property - OutlookAI.Core.AddIn keeps the developer version' 0 @($args1 | Where-Object { $_.StartsWith('/p:Version=') }).Count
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
    Assert-SelfTestEqual 'the add-in of this repository has none, in every file its project compiles' '' "$(Assert-NoFormRegion -ProjectPath (Join-Path $RepoRoot 'OutlookAI.csproj'))"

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
    Assert-SelfTestEqual 'the entries the PC had before are not a footprint' 0 (Find-BuildFootprint -Lines $before -BuildDirectory 'C:\w\.work\testbed-addin-payload' -Thumbprint 'FFFF' -ModulusBase64 'ZZZZ').Count
    $sets = Compare-HostSnapshot -Before @('b', 'a', 'a', $null, 'C') -After @('c', 'a', 'd', 'b')
    Assert-SelfTestEqual 'order, a line said twice, case and an empty line are no difference' 'd|' ('{0}|{1}' -f ($sets.Added -join ','), ($sets.Removed -join ','))

    Write-Host ''
    Write-Host '== the payload manifest =='
    $okManifest = [pscustomobject]@{
        commit      = ('a' * 40)
        version     = '99.99.99.0'
        installer   = [pscustomobject]@{ file = 'OutlookAI-v99.99.99.0.exe'; sha256 = ('A' * 64) }
        addin       = [pscustomobject]@{ 'OutlookAI.dll' = ('B' * 64); 'OutlookAI.vsto' = ('C' * 64); 'OutlookAI.dll.manifest' = ('D' * 64) }
        signing     = [pscustomobject]@{ publicKeyXml = '<RSAKeyValue><Modulus>AA==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' }
        vstoRuntime = [pscustomobject]@{ sha256 = $VstoRuntimeSha256 }
        contract    = [pscustomobject]@{ 'McpServer/OutlookAI.Core.AddIn/AddInServerContract.cs' = ('E' * 64); 'McpServer/OutlookAI.Core.AddIn/OfficeSettingKeys.cs' = ('F' * 64) }
    }
    Assert-SelfTestEqual 'a complete manifest has no problems' 0 (Test-PayloadManifestShape $okManifest $VstoRuntimeSha256 $ContractFiles).Count
    $bad = $okManifest.PSObject.Copy()
    $bad.commit = 'HEAD'
    Assert-SelfTestEqual 'a symbolic ref is not a commit' $true ((Test-PayloadManifestShape $bad $VstoRuntimeSha256 $ContractFiles) -join ' ').Contains('commit:')
    $bad = $okManifest.PSObject.Copy()
    $bad.contract = [pscustomobject]@{ 'McpServer/OutlookAI.Core.AddIn/AddInServerContract.cs' = ('E' * 64) }
    Assert-SelfTestEqual 'a manifest without every contract hash is refused' $true ((Test-PayloadManifestShape $bad $VstoRuntimeSha256 $ContractFiles) -join ' ').Contains('contract.McpServer/OutlookAI.Core.AddIn/OfficeSettingKeys.cs')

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
    Write-Host '== the licence notices of the payload =='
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
    Assert-SelfTestEqual 'OutlookAI''s own deployment copies need no notice' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\OutlookAI.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\OutlookAI.Core.AddIn.dll.deploy') -NoticesText '').Count
    $realNotices = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'THIRD-PARTY-NOTICES.txt'))
    Assert-SelfTestEqual 'the repository''s notices name the files every add-in payload carries' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('Microsoft.Office.Tools.Common.v4.0.Utilities.dll', 'Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll', 'Application Files\OutlookAI_3_1_1_900\Microsoft.Office.Tools.Common.v4.0.Utilities.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll.deploy') -NoticesText $realNotices).Count
    Assert-SelfTestEqual 'and RegisterAI at the release this script pins, in the list and in the text under it' 'True|True' ('{0}|{1}' -f [regex]::IsMatch($realNotices, ('(?m)^  RegisterAI\\RegisterAI\.exe +RegisterAI ' + [regex]::Escape($RegisterAiVersion) + ' ')), $realNotices.Contains("release $RegisterAiVersion of"))
    Assert-SelfTestEqual 'an installer that puts the notices in OutlookAI''s folder carries them' $true (Test-InstallerCarriesNotices -InstallerText "[Files]`nSource: `"THIRD-PARTY-NOTICES.txt`"; DestDir: `"{app}`"; Flags: ignoreversion`n")
    Assert-SelfTestEqual 'one that does not put them there does not' $false (Test-InstallerCarriesNotices -InstallerText "[Files]`nSource: `"publish\*`"; DestDir: `"{app}`"`n")
    Assert-SelfTestEqual 'nor is one whose line for them is commented out' $false (Test-InstallerCarriesNotices -InstallerText "[Files]`n; Source: `"THIRD-PARTY-NOTICES.txt`"; DestDir: `"{app}`"`n")
    Assert-SelfTestEqual 'the repository''s Installer.iss puts them there' $true (Test-InstallerCarriesNotices -InstallerText ([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Installer.iss'))))

    Write-Host ''
    Write-Host '== the packages'' own notices, copied as they ship =='
    Assert-SelfTestEqual 'a package''s THIRD-PARTY-NOTICES.TXT is its notice file, in any case' 'True|True|True' ('{0}|{1}|{2}' -f (Test-PackageNoticeFileName 'THIRD-PARTY-NOTICES.TXT'), (Test-PackageNoticeFileName 'ThirdPartyNotices.txt'), (Test-PackageNoticeFileName 'third-party-notices.md'))
    Assert-SelfTestEqual 'its licence is not, nor a name that only starts so' 'False|False' ('{0}|{1}' -f (Test-PackageNoticeFileName 'LICENSE.TXT'), (Test-PackageNoticeFileName 'THIRD-PARTY-NOTICES.TXT.bak'))
    Assert-SelfTestEqual 'a package built from a GitHub tree is named after the tree and its commit' 'dotnet-dotnet-297acf9.txt' (Get-NoticeCopyName -PackageId 'Microsoft.Extensions.Hosting' -Version '11.0.0' -RepositoryUrl 'https://github.com/dotnet/dotnet' -Commit '297acf930fb0f5c07fd4e51d78e521b4ad2e5d1f')
    Assert-SelfTestEqual 'a .git ending and a capital commit change nothing' 'dotnet-runtime-abcdef1.txt' (Get-NoticeCopyName -PackageId 'X' -Version '1.0.0' -RepositoryUrl 'https://github.com/dotnet/runtime.git' -Commit 'ABCDEF1234567')
    Assert-SelfTestEqual 'one that names no tree is named after itself' 'Lib.Two-4.7.1.txt' (Get-NoticeCopyName -PackageId 'Lib.Two' -Version '4.7.1' -RepositoryUrl '' -Commit '')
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
    Write-Host '== the notices name the version the installer carries =='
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
    foreach ($rest in @('', '   ')) {
        Assert-SelfTestEqual "a line with no source on it is reported, with $($rest.Length) spaces after the file" 'setup.exe is from Visual Studio, and the list says nothing' (@(Get-WrongNotices -Origins ([ordered]@{ 'setup.exe' = @('Visual Studio') }) -NoticesText "notices`n  setup.exe$rest`nVisual Studio`n") -join '|')
    }
    Assert-SelfTestEqual 'a file the list does not name at all is the other check''s' 0 @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Other.dll' = @('Other 1.0.0') }) -NoticesText $versionNotices).Count
    Assert-SelfTestEqual 'the repository''s notices name RegisterAI at the pinned version, and refuse it at another' '0|1' ('{0}|{1}' -f @(Get-WrongNotices -Origins ([ordered]@{ 'RegisterAI\RegisterAI.exe' = @("RegisterAI $RegisterAiVersion") }) -NoticesText $realNotices).Count, @(Get-WrongNotices -Origins ([ordered]@{ 'RegisterAI\RegisterAI.exe' = @('RegisterAI 99.0.0') }) -NoticesText $realNotices).Count)

    # Real files, in a scratch directory under %TEMP% that is removed afterwards: these cases are about
    # reading a package folder and its .nuspec.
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

        Write-Host ''
        Write-Host '== what the project compiles, pinned files and the last build''s tree - real files too =='
        $region = Join-Path $scratch 'project'
        New-Item -ItemType Directory -Force -Path (Join-Path $region 'Regions\Deep') | Out-Null
        $regionProject = Join-Path $region 'OutlookAI.csproj'
        [System.IO.File]::WriteAllText($regionProject, '<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003"><ItemGroup><Compile Include="Regions\Deep\Region.cs"><SubType>x</SubType></Compile></ItemGroup></Project>')
        Assert-SelfTestThrows 'a compiled file that cannot be read stops the build' { Assert-NoFormRegion -ProjectPath $regionProject } 'Regions\Deep\Region.cs'
        [System.IO.File]::WriteAllText((Join-Path $region 'Regions\Deep\Region.cs'), 'class A { }')
        Assert-SelfTestEqual 'one without a form region does not' '' "$(Assert-NoFormRegion -ProjectPath $regionProject)"
        [System.IO.File]::WriteAllText((Join-Path $region 'Regions\Deep\Region.cs'), '[FormRegionMessageClass("IPM.Note")] class A { }')
        Assert-SelfTestThrows 'a form region is found in any folder the project compiles from' { Assert-NoFormRegion -ProjectPath $regionProject } 'declares an Outlook form region'
        [System.IO.File]::WriteAllText($regionProject, '<Project />')
        Assert-SelfTestThrows 'a project that compiles nothing says nothing about form regions' { Assert-NoFormRegion -ProjectPath $regionProject } 'names no file to compile'

        $staged = Join-Path $scratch 'another name.exe'
        $redist = Join-Path $scratch 'tree\Redist\vstor_redist.exe'
        [System.IO.File]::WriteAllText($staged, 'the pinned bytes')
        $pin = (Get-FileHash -LiteralPath $staged -Algorithm SHA256).Hash
        Copy-PinnedFile -Path $staged -Destination $redist -Sha256 $pin
        Assert-SelfTestEqual 'a pinned file gets the name the installer knows, whatever it was staged as' 'the pinned bytes' ([System.IO.File]::ReadAllText($redist))
        [System.IO.File]::WriteAllText($staged, 'other bytes')
        Assert-SelfTestThrows 'and one that changed since it was checked stops the build' { Copy-PinnedFile -Path $staged -Destination $redist -Sha256 $pin } 'does not hash to the pin'

        $out = Join-Path $scratch 'out'
        New-Item -ItemType Directory -Force -Path (Join-Path $out 'source') | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $out 'source\mine.txt'), 'somebody''s own work')
        Assert-SelfTestThrows 'an -OutDir with somebody''s own source folder is refused' { Clear-BuildOutput -OutDir $out } 'Nothing was removed'
        Assert-SelfTestEqual 'and the folder is as it was' 'somebody''s own work|1' ('{0}|{1}' -f [System.IO.File]::ReadAllText((Join-Path $out 'source\mine.txt')), @(Get-ChildItem -LiteralPath $out).Count)
        $out = Join-Path $scratch 'out2'
        New-Item -ItemType Directory -Force -Path $out | Out-Null
        Clear-BuildOutput -OutDir $out
        foreach ($d in 'source', 'installer', 'stage') { New-Item -ItemType Directory -Force -Path (Join-Path $out $d) | Out-Null }
        foreach ($f in 'Source.zip', 'AddIn.zip', 'msbuild.log') { [System.IO.File]::WriteAllText((Join-Path $out $f), 'x') }
        Clear-BuildOutput -OutDir $out
        Assert-SelfTestEqual 'the last build of this script, a stopped one too, makes room for the next' 'msbuild.log,NoHostWrite.targets' ((Get-ChildItem -LiteralPath $out | ForEach-Object { $_.Name } | Sort-Object) -join ',')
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

    Write-Host '== the toolchain refusal belongs to the VSTO check (the script''s own syntax tree) =='
    # Lines put between `if ($vstoTargets.Count -gt 0)` and its else would bind the refusal to another
    # if, and then refuse a machine that has the targets and let through one that has none.
    $ownAst = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$null)
    $refusalIfs = @($ownAst.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.IfStatementAst] -and $null -ne $n.ElseClause -and
                $n.ElseClause.Extent.Text.Contains('vswhere found no VSTO build targets')
            }, $true))
    Assert-SelfTestEqual 'one if statement carries the no-VSTO-targets refusal in its else' 1 $refusalIfs.Count
    $refusalCondition = ''
    if ($refusalIfs.Count -eq 1) { $refusalCondition = $refusalIfs[0].Clauses[0].Item1.Extent.Text }
    Assert-SelfTestEqual 'and its condition is the VSTO targets count, not the release switch' '$vstoTargets.Count -gt 0' $refusalCondition
    # Whatever stops the build, guard 3's comparison after it still runs: the error is recorded and not thrown on.
    $buildTries = @($ownAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] -and $n.Body.Extent.Text.Contains('Build, with guards 1 and 2') }, $true))
    $catches = @($buildTries | ForEach-Object { $_.CatchClauses })
    Assert-SelfTestEqual 'an error in the build is recorded, and the host is compared all the same' '1|1|True|0' ('{0}|{1}|{2}|{3}' -f $buildTries.Count, $catches.Count, (($catches | ForEach-Object { $_.Extent.Text }) -join '').Contains('$buildProblems +='), @($catches | ForEach-Object { $_.FindAll({ param($n) $n -is [System.Management.Automation.Language.ThrowStatementAst] }, $true) }).Count)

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
