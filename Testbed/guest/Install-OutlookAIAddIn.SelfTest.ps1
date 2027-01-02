# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Install-OutlookAIAddIn.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions with made-up input, reads from the script's text what each phase can reach, and looks up
    in this repository the source lines that the script relies on. It installs nothing and starts no Outlook.
#>

# The source lines the script relies on. A check fails when one of them is not there any more.
function Get-ContractChecks {
    return @(
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string AppKeyPath = @"Software\OutlookAI";'; Why = "the add-in's own key, which the two below are under" }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string TuningKeyPath = AppKeyPath + @"\Tuning";'; Why = "the tests read HKCU\$TuningKey" }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string TuningInitializedValueName = "Initialized";'; Why = 'Initialized -> tuning.managed' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string TuningEnabledValueName = "Enabled";'; Why = 'Enabled -> tuning.enabled' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string TuningLastReconcileUtcValueName = "LastReconcileUtc";'; Why = 'LastReconcileUtc -> tuning.lastReconcileUtc' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string TuningPolicyConflictsValueName = "PolicyConflicts";'; Why = 'PolicyConflicts is reported' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string TuningNeedsAdministratorValueName = "NeedsAdministrator";'; Why = 'NeedsAdministrator is reported' }
        @{ File = 'McpServer\OutlookAI.Core\Services\HealthReporting.cs'; Needle = 'string? needsAdministrator = readValue(AddInServerContract.TuningNeedsAdministratorValueName) as string;'; Why = 'and read as a string, as here' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string McpKeyPath = AppKeyPath + @"\Mcp";'; Why = 'the registration status is read here' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'; Needle = 'public const string McpLastReconcileUtcValueName = "LastReconcileUtc";'; Why = 'the add-in''s second startup marker, Mcp\LastReconcileUtc' }
        @{ File = 'Services\McpRegistrationService.cs'; Needle = 'WindowsRegistry.Live.TryWrite(AddInServerContract.McpKeyPath, AddInServerContract.McpLastReconcileUtcValueName, utc.ToString("o", CultureInfo.InvariantCulture));'; Why = 'written at every start, once the reconcile of the apps is done, failed or not, as a round-trip UTC time' }
        @{ File = 'ThisAddIn.cs'; Needle = 'Task.Run(() => McpRegistrationService.ReconcileClients(McpClientPass.Launch));'; Why = 'and that reconcile runs at every startup' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\TuningReconciler.cs'; Needle = 'public const string DesiredKeyPath = TuningKeyPath + @"\Desired";'; Why = 'the tuning walk is read from Tuning\Desired' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\TuningReconciler.cs'; Needle = 'public const string AppliedKeyPath = TuningKeyPath + @"\Applied";'; Why = 'and Tuning\Applied' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\TuningReconciler.cs'; Needle = 'result.NeedsAdministrator.Add(entry.Id);'; Why = 'a value Windows refuses for lack of rights is skipped and listed, and the walk goes on' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\TuningReconciler.cs'; Needle = 'WriteBookkeeping(store, result, isStartup, utcNow);'; Why = 'and the bookkeeping, LastReconcileUtc last, is written whatever the walk met' }
        @{ File = 'McpServer\OutlookAI.Core\Services\HealthReporting.cs'; Needle = 'if (value is int number)'; Why = 'only a REG_DWORD counts as a bool' }
        @{ File = 'McpServer\OutlookAI.Core\Services\HealthReporting.cs'; Needle = 'if (AsBool(readValue(AddInServerContract.TuningInitializedValueName)) != true)'; Why = 'managed rests on Initialized alone' }
        @{ File = 'McpServer\OutlookAI.Core\Services\HealthReporting.cs'; Needle = 'LastReconcileUtc = readValue(AddInServerContract.TuningLastReconcileUtcValueName) as string,'; Why = 'LastReconcileUtc must be a string' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\TuningReconciler.cs'; Needle = 'store.Write(TuningKeyPath, AddInServerContract.TuningInitializedValueName, 1);'; Why = 'the add-in writes Initialized as a DWORD' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\TuningReconciler.cs'; Needle = 'string stamp = DateTime.SpecifyKind(utcNow, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture);'; Why = 'freshness parses a round-trip UTC timestamp' }
        @{ File = 'Services\OutlookTuningService.cs'; Needle = 'TuningReconciler.Reconcile(Store, Catalog, isStartup, DateTime.UtcNow);'; Why = 'stamped with the time of THIS reconcile' }
        @{ File = 'McpServer\OutlookAI.Core.AddIn\OfficeSettingKeys.cs'; Needle = 'public const string OfficeVersion = "16.0";'; Why = 'the version Outlook keeps its settings under' }
        @{ File = 'Installer.iss'; Needle = 'Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\OutlookAI.vsto|vstolocal"'; Why = 'the registration this verifies' }
        @{ File = 'Installer.iss'; Needle = 'ValueName: "LoadBehavior"; ValueData: "3"'; Why = 'LoadBehavior 3' }
        @{ File = 'Installer.iss'; Needle = 'Root: HKCU; Subkey: "Software\OutlookAI"; ValueType: string; ValueName: "InstallDir"; ValueData: "{app}"'; Why = 'InstallDir locates {app}' }
        @{ File = 'Installer.iss'; Needle = 'DefaultDirName={localappdata}\{#MyAppName}\Setup'; Why = 'per-user install location' }
        @{ File = 'Installer.iss'; Needle = 'PrivilegesRequired=lowest'; Why = 'per-user, so every key is this user''s' }
        @{ File = 'Installer.iss'; Needle = 'if IsNetFramework48Installed and (not IsVstoInstalled) then'; Why = 'the runtime step' }
        @{ File = 'Installer.iss'; Needle = "RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'Version', version)"; Why = 'the runtime is detected by the 32-bit v4R key, as here' }
        @{ File = 'Installer.iss'; Needle = 'certutil.exe''), ExpandConstant(''-f -user -addstore TrustedPublisher'; Why = 'the installer imports the certificate for this user' }
        @{ File = 'Installer.iss'; Needle = 'Subkey: "Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"; ValueType: dword; ValueName: "OutlookAI"'; Why = 'the slow-add-in exemption' }
        @{ File = 'AddInAutomation.cs'; Needle = 'bool GetRestartNeeded();'; Why = 'the call INTO the add-in the first run makes' }
        @{ File = 'McpServer\OutlookAI.McpServer.Tests\T3\LiveTruncationAndHealthTests.cs'; Needle = 'Assert.True(report.GetProperty("tuning").GetProperty("managed").GetBoolean());'; Why = 'what LiveTruncationAndHealthTests asserts' }
        @{ File = 'McpServer\OutlookAI.McpServer.Tests\T2\LiveHealthTests.cs'; Needle = 'Assert.True(report.Tuning.Managed);'; Why = 'what LiveHealthTests asserts' }
        @{ File = 'McpServer\OutlookAI.McpServer.Tests\T2\LiveHealthTests.cs'; Needle = 'Assert.True(report.Tuning.Enabled);'; Why = 'what LiveHealthTests asserts' }
        @{ File = 'McpServer\OutlookAI.McpServer.Tests\T2\LiveHealthTests.cs'; Needle = 'Assert.NotNull(report.Tuning.LastReconcileUtc);'; Why = 'what LiveHealthTests asserts' }
        @{ File = 'McpServer\OutlookAI.McpServer.Tests\T2\LiveUiSearchBackendTests.cs'; Needle = 'policyValue.HasValue ? Array.Empty<string>() : new[] { HealthReporting.OutlookSearchKeys.User },'; Why = 'a POLICY value leaves that test nothing to flip: PROVED NOTHING on this guest, a failure on a Production profile' }
    )
}

# $ScriptPath is the script it tests. Returns the exit code, 0 when every check held.
function Invoke-SelfTest([string] $ScriptPath) {
    Start-SelfTest
    # String.Contains and -ceq, never -like, which reads [ and ] as a pattern.
    function V([string] $kind, $data) { return @{ Kind = $kind; Data = $data } }

    Write-Host '== the guard =='
    Assert-SelfTestEqual 'vmadmin on OAI-INDEXED passes' $true (Test-GuestIdentity -UserName 'vmadmin' -ComputerName 'OAI-INDEXED' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'the maintainer workstation is refused' $false (Test-GuestIdentity -UserName 'devuser' -ComputerName 'DEV-PC' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'vmadmin on a non-guest name is refused' $false (Test-GuestIdentity -UserName 'vmadmin' -ComputerName 'DEV-PC' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'the right name as another user is refused' $false (Test-GuestIdentity -UserName 'devuser' -ComputerName 'OAI-INDEXED' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'an empty prefix is refused, never "matches everything"' $false (Test-GuestIdentity -UserName 'vmadmin' -ComputerName 'OAI-X' -Users @('vmadmin') -Prefix '')

    Write-Host ''
    Write-Host '== the installer switches =='
    $inno = Get-InnoArguments -SetupLog 'C:\OutlookAI-Q5\s.log'
    Assert-SelfTestEqual 'are exactly these' @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', '/NOCLOSEAPPLICATIONS', '/SP-', '/LOG="C:\OutlookAI-Q5\s.log"') $inno
    Assert-SelfTestEqual 'never merely /SILENT, which shows progress' $false ($inno -contains '/SILENT')

    Write-Host ''
    Write-Host '== the VSTO runtime version =='
    Assert-SelfTestEqual 'the pinned version is current' 0 (Compare-DottedVersion '10.0.60917' $VstoRuntimeVersion)
    Assert-SelfTestEqual 'what Office itself may bring is older' -1 (Compare-DottedVersion '10.0.60910' $VstoRuntimeVersion)
    Assert-SelfTestEqual 'a later one is newer' 1 (Compare-DottedVersion '10.0.60918' $VstoRuntimeVersion)
    Assert-SelfTestEqual 'a two-part pad compares' 0 (Compare-DottedVersion '10.0.60917.0' $VstoRuntimeVersion)
    Assert-SelfTestEqual 'absent is older than anything' -1 (Compare-DottedVersion '' $VstoRuntimeVersion)

    Write-Host ''
    Write-Host '== the trust entry URL =='
    Assert-SelfTestEqual 'from the installer''s registration, as the runtime wrote it on the host' 'file:///C:/Users/vmadmin/AppData/Local/OutlookAI/Setup/OutlookAI.vsto' (ConvertTo-InclusionUrl 'file:///C:\Users\vmadmin\AppData\Local\OutlookAI\Setup\OutlookAI.vsto|vstolocal')
    Assert-SelfTestEqual 'from a plain path' 'file:///C:/a/OutlookAI.vsto' (ConvertTo-InclusionUrl 'C:\a\OutlookAI.vsto')
    Assert-SelfTestEqual 'spaces stay literal, as the runtime writes them' 'file:///C:/a b/x.vsto' (ConvertTo-InclusionUrl 'file:///C:\a b\x.vsto|vstolocal')
    Assert-SelfTestEqual 'an already-normal URL is unchanged' 'file:///C:/a/x.vsto' (ConvertTo-InclusionUrl 'file:///C:/a/x.vsto')
    Assert-SelfTestEqual 'the same URL in another case is the same entry' $true (Test-SameInclusionUrl 'file:///c:/USERS/x.vsto' 'file:///C:/Users/x.vsto')
    Assert-SelfTestEqual 'a different folder is a different entry' $false (Test-SameInclusionUrl 'file:///C:/a/x.vsto' 'file:///C:/b/x.vsto')
    Assert-SelfTestEqual 'nothing is never a match' $false (Test-SameInclusionUrl '' 'file:///C:/a/x.vsto')

    Write-Host ''
    Write-Host '== the signing key =='
    $k1 = '<RSAKeyValue><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'
    $manifest = '<asmv1:assembly xmlns:asmv1="urn:schemas-microsoft-com:asm.v1"><Signature xmlns="http://www.w3.org/2000/09/xmldsig#"><KeyInfo><KeyValue><RSAKeyValue><Modulus>AAEC
AwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue></KeyValue></KeyInfo></Signature></asmv1:assembly>'
    Assert-SelfTestEqual 'read out of a signed manifest, namespace and line break ignored' $k1 (Get-ManifestSigningKeyXml -ManifestXml $manifest)
    Assert-SelfTestEqual 'the same key with a namespace and whitespace is the same key' $true (Test-SameRsaKey $k1 '<RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"> <Modulus>AAEC AwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>')
    Assert-SelfTestEqual 'a leading zero byte does not make a different key' $true (Test-SameRsaKey '<RSAKeyValue><Modulus>AQIDBA==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' '<RSAKeyValue><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>')
    Assert-SelfTestEqual 'a different modulus is a different key' $false (Test-SameRsaKey $k1 '<RSAKeyValue><Modulus>BBBBBBB=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>')
    Assert-SelfTestEqual 'a different exponent is a different key' $false (Test-SameRsaKey $k1 '<RSAKeyValue><Modulus>AAECAwQ=</Modulus><Exponent>Aw==</Exponent></RSAKeyValue>')
    Assert-SelfTestEqual 'garbage is never the same key' $false (Test-SameRsaKey $k1 'not xml')
    $threw = $false; try { $null = Get-ManifestSigningKeyXml '<a/>' } catch { $threw = $true }
    Assert-SelfTestEqual 'an unsigned manifest is refused' $true $threw

    Write-Host ''
    Write-Host '== what the tests read: the mirror of HealthReporting.ReadTuningState =='
    $good = @{ Initialized = (V 'DWord' 1); Enabled = (V 'DWord' 1); SearchEnabled = (V 'DWord' 1); CachingEnabled = (V 'DWord' 1)
               OstEnabled = (V 'DWord' 1); RestartNeeded = (V 'DWord' 1); PolicyConflicts = (V 'String' ''); LastReconcileUtc = (V 'String' '2026-09-24T12:00:00.0000000Z') }
    $v = Get-TuningView $good
    Assert-SelfTestEqual 'a first-run state is managed' $true $v.Managed
    Assert-SelfTestEqual 'and enabled' $true $v.Enabled
    Assert-SelfTestEqual 'and carries its reconcile time' '2026-09-24T12:00:00.0000000Z' $v.LastReconcileUtc
    Assert-SelfTestEqual 'an empty PolicyConflicts reads as none' $null $v.PolicyConflicts
    Assert-SelfTestEqual 'and the tests have nothing to fail on' 0 (Get-TestReadProblems $v).Count
    $v = Get-TuningView $null
    Assert-SelfTestEqual 'no key: not managed' $false $v.Managed
    Assert-SelfTestEqual 'no key: named as never having run' $true ((Get-TestReadProblems $v) -join ' ').Contains('has never run its tuning service')
    $bad = $good.Clone(); $bad['Initialized'] = (V 'QWord' 1)
    Assert-SelfTestEqual 'Initialized as a REG_QWORD 1 is NOT managed - AsBool takes an int only' $false (Get-TuningView $bad).Managed
    $bad = $good.Clone(); $bad['Initialized'] = (V 'String' '1')
    Assert-SelfTestEqual 'Initialized as the string "1" is NOT managed' $false (Get-TuningView $bad).Managed
    $bad = $good.Clone(); $bad['Initialized'] = (V 'DWord' 0)
    Assert-SelfTestEqual 'Initialized 0 is not managed' $false (Get-TuningView $bad).Managed
    Assert-SelfTestEqual 'and the problem names both tests' $true ((Get-TestReadProblems (Get-TuningView $bad)) -join ' ').Contains('LiveTruncationAndHealthTests')
    $bad = $good.Clone(); $bad.Remove('Initialized')
    Assert-SelfTestEqual 'no Initialized at all is not managed' $false (Get-TuningView $bad).Managed
    $bad = $good.Clone(); $bad['Enabled'] = (V 'DWord' 0)
    Assert-SelfTestEqual 'Enabled 0 fails LiveHealthTests only' $true ((Get-TestReadProblems (Get-TuningView $bad)) -join ' ').Contains('tuning.enabled is not true')
    $bad = $good.Clone(); $bad['Enabled'] = (V 'QWord' 1)
    Assert-SelfTestEqual 'Enabled as a REG_QWORD is not true' $null (Get-TuningView $bad).Enabled
    $bad = $good.Clone(); $bad.Remove('LastReconcileUtc')
    Assert-SelfTestEqual 'no LastReconcileUtc is a null the test fails on' $true ((Get-TestReadProblems (Get-TuningView $bad)) -join ' ').Contains('tuning.lastReconcileUtc is null')
    $bad = $good.Clone(); $bad['LastReconcileUtc'] = (V 'MultiString' @('2026-09-24T12:00:00Z'))
    Assert-SelfTestEqual 'LastReconcileUtc as a REG_MULTI_SZ is null - "as string" fails on string[]' $null (Get-TuningView $bad).LastReconcileUtc
    $bad = $good.Clone(); $bad['LastReconcileUtc'] = (V 'ExpandString' '2026-09-24T12:00:00Z')
    Assert-SelfTestEqual 'LastReconcileUtc as a REG_EXPAND_SZ is still a string' '2026-09-24T12:00:00Z' (Get-TuningView $bad).LastReconcileUtc
    $bad = $good.Clone(); $bad['PolicyConflicts'] = (V 'String' 'caching.policy.SyncWindowSetting')
    Assert-SelfTestEqual 'a real PolicyConflicts is reported' 'caching.policy.SyncWindowSetting' (Get-TuningView $bad).PolicyConflicts
    Assert-SelfTestEqual 'no NeedsAdministrator reads as none' $null (Get-TuningView $good).NeedsAdministrator
    $five = 'caching.policy.SyncWindowSetting;caching.policy.SyncWindowSettingDays;caching.policy.DownloadSharedFolders;caching.policy.CacheOthersMail;caching.policy.DisableSyncSliderForSharedMailbox'
    $na = $good.Clone(); $na['NeedsAdministrator'] = (V 'String' $five)
    Assert-SelfTestEqual 'NeedsAdministrator is reported as written' $five (Get-TuningView $na).NeedsAdministrator
    $na['NeedsAdministrator'] = (V 'String' '')
    Assert-SelfTestEqual 'an empty NeedsAdministrator reads as none' $null (Get-TuningView $na).NeedsAdministrator
    $na['NeedsAdministrator'] = (V 'String' $five)
    Assert-SelfTestEqual 'and it is not a problem either test fails on' 0 @(Get-TestReadProblems (Get-TuningView $na)).Count
    Assert-SelfTestEqual 'it becomes a note naming all five' $true ([string](Get-NeedsAdministratorNote (Get-TuningView $na))).Contains('5 value(s)')
    Assert-SelfTestEqual 'no list, no note' $null (Get-NeedsAdministratorNote (Get-TuningView $good))

    Write-Host ''
    Write-Host '== freshness =='
    $t0 = New-Object DateTime(2026, 9, 24, 12, 0, 0, [DateTimeKind]::Utc)
    Assert-SelfTestEqual 'written after the start is fresh' $true (Test-ReconcileFresh '2026-09-24T12:00:05.1234567Z' $t0).Fresh
    Assert-SelfTestEqual 'written within the second before is fresh' $true (Test-ReconcileFresh '2026-09-24T11:59:59.5000000Z' $t0).Fresh
    Assert-SelfTestEqual 'written an hour before is not' $false (Test-ReconcileFresh '2026-09-24T11:00:00.0000000Z' $t0).Fresh
    Assert-SelfTestEqual 'and says the add-in did not run during this start' $true (Test-ReconcileFresh '2026-09-24T11:00:00.0000000Z' $t0).Reason.Contains('did not run during it')
    Assert-SelfTestEqual 'an offset timestamp is compared in UTC' $true (Test-ReconcileFresh '2026-09-24T14:00:05.0000000+02:00' $t0).Fresh
    Assert-SelfTestEqual 'garbage does not parse' $false (Test-ReconcileFresh 'yesterday' $t0).Fresh
    Assert-SelfTestEqual 'absent is not fresh' $false (Test-ReconcileFresh '' $t0).Fresh

    Write-Host ''
    Write-Host '== the registration =='
    $dir = 'C:\Users\vmadmin\AppData\Local\OutlookAI\Setup'
    $reg = 'file:///C:\Users\vmadmin\AppData\Local\OutlookAI\Setup\OutlookAI.vsto|vstolocal'
    Assert-SelfTestEqual 'the installer''s own registration is clean' 0 (Get-RegistrationProblems -Manifest $reg -LoadBehavior 3 -InstallDir $dir).Count
    Assert-SelfTestEqual 'LoadBehavior 2 is a failed load, and says where the reason is' $true ((Get-RegistrationProblems -Manifest $reg -LoadBehavior 2 -InstallDir $dir) -join ' ').Contains('OutlookAI.vsto.log')
    Assert-SelfTestEqual 'LoadBehavior 0 is switched off' $true ((Get-RegistrationProblems -Manifest $reg -LoadBehavior 0 -InstallDir $dir) -join ' ').Contains('switched off')
    Assert-SelfTestEqual 'a build output registered instead is caught' $true ((Get-RegistrationProblems -Manifest 'file:///C:/Source/OutlookAI/bin/Release/OutlookAI.vsto|vstolocal' -LoadBehavior 3 -InstallDir $dir) -join ' ').Contains('not at the installed copy')
    Assert-SelfTestEqual 'a ClickOnce-style registration is caught' $true ((Get-RegistrationProblems -Manifest 'file:///C:\x\OutlookAI.vsto' -LoadBehavior 3 -InstallDir '') -join ' ').Contains('|vstolocal')
    Assert-SelfTestEqual 'a registration without the installer''s InstallDir is a problem, because then nothing looks at its files' $true ((Get-RegistrationProblems -Manifest $reg -LoadBehavior 3 -InstallDir '') -join ' ').Contains('has no InstallDir')
    Assert-SelfTestEqual 'no registration at all' $true ((Get-RegistrationProblems -Manifest '' -LoadBehavior $null -InstallDir $dir) -join ' ').Contains('nothing to load')

    Write-Host ''
    Write-Host '== Outlook''s hard-disable list =='
    $blob = [System.Text.Encoding]::Unicode.GetBytes('file:///C:/Users/vmadmin/AppData/Local/OutlookAI/Setup/OutlookAI.vsto|vstolocal')
    Assert-SelfTestEqual 'a blob naming the add-in is found' $true (Test-DisabledItemsMention @(, $blob))
    Assert-SelfTestEqual 'another add-in is not' $false (Test-DisabledItemsMention @(, ([System.Text.Encoding]::Unicode.GetBytes('SomeOtherAddin.dll'))))
    Assert-SelfTestEqual 'nothing is nothing' $false (Test-DisabledItemsMention @())

    Write-Host ''
    Write-Host '== the suite''s commit, from its zip comment =='
    $comment = 'fb19ccf494fe25460b985ed0f4cf0cc1435e3e40'
    $eocd = New-Object byte[] 22
    $eocd[0] = 0x50; $eocd[1] = 0x4B; $eocd[2] = 0x05; $eocd[3] = 0x06; $eocd[20] = [byte]$comment.Length; $eocd[21] = 0
    $zip = [byte[]](@(1, 2, 3, 4) + $eocd + [System.Text.Encoding]::ASCII.GetBytes($comment))
    Assert-SelfTestEqual 'the comment is the commit' $comment (Get-ZipComment $zip)
    $noComment = [byte[]](@(9, 9) + $eocd)
    $noComment[2 + 20] = 0
    Assert-SelfTestEqual 'a zip with no comment gives an empty one' '' (Get-ZipComment $noComment)
    Assert-SelfTestEqual 'not a zip gives nothing' $null (Get-ZipComment ([byte[]](1..40)))

    Write-Host ''
    Write-Host '== the payload manifest =='
    $okManifest = [pscustomobject]@{
        commit = ('a' * 40); version = '99.99.99.0'
        installer = [pscustomobject]@{ file = 'OutlookAI-v99.99.99.0.exe'; sha256 = ('A' * 64) }
        addin = [pscustomobject]@{ 'OutlookAI.dll' = ('B' * 64); 'OutlookAI.vsto' = ('C' * 64); 'OutlookAI.dll.manifest' = ('D' * 64) }
        signing = [pscustomobject]@{ publicKeyXml = $k1 }
    }
    Assert-SelfTestEqual 'a complete manifest is accepted' 0 (Test-PayloadManifestShape $okManifest).Count
    $bad = $okManifest.PSObject.Copy(); $bad.version = '3.1.0'
    Assert-SelfTestEqual 'a three-part version is refused' $true ((Test-PayloadManifestShape $bad) -join ' ').Contains('version:')
    $bad = $okManifest.PSObject.Copy(); $bad.installer = [pscustomobject]@{ file = 'x.exe'; sha256 = 'abc' }
    Assert-SelfTestEqual 'a short hash is refused' $true ((Test-PayloadManifestShape $bad) -join ' ').Contains('installer.sha256')

    Write-Host ''
    Write-Host '== the index exclusion, before and after =='
    $before = [pscustomobject]@{ PreventIndexingOutlook = 1; MapiRules = @('mapi16://{S-1-5-21-1}/ include=0'); SearchPolicyValue = $null }
    Assert-SelfTestEqual 'unchanged is unchanged' 0 (Compare-InteractionFacts $before $before).Count
    $after = [pscustomobject]@{ PreventIndexingOutlook = 1; MapiRules = @('mapi16://{S-1-5-21-1}/ include=1'); SearchPolicyValue = $null }
    Assert-SelfTestEqual 'a rule flipping back to included is caught' $true ((Compare-InteractionFacts $before $after) -join ' ').Contains('crawl-scope rules')
    $after = [pscustomobject]@{ PreventIndexingOutlook = $null; MapiRules = @('mapi16://{S-1-5-21-1}/ include=0'); SearchPolicyValue = $null }
    Assert-SelfTestEqual 'the policy going away is caught' $true ((Compare-InteractionFacts $before $after) -join ' ').Contains('PreventIndexingOutlook')
    $after = [pscustomobject]@{ PreventIndexingOutlook = 1; MapiRules = @('mapi16://{S-1-5-21-1}/ include=0'); SearchPolicyValue = 1 }
    Assert-SelfTestEqual 'a Search POLICY value appearing is caught' $true ((Compare-InteractionFacts $before $after) -join ' ').Contains('POLICY')

    Write-Host ''
    Write-Host '== the verdict =='
    $installedFacts = @{ Installed = $true; RegistrationProblems = @(); FileProblems = @(); TrustProblems = @(); RuntimeProblems = @(); ContractProblems = @()
                         DisabledItemHit = $false; ComProblems = @(); Notes = @(); Tuning = (Get-TuningView $good); RequireFresh = $false; Fresh = $false; FreshReason = ''
                         InstallRecordProblem = $null; RanSinceInstall = $null; RanSinceInstallReason = ''; ForbidReady = $false }
    $r = Get-AddInVerdict ([pscustomobject]$installedFacts)
    Assert-SelfTestEqual 'everything in place is READY' $VerdictReady $r.Verdict
    Assert-SelfTestEqual 'and exits 0' 0 $r.ExitCode
    $f = $installedFacts.Clone(); $f.Tuning = (Get-TuningView $null)
    $r = Get-AddInVerdict ([pscustomobject]$f)
    Assert-SelfTestEqual 'installed but never ran is its own verdict' $VerdictNeverRan $r.Verdict
    Assert-SelfTestEqual 'exiting 2' 2 $r.ExitCode
    $f = $installedFacts.Clone(); $f.Tuning = (Get-TuningView $null); $f.TrustProblems = @('no trust entry')
    Assert-SelfTestEqual 'never ran AND untrusted is BROKEN - the first load would prompt' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $f.RequireFresh = $true; $f.Fresh = $false; $f.FreshReason = 'stale'
    Assert-SelfTestEqual 'under -Phase FirstRun a stale state is BROKEN' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $f.DisabledItemHit = $true
    Assert-SelfTestEqual 'a hard-disabled add-in is BROKEN' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $bad = $good.Clone(); $bad['Enabled'] = (V 'DWord' 0); $f.Tuning = (Get-TuningView $bad)
    Assert-SelfTestEqual 'a state the tests would fail on is BROKEN' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $f.Installed = $false
    $r = Get-AddInVerdict ([pscustomobject]$f)
    Assert-SelfTestEqual 'not installed is its own verdict' $VerdictNotInstalled $r.Verdict
    Assert-SelfTestEqual 'exiting 3' 3 $r.ExitCode
    Assert-SelfTestEqual 'and naming both phases to run' $true ((($r.Notes -join ' ').Contains("-Phase $PhaseInstall")) -and (($r.Notes -join ' ').Contains("-Phase $PhaseFirstRun")))
    $f = $installedFacts.Clone(); $f.RanSinceInstall = $false; $f.RanSinceInstallReason = 'not since the install'
    $r = Get-AddInVerdict ([pscustomobject]$f)
    Assert-SelfTestEqual 'a valid state OLDER than the last -Phase Install is NEVER-RAN, not READY' $VerdictNeverRan $r.Verdict
    Assert-SelfTestEqual 'exiting 2, and saying why' '2|True' ('{0}|{1}' -f $r.ExitCode, ($r.Notes -join ' ').Contains('not since the install'))
    $f = $installedFacts.Clone(); $f.RanSinceInstall = $true
    Assert-SelfTestEqual 'the same state written after it is READY' $VerdictReady (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $f.ForbidReady = $true
    $r = Get-AddInVerdict ([pscustomobject]$f)
    Assert-SelfTestEqual '-Phase Install never says READY, even over a valid state an earlier run left' $VerdictNeverRan $r.Verdict
    Assert-SelfTestEqual 'and exits 2, not 0' 2 $r.ExitCode
    Assert-SelfTestEqual 'and says the first run is what proves it' $true (($r.Notes -join ' ').Contains("-Phase $PhaseFirstRun is what proves"))
    $f = $installedFacts.Clone(); $f.ForbidReady = $true; $f.TrustProblems = @('no trust entry')
    Assert-SelfTestEqual '-Phase Install with anything wrong is BROKEN' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $f.InstallRecordProblem = 'the install record is unreadable'
    Assert-SelfTestEqual 'an unreadable install record is BROKEN' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $InstallRecordPath = Join-Path $env:TEMP 'outlookai-selftest-no-such-record.json'
    Assert-SelfTestEqual 'and so is one that is not there' $true ([string](Read-InstallRecord).Problem).Contains('no install record')
    # The add-in started, so Mcp\LastReconcileUtc is there, and its reconcile stopped halfway, so Initialized is there
    # and Tuning\LastReconcileUtc is not.
    $noReconcile = $good.Clone(); $noReconcile.Remove('LastReconcileUtc')
    $f = $installedFacts.Clone(); $f.Tuning = (Get-TuningView $noReconcile); $f.RanSinceInstall = $false; $f.RanSinceInstallReason = 'not since the install'
    $f.StartedSinceInstall = $true; $f.StartedSinceInstallAt = '2026-10-03T16:01:28.0000000Z'; $f.TuningDesiredCount = 13
    $f.TuningUnapplied = @('caching.policy.SyncWindowSetting', 'caching.policy.SyncWindowSettingDays')
    $r = Get-AddInVerdict ([pscustomobject]$f)
    Assert-SelfTestEqual 'started since the install, tuning reconcile never finished: BROKEN, not NEVER-RAN' $VerdictBroken $r.Verdict
    Assert-SelfTestEqual 'and exits 1' 1 $r.ExitCode
    $x = ($r.Problems -join ' ')
    Assert-SelfTestEqual 'saying it HAS run, when, and where its walk stopped' $true ($x.Contains('HAS run since') -and $x.Contains('2026-10-03T16:01:28') -and $x.Contains("records 11 of the 13 Desired values; the walk stopped at or before 'caching.policy.SyncWindowSetting'"))
    Assert-SelfTestEqual 'and that the test-read problem is reported too' $true $x.Contains('tuning.lastReconcileUtc is null')
    $f.Tuning = (Get-TuningView $good)
    Assert-SelfTestEqual 'the same with an OLDER valid state - one an earlier build left - is BROKEN too' $VerdictBroken (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    Assert-SelfTestEqual 'and names that older time' $true ((Get-AddInVerdict ([pscustomobject]$f)).Problems -join ' ').Contains("is '2026-09-24T12:00:00.0000000Z', from before the install")
    $f.StartedSinceInstall = $false
    Assert-SelfTestEqual 'neither marker since the install is still NEVER-RAN' $VerdictNeverRan (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f.StartedSinceInstall = $true; $f.RanSinceInstall = $true
    Assert-SelfTestEqual 'both markers since the install is READY' $VerdictReady (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    # Five values that Windows refused, and a reconcile that finished: a note, no problem.
    $f = $installedFacts.Clone(); $f.Tuning = (Get-TuningView $na); $f.TuningDesiredCount = 13
    $f.TuningUnapplied = @(($five -split ';')); $f.StartedSinceInstall = $true; $f.RanSinceInstall = $true
    Assert-SelfTestEqual 'five values needing an administrator, reconcile finished: READY' $VerdictReady (Get-AddInVerdict ([pscustomobject]$f)).Verdict
    $f = $installedFacts.Clone(); $f.ForbidReady = $true; $f.RanSinceInstall = $false; $f.StartedSinceInstall = $false
    Assert-SelfTestEqual '-Phase Install over a state that ran, both markers now older than its record: NEVER-RAN' $VerdictNeverRan (Get-AddInVerdict ([pscustomobject]$f)).Verdict

    Write-Host ''
    Write-Host '== how far the add-in''s tuning walk got =='
    Assert-SelfTestEqual 'Desired minus Applied, in Desired''s order' @('c.p.a', 'c.p.b', 'o.c') (Get-UnappliedTuning -Desired @('s.a', 's.b', 'c.p.a', 'c.p.b', 'o.c') -Applied @('s.b', 's.a'))
    Assert-SelfTestEqual 'everything applied is nothing' $null (Get-UnappliedTuning -Desired @('s.a', 's.b') -Applied @('s.a', 's.b', 'x'))
    Assert-SelfTestEqual 'no Desired values is nothing' $null (Get-UnappliedTuning -Desired @() -Applied @('s.a'))

    Write-Host ''
    Write-Host '== the two phases: which one runs, and how each is started =='
    $m = Resolve-RunMode -Execute $true -Verify $false -Phase ''
    Assert-SelfTestEqual '-Execute with no -Phase is refused' 'True|' ('{0}|{1}' -f [bool]$m.Refusal, $m.Mode)
    $refusal = [string]$m.Refusal
    $i1 = $refusal.IndexOf("-Phase $PhaseInstall -Execute"); $i2 = $refusal.IndexOf("-Phase $PhaseFirstRun -Execute")
    Assert-SelfTestEqual 'and the refusal gives both commands, the install first' $true ($i1 -ge 0 -and $i2 -gt $i1)
    Assert-SelfTestEqual '-Phase Install -Execute is the install' $PhaseInstall (Resolve-RunMode -Execute $true -Verify $false -Phase $PhaseInstall).Mode
    Assert-SelfTestEqual '-Phase FirstRun -Execute is the first run' $PhaseFirstRun (Resolve-RunMode -Execute $true -Verify $false -Phase $PhaseFirstRun).Mode
    Assert-SelfTestEqual '-Verify is a verify' 'Verify' (Resolve-RunMode -Execute $false -Verify $true -Phase '').Mode
    Assert-SelfTestEqual '-Verify with a -Phase is refused' $true ([bool](Resolve-RunMode -Execute $false -Verify $true -Phase $PhaseInstall).Refusal)
    Assert-SelfTestEqual '-Execute -Verify is refused' $true ([bool](Resolve-RunMode -Execute $true -Verify $true -Phase $PhaseInstall).Refusal)
    $m = Resolve-RunMode -Execute $false -Verify $false -Phase ''
    Assert-SelfTestEqual 'no switch is a dry run of both' 'DryRun|' ('{0}|{1}' -f $m.Mode, $m.Phase)
    $m = Resolve-RunMode -Execute $false -Verify $false -Phase $PhaseFirstRun
    Assert-SelfTestEqual '-Phase FirstRun alone is a dry run of it' "DryRun|$PhaseFirstRun" ('{0}|{1}' -f $m.Mode, $m.Phase)
    Assert-SelfTestEqual 'the install is started at the task''s default run level, Highest' ".\Register-InteractiveTask.ps1 -Script ""& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase $PhaseInstall -Execute""" (Get-PhaseCommand -Phase $PhaseInstall)
    Assert-SelfTestEqual 'the first run at -RunLevel Limited' ".\Register-InteractiveTask.ps1 -RunLevel Limited -Script ""& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase $PhaseFirstRun -Execute""" (Get-PhaseCommand -Phase $PhaseFirstRun)

    Write-Host ''
    Write-Host '== the run level each phase demands =='
    Assert-SelfTestEqual 'Install, elevated: runs' $null (Get-ElevationRefusal -Phase $PhaseInstall -Elevated $true)
    Assert-SelfTestEqual 'Install, NOT elevated: refused - the VSTO runtime is a machine-wide install' $true ([string](Get-ElevationRefusal -Phase $PhaseInstall -Elevated $false)).Contains('machine-wide')
    Assert-SelfTestEqual 'FirstRun, NOT elevated: runs' $null (Get-ElevationRefusal -Phase $PhaseFirstRun -Elevated $false)
    $x = [string](Get-ElevationRefusal -Phase $PhaseFirstRun -Elevated $true)
    Assert-SelfTestEqual 'FirstRun, elevated: refused - an elevated Outlook never feeds Windows Search' $true $x.Contains('never feeds Windows Search')
    Assert-SelfTestEqual 'and the refusal says how to start it instead' $true $x.Contains('-RunLevel Limited -Script')

    Write-Host ''
    Write-Host '== the install record =='
    $t1 = (New-Object DateTime(2026, 10, 3, 1, 2, 3, [DateTimeKind]::Utc)).AddTicks(1234567)
    $rr = ConvertFrom-InstallRecord (ConvertTo-InstallRecordJson -Commit ('a' * 40) -Version '99.99.99.0' -InstalledUtc $t1 -InstallDir 'C:\x')
    Assert-SelfTestEqual 'a record reads back' $null $rr.Problem
    Assert-SelfTestEqual 'with its commit' ('a' * 40) $rr.Record.Commit
    Assert-SelfTestEqual 'and its time to the tick, in UTC - under either shell''s ConvertFrom-Json' ('{0}|Utc' -f $t1.Ticks) ('{0}|{1}' -f $rr.Record.InstalledUtc.Ticks, $rr.Record.InstalledUtc.Kind)
    $rr = ConvertFrom-InstallRecord ('{"commit":"' + ('a' * 40) + '","installedUtc":"2026-10-03T03:02:03.0000000+02:00"}')
    Assert-SelfTestEqual 'an offset time is read as the same instant in UTC' ('{0}|Utc' -f $t1.AddTicks(-1234567).Ticks) ('{0}|{1}' -f $rr.Record.InstalledUtc.Ticks, $rr.Record.InstalledUtc.Kind)
    Assert-SelfTestEqual 'a short commit is refused' $true ([string](ConvertFrom-InstallRecord '{"commit":"abc","installedUtc":"2026-10-03T01:02:03.0000000Z"}').Problem).Contains('commit')
    Assert-SelfTestEqual 'a time with no zone is refused' $true ([string](ConvertFrom-InstallRecord ('{"commit":"' + ('a' * 40) + '","installedUtc":"2026-10-03T01:02:03"}')).Problem).Contains('zone')
    Assert-SelfTestEqual 'not JSON is refused' $true ([bool](ConvertFrom-InstallRecord 'not json').Problem)

    Write-Host ''
    Write-Host '== has the installed build run since -Phase Install? =='
    $ti = New-Object DateTime(2026, 10, 3, 12, 0, 0, [DateTimeKind]::Utc)
    Assert-SelfTestEqual 'reconciled after the install: it has' $true (Test-RanSinceInstall '2026-10-03T12:00:05.0000000Z' $ti).Ran
    $x = Test-RanSinceInstall '2026-10-02T12:00:00.0000000Z' $ti
    Assert-SelfTestEqual 'reconciled the day before: it has not' $false $x.Ran
    Assert-SelfTestEqual 'and the reason says so, and what to run' $true ($x.Reason.Contains('has not run since') -and $x.Reason.Contains("-Phase $PhaseFirstRun -Execute"))
    Assert-SelfTestEqual 'no state at all: it has not' $false (Test-RanSinceInstall '' $ti).Ran

    Write-Host ''
    Write-Host '== the first run''s preflight: what stops it before Outlook starts =='
    $pf = $installedFacts.Clone(); $pf.Tuning = (Get-TuningView $null)
    Assert-SelfTestEqual 'installed and trusted, never ran: go' $null (Get-FirstRunPreflight ([pscustomobject]$pf))
    $pf = $installedFacts.Clone(); $bad = $good.Clone(); $bad['Enabled'] = (V 'DWord' 0); $pf.Tuning = (Get-TuningView $bad)
    Assert-SelfTestEqual 'a state the tests would fail on does not stop it - rewriting that is the point' $null (Get-FirstRunPreflight ([pscustomobject]$pf))
    $pf = $installedFacts.Clone(); $pf.ContractProblems = @('contract drift')
    Assert-SelfTestEqual 'nor does contract drift - the verdict reports it' $null (Get-FirstRunPreflight ([pscustomobject]$pf))
    $pf = $installedFacts.Clone(); $pf.TrustProblems = @('no trust entry')
    $x = Get-FirstRunPreflight ([pscustomobject]$pf)
    Assert-SelfTestEqual 'untrusted stops it - the start would put the trust prompt on the console' $VerdictBroken $x.Verdict
    Assert-SelfTestEqual 'and says Outlook was not started' $true (($x.Notes -join ' ').Contains('Outlook was NOT started'))
    $pf = $installedFacts.Clone(); $pf.DisabledItemHit = $true
    Assert-SelfTestEqual 'hard-disabled stops it' $VerdictBroken (Get-FirstRunPreflight ([pscustomobject]$pf)).Verdict
    $pf = $installedFacts.Clone(); $pf.FileProblems = @('another build is installed')
    Assert-SelfTestEqual 'another build installed stops it' $VerdictBroken (Get-FirstRunPreflight ([pscustomobject]$pf)).Verdict
    $pf = $installedFacts.Clone(); $pf.RuntimeProblems = @('no runtime')
    Assert-SelfTestEqual 'no runtime stops it' $VerdictBroken (Get-FirstRunPreflight ([pscustomobject]$pf)).Verdict
    $pf = $installedFacts.Clone(); $pf.Installed = $false
    $x = Get-FirstRunPreflight ([pscustomobject]$pf)
    Assert-SelfTestEqual 'not installed stops it, exiting 3' "$VerdictNotInstalled|3" ('{0}|{1}' -f $x.Verdict, $x.ExitCode)

    Write-Host ''
    Write-Host '== the two phases, read from the script''s own syntax tree =='
    # Read from the code itself, so that an edit that brings an Outlook start into the install fails here and not on
    # a guest's index.
    $selfAst = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$null)
    $defs = @{}
    foreach ($fd in $selfAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $defs[$fd.Name] = $fd }
    function Get-PhaseReach([string] $from) {
        # Every function of the script that a phase can reach, the phase itself included.
        $seen = @{}
        $todo = New-Object System.Collections.Queue
        $todo.Enqueue($from)
        while ($todo.Count -gt 0) {
            $name = [string]$todo.Dequeue()
            if ($seen.ContainsKey($name) -or -not $defs.ContainsKey($name)) { continue }
            $seen[$name] = $true
            foreach ($c in $defs[$name].Body.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                $cn = $c.GetCommandName()
                if ($cn -and $defs.ContainsKey($cn)) { $todo.Enqueue($cn) }
            }
        }
        return @($seen.Keys)
    }
    function Get-OutlookStartsIn($Ast, [string] $label) {
        # What starts an Outlook or attaches to one.
        $hits = @()
        foreach ($x in $Ast.FindAll({ param($y) $true }, $true)) {
            if ($x -is [System.Management.Automation.Language.CommandAst]) {
                $cn = $x.GetCommandName()
                if ($cn -eq 'Start-Job') { $hits += ('{0}: Start-Job' -f $label) }
                elseif ($cn -eq 'Connect-RunningOutlook') { $hits += ('{0}: Connect-RunningOutlook' -f $label) }
                elseif ($cn -eq 'New-Object' -and $x.Extent.Text.Contains('-ComObject')) { $hits += ('{0}: New-Object -ComObject' -f $label) }
            }
            elseif ($x -is [System.Management.Automation.Language.VariableExpressionAst] -and @('FirstRunJob', 'AttachJob') -contains $x.VariablePath.UserPath) {
                $hits += ('{0}: ${1}' -f $label, $x.VariablePath.UserPath)
            }
            elseif ($x -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $x.Member.Extent.Text -eq 'GetActiveObject') {
                $hits += ('{0}: GetActiveObject' -f $label)
            }
        }
        return $hits
    }
    function Get-WritesIn($Ast, [string] $label) {
        # Installers, writes to the registry and the environment, and files other than the log.
        $hits = @()
        $members = @('SetValue', 'CreateSubKey', 'DeleteSubKey', 'DeleteSubKeyTree', 'DeleteValue', 'SetEnvironmentVariable', 'WriteAllText')
        $commands = @('Start-Process', 'Invoke-Installer', 'Set-Item', 'Remove-Item', 'Set-Content', 'New-ItemProperty', 'Set-ItemProperty', 'Remove-ItemProperty')
        foreach ($x in $Ast.FindAll({ param($y) $true }, $true)) {
            if ($x -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $members -contains $x.Member.Extent.Text) {
                $hits += ('{0}: .{1}()' -f $label, $x.Member.Extent.Text)
            }
            elseif ($x -is [System.Management.Automation.Language.CommandAst] -and $commands -contains $x.GetCommandName()) {
                $hits += ('{0}: {1}' -f $label, $x.GetCommandName())
            }
        }
        return $hits
    }
    function Get-FirstCommandIn([string] $fn) {
        $all = @($defs[$fn].Body.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] }, $true) | Sort-Object { $_.Extent.StartOffset })
        if ($all.Count -eq 0) { return '' }
        return $all[0].Extent.Text
    }
    $installHits = @(); $installWrites = @()
    foreach ($n in (Get-PhaseReach 'Invoke-InstallPhase')) { $installHits += Get-OutlookStartsIn $defs[$n].Body $n; $installWrites += Get-WritesIn $defs[$n].Body $n }
    $firstHits = @(); $firstWrites = @()
    foreach ($n in (Get-PhaseReach 'Invoke-FirstRunPhase')) { $firstHits += Get-OutlookStartsIn $defs[$n].Body $n; $firstWrites += Get-WritesIn $defs[$n].Body $n }
    $jobAssign = @($selfAst.FindAll({ param($x) $x -is [System.Management.Automation.Language.AssignmentStatementAst] -and $x.Left.Extent.Text -eq '$FirstRunJob' }, $true))
    Assert-SelfTestEqual 'the install phase reaches no Outlook start, no COM attach and no first-run job' '' ($installHits -join '; ')
    Assert-SelfTestEqual 'the first-run phase does reach one - so the line above is not vacuous' $true ($firstHits.Count -gt 0)
    Assert-SelfTestEqual 'the first-run phase reaches no installer and no registry, environment or file write' '' ($firstWrites -join '; ')
    Assert-SelfTestEqual 'nor does the job it starts' '1|' ('{0}|{1}' -f $jobAssign.Count, ((@($jobAssign | ForEach-Object { Get-WritesIn $_.Right '$FirstRunJob' })) -join '; '))
    # The job is handed this function as text, which the line above cannot see into, so the text is held to the same
    # rule, and the job must compile no token reader of its own.
    Assert-SelfTestEqual 'nor does the token read it is handed, the shared Get-ProcessElevation' '' ((Get-WritesIn ${function:Get-ProcessElevation}.Ast 'Get-ProcessElevation') -join '; ')
    Assert-SelfTestEqual 'and the job compiles no token reader of its own' 0 @($jobAssign | ForEach-Object { $_.Right.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] -and $x.GetCommandName() -eq 'Add-Type' }, $true) }).Count
    # ps51-native-stderr-ok: a script block made from Get-ProcessElevation's text, not a program
    Assert-SelfTestEqual 'the token read works where the job runs it: handed as text, it reads this process as 0 or 1' $true (@(0, 1) -contains (& ([scriptblock]::Create(${function:Get-ProcessElevation}.ToString())) -ProcessId $PID))
    $attachAssign = @($selfAst.FindAll({ param($x) $x -is [System.Management.Automation.Language.AssignmentStatementAst] -and $x.Left.Extent.Text -eq '$AttachJob' }, $true))
    Assert-SelfTestEqual 'the verify''s job attaches through the shared Connect-RunningOutlook alone, which starts no Outlook' '1|$AttachJob: Connect-RunningOutlook' ('{0}|{1}' -f $attachAssign.Count, ((@($attachAssign | ForEach-Object { Get-OutlookStartsIn $_.Right '$AttachJob' })) -join '; '))
    if (-not (Test-OutlookInThisSession)) {
        # ps51-native-stderr-ok: a script block made from Get-RunningOutlookAttachText's text, not a program
        Assert-SelfTestTrue 'and the attach works where the job runs it: handed as text, it refuses here, where no Outlook runs' (([string](& ([scriptblock]::Create((Get-RunningOutlookAttachText) + '(Connect-RunningOutlook).Why')))).StartsWith('no OUTLOOK.EXE runs in this session'))
    }
    Assert-SelfTestEqual 'the install phase does reach them - so the line above is not vacuous' $true ($installWrites.Count -gt 0)
    Assert-SelfTestEqual 'the install phase refuses a token that is not elevated before anything else' 'Assert-PhaseElevation -ForPhase $PhaseInstall' (Get-FirstCommandIn 'Invoke-InstallPhase')
    Assert-SelfTestEqual 'the first-run phase refuses an elevated one before anything else' 'Assert-PhaseElevation -ForPhase $PhaseFirstRun' (Get-FirstCommandIn 'Invoke-FirstRunPhase')

    Write-Host ''
    Write-Host '== the contract the script mirrors, read from the repository =='
    # The repository is two levels above Testbed\guest. On a guest, where this file stands in C:\OutlookAI-Q5, two
    # levels up is an empty string, which Join-Path refuses.
    $repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    if ($repo -and (Test-Path -LiteralPath (Join-Path $repo 'McpServer\OutlookAI.Core.AddIn\AddInServerContract.cs'))) {
        foreach ($c in (Get-ContractChecks)) {
            $path = Join-Path $repo $c.File
            $text = if ($path.EndsWith('.cs')) { Get-TypeSource $path } else { [System.IO.File]::ReadAllText($path) }
            Assert-SelfTestEqual "$($c.File): $($c.Why)" $true ($text.Contains($c.Needle))
        }
    }
    else {
        Write-Host "  SKIP no repository two levels above $PSScriptRoot - the contract cannot be read from here. Run -SelfTest from the staged suite source (C:\OutlookAI-Q5\src\Testbed\guest) to include it."
    }

    Write-Host ''
    Write-Host 'NOT COVERED HERE. Only a guest can settle these, and nothing above stands in for them.'
    Write-Host '  * vstor_redist.exe /q /norestart installs silently from an elevated interactive task, the'
    Write-Host '    installer /VERYSILENT installs for vmadmin, and the written inclusion entry keeps the'
    Write-Host '    trust prompt away for the build''s key - and none of it starts Outlook'
    Write-Host '  * -Phase FirstRun from a RunLevel Limited task starts an Outlook whose token reads NOT'
    Write-Host '    elevated, and the add-in loads in it, connected and answering'
    Write-Host '  * the guest''s index state is the same after it'
    Write-Host '  * the live tests that read the add-in''s state then pass'

    return (Complete-SelfTest)
}
