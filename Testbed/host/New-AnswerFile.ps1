# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Fills the unattended-install answer file with the guest credential and packs it as a small ISO
    for Hyper-V. Writes only into a gitignored folder.

.DESCRIPTION
    This repository is public, so the committed template, Testbed/guest/autounattend.template.xml,
    holds placeholders and never a password. This script fills them, and refuses to write the filled
    file under Testbed/ or anywhere else in the repository outside .work.

    The credential comes from Testbed/host/Get-GuestCredential.ps1, which says where it may stand.

    The answer volume is an ISO for a second DVD drive and not a VHDX:

      * Windows Setup looks for autounattend.xml at the root of removable media. A DVD is that. A
        VHDX attached to a VM is a fixed disk, and Microsoft does not document that Setup looks there.
      * A second disk makes "disk 0" ambiguous while the answer file wipes disk 0 and makes its
        partitions. A DVD drive cannot be taken for a disk.
      * Filling a VHDX needs elevation and the Hyper-V or storage modules. An ISO is built from a
        folder by an ordinary user.

    New-DiscImage (Testbed/host/TestbedMedia.ps1) builds the ISO: with oscdimg.exe of the Windows ADK
    when the PC has it, else with IMAPI2FS, which every Windows has. It removes an image that is not
    one, because a broken answer volume shows only as an install that stops on the language page.

    The account's password never expires. Windows lets a password live 42 days by default, an answer
    file has no setting for it, and PowerShell Direct and the autologon stop with the password. So the
    first-logon script sets it (Set-LocalUser -PasswordNeverExpires), and this script refuses to build
    a volume whose first-logon script does not.

    What it makes, all of it in the scratch folder:

        <OutDir>\answer-volume\autounattend.xml        the filled answer file
        <OutDir>\answer-volume\Complete-FirstLogon.ps1 the first-logon script, unchanged
        <OutDir>\<VMName>-unattend.iso                 the volume to attach to the VM

    The password is in the ISO in clear text. The one other form Windows offers is base64 with a known
    suffix, which hides nothing. Treat the ISO as a secret and keep it in the scratch folder.

    Do not delete the ISO by hand. Testbed/host/New-TestbedVm.ps1 -CompleteInstall does that once
    Windows setup has used it: it waits for the guest's first logon, ejects both discs, takes
    CP-01-WIN-CLEAN with no disc in it, and deletes the ISO only when no VM and no checkpoint on the
    host references it. A checkpoint taken with the disc attached needs the file for as long as the
    checkpoint exists.

    An ISO that is already there is not replaced without -Replace. A finished build leaves none
    behind, so it belongs to a build that never finished or to a guest whose checkpoints still
    reference it, and those then start from another volume than they were taken with. Pass -Replace once
    nothing references it, or build the new volume somewhere else with -OutDir. The old one is replaced
    when the new one is whole; a build that fails leaves it as it was, and leaves no filled answer file.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script. Used to find the credential and
    to enforce where output may go.

.PARAMETER VMName
    Mandatory. The guest this answer file is for. Get-GuestCredential.ps1 refuses a credential pinned
    to another VM, and the name gives the ISO its name and the guest its computer name.

    There is no default, because the testbed has several guests: a wrong one would build a guest that
    installs cleanly under another guest's name.

    One account serves every guest, so `vmName` in vm-credentials.json stays empty. The loader refuses
    only when that field names another VM.

.PARAMETER ComputerName
    The Windows computer name to give the guest. Defaults to the VM name with its 'OutlookAI-'
    prefix shortened to 'OAI-', which is what keeps it inside the 15 characters NetBIOS allows.
    Refused, not cut short, when it is still too long, and when it does not start with 'OAI-'.

.PARAMETER ImageName
    Which edition to install from the multi-edition Windows ISO.

.PARAMETER TemplatePath
    The committed template. Defaults to Testbed/guest/autounattend.template.xml beside this
    script's checkout.

.PARAMETER FirstLogonScriptPath
    The first-logon script to put on the volume. Defaults to
    Testbed/guest/Complete-FirstLogon.ps1.

.PARAMETER OutDir
    Where the filled answer file and the ISO go. Defaults to .work/testbed-answer/<VMName>, which is
    gitignored. A place inside the repository that is not under .work is refused, and so is one outside
    it that already holds a folder answer-volume, which this script empties.

.PARAMETER VolumeLabel
    ISO volume label. Uppercase, no spaces, 32 characters or fewer.

.PARAMETER IsoBuilder
    Auto (default), Oscdimg or Imapi. Auto takes oscdimg when it is there.

.PARAMETER OscdimgPath
    Where oscdimg.exe is, when this script would not find it by itself.

.PARAMETER KeepStaging
    Leave the staging folder in place. It holds the same password as the ISO.

.PARAMETER Replace
    Replace an answer ISO that is already at the output path. Without it the script refuses, before
    it reads the credential or writes anything.

.PARAMETER SelfTest
    Fills the committed template with made-up values, checks the volume it would build with the
    committed first-logon script, and checks that each thing that is wrong is refused. No credential; a
    build that fails, in a temp folder, is all it writes. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName OutlookAI-Indexed

.EXAMPLE
    pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName OutlookAI-Unindexed -ComputerName OAI-UNIDX
#>
[CmdletBinding(DefaultParameterSetName = 'Build')]
param(
    [Parameter(ParameterSetName = 'Build')] [string] $RepoRoot,
    [Parameter(Mandatory = $true, ParameterSetName = 'Build')] [string] $VMName,
    [Parameter(ParameterSetName = 'Build')] [string] $ComputerName,
    [Parameter(ParameterSetName = 'Build')] [string] $ImageName = 'Windows 11 Pro',
    [Parameter(ParameterSetName = 'Build')] [string] $TemplatePath,
    [Parameter(ParameterSetName = 'Build')] [string] $FirstLogonScriptPath,
    [Parameter(ParameterSetName = 'Build')] [string] $OutDir,
    [Parameter(ParameterSetName = 'Build')] [string] $VolumeLabel = 'UNATTEND',
    [Parameter(ParameterSetName = 'Build')] [ValidateSet('Auto', 'Oscdimg', 'Imapi')] [string] $IsoBuilder = 'Auto',
    [Parameter(ParameterSetName = 'Build')] [string] $OscdimgPath,
    [Parameter(ParameterSetName = 'Build')] [switch] $KeepStaging,
    [Parameter(ParameterSetName = 'Build')] [switch] $Replace,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# =============================================================================================
# The template filled, and what makes an answer volume unusable. Neither reads a credential or
# writes anything, so -SelfTest calls them with made-up values.
# =============================================================================================

# The template with every token filled. Throws on a token the template lacks - it has changed shape,
# and the answer file would be quietly wrong - and on one left over that nothing fills.
function Get-FilledAnswerFile {
    param([string] $TemplateText, [System.Collections.IDictionary] $Substitutions, [string] $TemplatePath)
    $filled = $TemplateText
    foreach ($name in $Substitutions.Keys) {
        $token = '{{' + $name + '}}'
        if (-not $filled.Contains($token)) {
            throw "The template does not contain the token $token. It has changed shape, and filling it now would produce an answer file that is quietly wrong. Template: $TemplatePath"
        }
        $filled = $filled.Replace($token, [string]$Substitutions[$name])
    }
    $leftover = @([regex]::Matches($filled, '\{\{[A-Za-z0-9_]+\}\}') | ForEach-Object { $_.Value } | Sort-Object -Unique)
    if ($leftover.Count -gt 0) {
        throw ('The template still has unfilled tokens after substitution: ' + ($leftover -join ', ') +
            ". Teach this script what they mean, or take them out of $TemplatePath.")
    }
    return $filled
}

# Whether a Set-LocalUser call sets -PasswordNeverExpires to $true - written either way PowerShell
# takes it, '-PasswordNeverExpires $true' or '-PasswordNeverExpires:$true'.
function Test-SetsPasswordNeverExpires {
    param([System.Management.Automation.Language.CommandAst] $Command)
    $elements = @($Command.CommandElements)
    for ($i = 1; $i -lt $elements.Count; $i++) {
        $p = $elements[$i]
        if ($p -isnot [System.Management.Automation.Language.CommandParameterAst] -or $p.ParameterName -ne 'PasswordNeverExpires') { continue }
        $value = $p.Argument
        if ($null -eq $value -and $i + 1 -lt $elements.Count) { $value = $elements[$i + 1] }
        if ($value -is [System.Management.Automation.Language.VariableExpressionAst] -and $value.VariablePath.UserPath -eq 'true') { return $true }
    }
    return $false
}

# Why the volume would build a guest the testbed cannot use, one line each - or nothing:
#   * the filled answer file is not XML Setup can parse;
#   * it lacks the local account's or the autologon's password, or one is empty;
#   * its first logon does not run Complete-FirstLogon.ps1;
#   * that script does not set the account's password never to expire. This is read from the script's
#     syntax tree, so a comment or a string that mentions it does not count.
function Get-AnswerVolumeProblems {
    param([string] $FilledText, [string] $FirstLogonText)
    $problems = New-Object System.Collections.Generic.List[string]
    $doc = New-Object System.Xml.XmlDocument
    try { $doc.LoadXml($FilledText) }
    catch {
        $problems.Add("The filled answer file is not well-formed XML: $($_.Exception.Message)")
        return $problems.ToArray()
    }
    $passwordValues = @($doc.SelectNodes('//*') | Where-Object {
            $_.LocalName -eq 'Value' -and $_.ParentNode -and
            ($_.ParentNode.LocalName -eq 'Password' -or $_.ParentNode.LocalName -eq 'AdministratorPassword')
        })
    if ($passwordValues.Count -lt 2) {
        $problems.Add("The filled answer file has $($passwordValues.Count) password value(s); expected the local account's and the autologon's.")
    }
    if (@($passwordValues | Where-Object { [string]::IsNullOrWhiteSpace($_.InnerText) }).Count -gt 0) {
        $problems.Add('The filled answer file has an empty password value.')
    }
    $runsFirstLogon = @($doc.SelectNodes('//*') | Where-Object {
            $_.LocalName -eq 'CommandLine' -and $_.ParentNode -and $_.ParentNode.LocalName -eq 'SynchronousCommand' -and
            $_.InnerText.Contains('Complete-FirstLogon.ps1')
        })
    if ($runsFirstLogon.Count -lt 1) {
        $problems.Add('The filled answer file has no first-logon command that runs Complete-FirstLogon.ps1 - and that script is what sets the account''s password never to expire.')
    }
    $ast = [System.Management.Automation.Language.Parser]::ParseInput([string]$FirstLogonText, [ref] $null, [ref] $null)
    $sets = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Set-LocalUser' }, $true) |
            Where-Object { Test-SetsPasswordNeverExpires $_ })
    if ($sets.Count -lt 1) {
        $problems.Add('The first-logon script does not set the account''s password never to expire (Set-LocalUser -PasswordNeverExpires $true). Windows would expire it after 42 days, and PowerShell Direct and the autologon with it.')
    }
    return $problems.ToArray()
}

# Why the filled file may not go into a folder, or ''. It holds the password and this repository is public, so no
# folder that git tracks will do. Both paths are full ones without a backslash at the end. They are compared with one
# added: a folder whose name only starts like another's is not inside it.
function Get-OutputRefusal {
    param([string] $OutFull, [string] $RepoFull)
    $scratch = Join-Path $RepoFull '.work'
    if (($OutFull -split '\\') -contains 'Testbed') {
        return "Refusing to write a filled answer file under Testbed/: $OutFull. Testbed/ is committed and this repository is public."
    }
    if (("$OutFull\").StartsWith("$RepoFull\", [StringComparison]::OrdinalIgnoreCase) -and
        -not ("$OutFull\").StartsWith("$scratch\", [StringComparison]::OrdinalIgnoreCase)) {
        return @"
Refusing to write inside the repository outside gitignored scratch.
    asked for : $OutFull
    allowed   : $scratch\... (gitignored), or any path outside $RepoFull
The output holds the guest password in clear text.
"@
    }
    return ''
}

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "New-AnswerFile.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). The committed template and first-logon script, synthetic values: no credential, and a temp folder is all it writes in."
    $guestDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'guest'
    $template = [System.IO.File]::ReadAllText((Join-Path $guestDir 'autounattend.template.xml'))
    $firstLogon = [System.IO.File]::ReadAllText((Join-Path $guestDir 'Complete-FirstLogon.ps1'))
    $synthetic = [ordered]@{ GUEST_USERNAME = 'vmadmin'; GUEST_PASSWORD = 'synthetic-not-a-password'; COMPUTER_NAME = 'OAI-SELFTEST'; IMAGE_NAME = 'Windows 11 Pro' }

    Write-Host '== the template =='
    $filled = Get-FilledAnswerFile -TemplateText $template -Substitutions $synthetic -TemplatePath 'the committed template'
    Assert-SelfTestEqual 'the committed template fills, every token used and none left' $true ($filled.Contains('<ComputerName>OAI-SELFTEST</ComputerName>') -and -not $filled.Contains('{{'))
    $threw = ''
    try { [void](Get-FilledAnswerFile -TemplateText $template.Replace('{{COMPUTER_NAME}}', 'X') -Substitutions $synthetic -TemplatePath 't') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a template that lost a token is refused, naming it' $true $threw.Contains('{{COMPUTER_NAME}}')
    $threw = ''
    try { [void](Get-FilledAnswerFile -TemplateText ($template + '<!-- {{SURPRISE}} -->') -Substitutions $synthetic -TemplatePath 't') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a token nothing fills is refused, naming it' $true $threw.Contains('{{SURPRISE}}')

    Write-Host '== the volume: the answer file and the first-logon script beside it =='
    Assert-SelfTestEqual 'the committed pair has no problem' '' (@(Get-AnswerVolumeProblems -FilledText $filled -FirstLogonText $firstLogon) -join ' | ')
    $noFlag = (@($firstLogon -split "`r?`n") | Where-Object { $_ -notmatch 'Set-LocalUser' }) -join "`n"
    Assert-SelfTestEqual 'a first-logon script that does not set the password never to expire is refused' $true ((@(Get-AnswerVolumeProblems -FilledText $filled -FirstLogonText $noFlag) -join ' ').Contains('never to expire'))
    $false_ = 'Set-LocalUser -Name $env:USERNAME -PasswordNeverExpires $false'
    Assert-SelfTestEqual 'so is one that sets it to $false' 1 @(Get-AnswerVolumeProblems -FilledText $filled -FirstLogonText $false_).Count
    Assert-SelfTestEqual 'and one that only mentions it in a comment' 1 @(Get-AnswerVolumeProblems -FilledText $filled -FirstLogonText '# Set-LocalUser -Name x -PasswordNeverExpires $true').Count
    Assert-SelfTestEqual '-PasswordNeverExpires:$true counts' 0 @(Get-AnswerVolumeProblems -FilledText $filled -FirstLogonText 'Set-LocalUser -Name $env:USERNAME -PasswordNeverExpires:$true').Count
    Assert-SelfTestEqual 'an answer file whose first logon does not run Complete-FirstLogon.ps1 is refused' $true ((@(Get-AnswerVolumeProblems -FilledText $filled.Replace('Complete-FirstLogon.ps1', 'Other.ps1') -FirstLogonText $firstLogon) -join ' ').Contains('runs Complete-FirstLogon.ps1'))
    $emptied = ([regex]'<Value>synthetic-not-a-password</Value>').Replace($filled, '<Value></Value>', 1)
    Assert-SelfTestEqual 'an empty password is refused' $true ((@(Get-AnswerVolumeProblems -FilledText $emptied -FirstLogonText $firstLogon) -join ' ').Contains('empty password'))
    Assert-SelfTestEqual 'an answer file that does not parse is refused' $true ((@(Get-AnswerVolumeProblems -FilledText '<unattend>' -FirstLogonText $firstLogon) -join ' ').Contains('not well-formed'))

    Write-Host '== where the filled file may go =='
    Assert-SelfTestEqual 'the scratch folder that git ignores, and a folder in it' @('', '') @((Get-OutputRefusal 'C:\src\repo\.work' 'C:\src\repo'), (Get-OutputRefusal 'C:\src\Repo\.WORK\testbed-answer\x' 'C:\src\repo'))
    Assert-SelfTestEqual 'the repository itself and any other folder in it are refused' @($true, $true) @((Get-OutputRefusal 'C:\src\repo' 'C:\src\repo').Contains('outside gitignored scratch'), (Get-OutputRefusal 'C:\src\repo\Docs' 'C:\src\repo').Contains('outside gitignored scratch'))
    Assert-SelfTestEqual 'so is one whose name only starts with .work: git does not ignore it' $true (Get-OutputRefusal 'C:\src\repo\.workfoo' 'C:\src\repo').Contains('outside gitignored scratch')
    Assert-SelfTestEqual 'a folder beside the repository whose name starts with the repository''s is outside it' '' (Get-OutputRefusal 'C:\src\repo-answers' 'C:\src\repo')
    $taken = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-out-' + [Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path (Join-Path $taken 'source'))
    [void](New-Item -ItemType Directory -Path (Join-Path $taken '.work\source'))
    try {
        Assert-SelfTestEqual 'a build may not empty a folder that was there, outside .work; one in .work, or that is not there yet, it may' 'True||' "$((Get-BuildFolderRefusal $taken @('stage', 'source')).Contains("already holds 'source'"))|$(Get-BuildFolderRefusal (Join-Path $taken '.work') @('source'))|$(Get-BuildFolderRefusal $taken @('stage'))"
    }
    finally { Remove-Item -LiteralPath $taken -Recurse -Force }
    Assert-SelfTestEqual 'Testbed/ is refused, wherever it stands' $true (Get-OutputRefusal 'C:\elsewhere\Testbed\x' 'C:\src\repo').Contains('under Testbed/')

    Write-Host '== a build that fails =='
    $buildRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-answer-' + [Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $buildRoot)
    try {
        $image = Join-Path $buildRoot 'x-unattend.iso'
        $stage = Join-Path $buildRoot 'answer-volume'
        [System.IO.File]::WriteAllText($image, 'the one before')
        # where.exe stands for an oscdimg that fails: it takes these arguments for names to look for and finds none.
        foreach ($broken in @("$env:SystemRoot\System32\where.exe", (Join-Path $buildRoot 'no-such.exe'))) {
            $failed = ''
            try { [void](New-AnswerImage -Staging $stage -Filled $filled -FirstLogonScriptPath (Join-Path $guestDir 'Complete-FirstLogon.ps1') -IsoPath $image -Label 'UNATTEND' -Builder 'Oscdimg' -OscdimgPath $broken) } catch { $failed = $_.Exception.Message }
            Assert-SelfTestEqual "with $(Split-Path -Leaf $broken): it throws, the ISO that was there is as it was, and the filled answer file is gone" 'True|the one before|False|False' "$($failed -match 'oscdimg')|$([System.IO.File]::ReadAllText($image))|$(Test-Path -LiteralPath $stage)|$(Test-Path -LiteralPath "$image.part")"
        }
    }
    finally { Remove-Item -LiteralPath $buildRoot -Recurse -Force }

    return (Complete-SelfTest)
}

# Lays the filled answer file beside the first-logon script in $Staging and builds the ISO from that folder.
# Returns what built it. The folder holds the password in clear text, so it goes whatever happens, unless -Keep.
# The ISO is built under another name, so the one that is there stays until the new one is whole.
function New-AnswerImage {
    param([string] $Staging, [string] $Filled, [string] $FirstLogonScriptPath, [string] $IsoPath, [string] $Label, [string] $Builder, [string] $OscdimgPath, [switch] $Keep)
    if (Test-Path -LiteralPath $Staging) { Remove-Item -LiteralPath $Staging -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $Staging | Out-Null
    try {
        # UTF-8 with a byte order mark, as Windows System Image Manager writes it and Setup accepts it.
        [System.IO.File]::WriteAllText((Join-Path $Staging 'autounattend.xml'), $Filled, (New-Object System.Text.UTF8Encoding($true)))
        Copy-Item -LiteralPath $FirstLogonScriptPath -Destination (Join-Path $Staging 'Complete-FirstLogon.ps1') -Force
        $used = New-DiscImage -SourceDir $Staging -IsoPath "$IsoPath.part" -Label $Label -Builder $Builder -OscdimgPath $OscdimgPath
        Move-Item -LiteralPath "$IsoPath.part" -Destination $IsoPath -Force
        return $used
    }
    finally {
        if (Test-Path -LiteralPath "$IsoPath.part") { Remove-Item -LiteralPath "$IsoPath.part" -Force }
        if (-not $Keep) { Remove-Item -LiteralPath $Staging -Recurse -Force }
    }
}

# The helpers the scripts share: the self-test's assertions, and Invoke-NativeCommand, through which
# TestbedMedia.ps1 runs oscdimg.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
# New-DiscImage, which the Office images are built with too.
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File, and the script would throw before it starts.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

$guestDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'guest'
if (-not $TemplatePath) { $TemplatePath = Join-Path $guestDir 'autounattend.template.xml' }
if (-not $FirstLogonScriptPath) { $FirstLogonScriptPath = Join-Path $guestDir 'Complete-FirstLogon.ps1' }
if (-not $OutDir) { $OutDir = Join-Path $RepoRoot (Join-Path '.work\testbed-answer' $VMName) }

if (-not $ComputerName) {
    # NetBIOS allows 15 characters, and Setup fails the specialize pass on a longer name. The prefix
    # 'OutlookAI-' takes ten of them, so the prefix is shortened: a name cut off at the end,
    # 'OutlookAI-Unind', reads like a typing mistake.
    $ComputerName = $VMName -replace '^OutlookAI-', 'OAI-'
    if ($ComputerName.Length -gt 15) {
        throw "Cannot derive a NetBIOS computer name from VM name '$VMName' - '$ComputerName' is $($ComputerName.Length) characters and the limit is 15. Pass -ComputerName explicitly."
    }
}
if ($ComputerName -notmatch '^[A-Za-z0-9-]{1,15}$') {
    throw "Computer name '$ComputerName' is not a legal NetBIOS name (letters, digits and hyphens, 15 characters or fewer)."
}
# The guard in guest/Complete-FirstLogon.ps1 refuses a computer name that does not start with 'OAI-',
# compared ordinally and ignoring case: that script travels alone on the answer disc and has nothing
# else to tell a guest from a workstation by. A guest with another name would stop at its first
# logon, minutes into the install. So it is refused here, by the same comparison.
if (-not $ComputerName.StartsWith('OAI-', [System.StringComparison]::OrdinalIgnoreCase)) {
    throw ("Computer name '$ComputerName' does not start with 'OAI-'. The first-logon script's guest " +
        "guard (guest/Complete-FirstLogon.ps1) refuses any other name, so this guest would stop at its " +
        "first logon. Use a name that starts with 'OAI-'.")
}
if ($VolumeLabel -notmatch '^[A-Z0-9_-]{1,32}$') {
    throw "Volume label '$VolumeLabel' is not usable. Use up to 32 uppercase letters, digits, underscores or hyphens."
}

foreach ($required in @($TemplatePath, $FirstLogonScriptPath)) {
    if (-not (Test-Path -LiteralPath $required)) {
        throw "Not found: $required"
    }
}

# ---------------------------------------------------------------------------------------------
# Where output may go: a wrong place is refused before any folder is made.
# ---------------------------------------------------------------------------------------------
$outFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir).TrimEnd('\')
$repoFull = (Resolve-Path -LiteralPath $RepoRoot).ProviderPath.TrimEnd('\')
$refusal = Get-OutputRefusal -OutFull $outFull -RepoFull $repoFull
if (-not $refusal) { $refusal = Get-BuildFolderRefusal $outFull @('answer-volume') }
if ($refusal) { throw $refusal }

# Asked before the credential is read or anything is written.
$isoPath = Join-Path $outFull ($VMName + '-unattend.iso')
if ((Test-Path -LiteralPath $isoPath) -and -not $Replace) {
    throw @"
Refusing to replace the answer ISO that is already at:
    $isoPath

A finished build leaves no answer ISO behind - Testbed/host/New-TestbedVm.ps1 -CompleteInstall
deletes it - so this one belongs to a build that never finished, or to a guest whose checkpoints
still reference it.

  * Once no VM and no checkpoint references it - the guest it belongs to has been deleted -
    run this again with -Replace.
  * To keep it, build the new volume elsewhere: -OutDir .work\testbed-answer\<a new directory>.

The credential has not been read, and nothing has been written.
"@
}

New-Item -ItemType Directory -Force -Path $outFull | Out-Null

# ---------------------------------------------------------------------------------------------
# The credential.
# ---------------------------------------------------------------------------------------------
$credential = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $VMName
$guestUser = $credential.UserName
$guestSecret = $credential.GetNetworkCredential().Password
if ([string]::IsNullOrWhiteSpace($guestSecret)) {
    throw 'The guest credential has an empty secret. Windows will not create a local account without one.'
}
if ($guestUser -notmatch '^[A-Za-z0-9._-]{1,20}$') {
    throw "Guest user name '$guestUser' is not a plain local account name. Refusing to build an answer file from it."
}
foreach ($ch in @('<', '>', '&')) {
    if ($guestSecret.Contains($ch)) {
        throw "The guest password contains '$ch', which would have to be XML-escaped and is not. Rotate it to a password without < > or &, or teach this script to escape."
    }
}

# ---------------------------------------------------------------------------------------------
# Fill the template.
# ---------------------------------------------------------------------------------------------
$templateText = Get-Content -LiteralPath $TemplatePath -Raw

$substitutions = [ordered]@{
    'GUEST_USERNAME' = $guestUser
    'GUEST_PASSWORD' = $guestSecret
    'COMPUTER_NAME'  = $ComputerName
    'IMAGE_NAME'     = $ImageName
}

$filled = Get-FilledAnswerFile -TemplateText $templateText -Substitutions $substitutions -TemplatePath $TemplatePath

# What is about to be written is checked, the answer file and the first-logon script both: on the VM's
# console, an answer file Setup cannot parse looks the same as one it never found.
$volumeProblems = @(Get-AnswerVolumeProblems -FilledText $filled -FirstLogonText ([System.IO.File]::ReadAllText($FirstLogonScriptPath)))
if ($volumeProblems.Count -gt 0) {
    throw ("Refusing to build this answer volume:`n  " + ($volumeProblems -join "`n  ") + "`nTemplate: $TemplatePath`nFirst-logon script: $FirstLogonScriptPath")
}

# ---------------------------------------------------------------------------------------------
# Stage the volume's contents and build the ISO.
# ---------------------------------------------------------------------------------------------
$staging = Join-Path $outFull 'answer-volume'
$builderUsed = New-AnswerImage -Staging $staging -Filled $filled -FirstLogonScriptPath $FirstLogonScriptPath -IsoPath $isoPath -Label $VolumeLabel -Builder $IsoBuilder -OscdimgPath $OscdimgPath -Keep:$KeepStaging

# ---------------------------------------------------------------------------------------------
# The report. It names the user, because a wrong account looks the same as a wrong password, and
# never prints the password.
# ---------------------------------------------------------------------------------------------
Write-Host ''
Write-Host "Answer volume for '$VMName':"
Write-Host ("  iso            {0}" -f $isoPath)
Write-Host ("  size           {0:N0} bytes" -f (Get-Item -LiteralPath $isoPath).Length)
Write-Host ("  label          {0}" -f $VolumeLabel)
Write-Host ("  built with     {0}" -f $builderUsed)
Write-Host ("  account        {0} (local administrator, autologon)" -f $guestUser)
Write-Host ("  computer name  {0}" -f $ComputerName)
Write-Host ("  edition        {0}" -f $ImageName)
Write-Host ("  template       {0}" -f $TemplatePath)
if ($KeepStaging) { Write-Host ("  staging kept   {0}" -f $staging) }
Write-Host ''
Write-Host 'THIS ISO CONTAINS THE GUEST PASSWORD IN CLEAR TEXT. It is in gitignored scratch; do not'
Write-Host 'copy it anywhere tracked. Do not delete it by hand either: the second command below deletes'
Write-Host 'it once Windows setup has consumed it - after ejecting it and taking the first checkpoint'
Write-Host 'without it, because a checkpoint taken with the disc attached needs the file to restore.'
Write-Host ''
Write-Host 'Next:'
Write-Host ("  pwsh -File Testbed/host/New-TestbedVm.ps1 -Name {0} -IsoPath <windows.iso> -AnswerIsoPath {1} -Execute -Start" -f $VMName, $isoPath)
Write-Host ("  pwsh -File Testbed/host/New-TestbedVm.ps1 -Name {0} -CompleteInstall -Execute" -f $VMName)
