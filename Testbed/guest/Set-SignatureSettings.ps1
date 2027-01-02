# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Makes the signature setting an administrator can deploy, on an Outlook test guest before Outlook starts: a Group
    Policy that names every account's default signature, or the same default in Outlook's general mail settings. It also
    makes the test signatures the setting names, and the hub account's own defaults. Restoring the guest's checkpoint
    takes all of it away.

.DESCRIPTION
    Runs on a test guest, in Windows PowerShell 5.1, elevated (a session over PowerShell Direct is), with Outlook closed.
    Testbed/host/Invoke-LiveTierOnGuest.ps1 -SignatureSettings runs it before it starts Outlook.

    Why before Outlook starts, and not in the test: Outlook reads an administrator's policy and its accounts' own defaults
    when it starts, and does not see values written while it runs. And the live tests run not elevated, so they may only
    read HKCU\Software\Policies. The live test LiveSignatureSettingsTests.SetBeforeOutlookStarted_... then reads which
    signature Outlook itself puts in a new mail, a reply and a forward, and holds OutlookAI to the same.

    The hub account gets one default of its own, a third test signature: for new mail under Preference, for replies and
    forwards under GroupPolicy and PreferenceNoOwnNew. So each run shows for one kind of mail whether the setting or the
    account's own default wins, and for the other what the setting does for an account that has no default.

    What -Execute does, in this order:
      1. Refuses, and writes nothing, unless it runs elevated on a test guest as its user, Outlook is closed, none of the
         plan's registry values is set and none of its signatures is in the signature folder. So it changes nothing that a
         person or an earlier run made.
      2. Makes the signatures (manage_signature create) and the hub account's own defaults (manage_signature set_default)
         through the shipped MCP server, which is tested, and never touches the signature folder itself. Each signature's
         HTML holds its own name, so a mail shows which one went in. This comes before step 3, because manage_signature
         refuses every write while a policy or a deployed setting names a default.
      3. Writes the plan's two registry values.
      4. Reads everything back through list_signatures and the registry, and says VERDICT: SET, or VERDICT: NOT-SET with
         what is not as planned.

    On the Exchange VM it refuses, because that machine keeps its state from run to run and nothing would undo this. One
    case is allowed: -Scenario NoSetting in the profile 'OutlookAI-Shared', which the live runner makes for the runs that
    read somebody else's mailbox (Docs/live-tier-on-the-vm.md section 4.21). The next ordinary run there starts from a
    checkpoint without that profile, its two defaults and its two test signatures. It also needs the four policy values
    that turn Office's connected experiences off: without them Outlook LTSC 2024 copies an Exchange account's signatures
    to its mailbox, and the account of that profile is a real one.

    Without -Execute or -Verify it is a dry run: it prints the plan and touches nothing.

    Exit codes: 0 SET, or the dry run; 1 NOT-SET; 4 refused.

.PARAMETER Scenario
    What to set:
      GroupPolicy         NewSignature and ReplySignature, naming two test signatures, in
                          HKCU\Software\Policies\Microsoft\Office\<version>\Common\MailSettings.
      Preference          The same two values in HKCU\Software\Microsoft\Office\<version>\Common\MailSettings.
      PreferenceNoOwnNew  The same as Preference, but the hub's own default is for replies instead of new mail. So the
                          deployed value for new mail meets an account that has none of its own.
      NoSetting           The control: no setting, and the hub's own defaults for new mail and for replies.

.PARAMETER ValueKind
    The type of the two registry values: ExpandString (REG_EXPAND_SZ), which signature vendors tell administrators to
    write, or String (REG_SZ). With either, Outlook LTSC 2024 puts an account's own default in a mail, not the policy's.

.PARAMETER Execute
    Makes the setting and checks it.

.PARAMETER Verify
    Only step 4. Writes nothing.

.PARAMETER SelfTest
    Checks the plans, the refusals and the verdict, and the MCP client against a stand-in server. Uses no OutlookAI server
    and no registry, and writes only the stand-in's script, in the temporary folder.

.PARAMETER Account
    The hub account's address. Without it, the hub that the staged live-test settings name (testHubStoreDisplayName).

.PARAMETER OutlookProfile
    The profile the hub account is in. The live tests run on the default one.

.PARAMETER OfficeVersion
    The Office version whose keys are written. The script refuses when Outlook keeps nothing under it.

.PARAMETER SettingsPath
    The live-test settings to read the hub from. Without it, those the live runner staged.

.PARAMETER ServerExe
    The MCP server to use.

.PARAMETER ReplyTimeoutSeconds
    How long to wait for each answer of the server.

.PARAMETER ExpectedUser
    The users a test guest may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.EXAMPLE
    & 'C:\OutlookAI-Q5\Set-SignatureSettings.ps1' -Scenario GroupPolicy -Execute
#>
[CmdletBinding()]
param(
    [ValidateSet('GroupPolicy', 'Preference', 'PreferenceNoOwnNew', 'NoSetting')] [string] $Scenario,
    [ValidateSet('ExpandString', 'String')] [string] $ValueKind = 'ExpandString',
    [switch]   $Execute,
    [switch]   $Verify,
    [switch]   $SelfTest,
    [string]   $Account,
    [string]   $OutlookProfile = 'OutlookAI-Tier',
    [string]   $OfficeVersion = '16.0',
    [string]   $SettingsPath,
    [string]   $ServerExe = 'C:\OutlookAI-Q5\server\OutlookAI.McpServer.exe',
    [int]      $ReplyTimeoutSeconds = 300,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-'
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
. (Join-Path $PSScriptRoot 'OutlookMapiInterop.ps1')
. (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
. (Join-Path $PSScriptRoot 'StagedLiveTestSettings.ps1')

$TestPrefix = 'OutlookAI-McpTest-'
$ExchangeComputerName = 'OAI-EXCHANGE'
# The Exchange VM's second profile, which the live runner makes (Invoke-LiveTierOnGuest.ps1 -SharedMailboxName), and the
# policy values that keep an account's signatures out of its mailbox. Each is 2 on every test guest.
$SharedProfileName = 'OutlookAI-Shared'
$ConnectedExperiencesKey = 'Software\Policies\Microsoft\office\16.0\common\privacy'
$ConnectedExperiencesValues = @('disconnectedstate', 'usercontentdisabled', 'downloadcontentdisabled', 'controllerconnectedservicesenabled')

# ---- Decisions, without a server or the registry. The self-test checks them.

# What a scenario sets: the registry key (under HKCU) and its two values, the hub's own defaults, and every test signature
# it names, in the order they are made.
function Get-SignatureSettingsPlan {
    param([string] $Scenario, [string] $OfficeVersion, [string] $ValueKind = 'ExpandString')
    if ($ValueKind -cne 'ExpandString' -and $ValueKind -cne 'String') { throw "'$ValueKind' is no value kind: ExpandString or String." }
    if ($Scenario -eq 'GroupPolicy') {
        $settingNew = $TestPrefix + 'Q200-Forced-New'
        $settingReply = $TestPrefix + 'Q200-Forced-Reply'
        $ownNew = $null
        $ownReply = $TestPrefix + 'Q200-Own-Reply'
        $key = "Software\Policies\Microsoft\Office\$OfficeVersion\Common\MailSettings"
        $token = 'groupPolicy'
    }
    elseif ($Scenario -eq 'Preference' -or $Scenario -eq 'PreferenceNoOwnNew') {
        $settingNew = $TestPrefix + 'Q201-Deployed-New'
        $settingReply = $TestPrefix + 'Q201-Deployed-Reply'
        $ownNew = $TestPrefix + 'Q201-Own-New'
        $ownReply = $null
        if ($Scenario -eq 'PreferenceNoOwnNew') {
            $ownNew = $null
            $ownReply = $TestPrefix + 'Q201-Own-Reply'
        }
        $key = "Software\Microsoft\Office\$OfficeVersion\Common\MailSettings"
        $token = 'preference'
    }
    elseif ($Scenario -eq 'NoSetting') {
        # The control writes no value. It only reads the deployed setting's key, to be sure that it holds none.
        $settingNew = $null
        $settingReply = $null
        $ownNew = $TestPrefix + 'Q156-Own-New'
        $ownReply = $TestPrefix + 'Q156-Own-Reply'
        $key = "Software\Microsoft\Office\$OfficeVersion\Common\MailSettings"
        $token = $null
    }
    else { throw "'$Scenario' is no scenario: GroupPolicy, Preference, PreferenceNoOwnNew or NoSetting." }
    $signatures = @(@($settingNew, $settingReply, $ownNew, $ownReply) | Where-Object { $_ })
    return [pscustomobject]@{
        Scenario      = $Scenario
        Source        = $token
        Key           = $key
        ValueKind     = $ValueKind
        WritesSetting = ($null -ne $settingNew)
        SettingNew    = $settingNew
        SettingReply  = $settingReply
        OwnNew        = $ownNew
        OwnReply      = $ownReply
        Signatures    = $signatures
    }
}

# The HTML of a test signature. It holds the signature's name, so a mail says which one went into it.
function Get-SignatureHtml {
    param([string] $Name)
    return "<p>OutlookAI signature step</p><p>$Name</p>"
}

# Why -Execute may not run here, or '' when it may. In $Observed, ConnectedExperiencesOn holds the names of
# $ConnectedExperiencesValues that are not 2; ValuesSet, the names of the plan's registry values that are already set;
# SignaturesThere, the plan's signatures that are already in the folder; AccountsOfProfile, the accounts of $Profile.
function Get-StepRefusal {
    param([object] $Plan, [hashtable] $Observed, [string] $Account, [string] $Profile)
    if (@($ExpectedUser | Where-Object { $_ -eq $Observed.User }).Count -eq 0) { return "the session is '$($Observed.User)', not one of: $($ExpectedUser -join ', ')" }
    if (-not ([string]$Observed.Computer).StartsWith($ExpectedComputerNamePrefix, [System.StringComparison]::OrdinalIgnoreCase)) { return "'$($Observed.Computer)' is not a test guest (its name must start with '$ExpectedComputerNamePrefix')" }
    if ([string]::Equals([string]$Observed.Computer, $ExchangeComputerName, [System.StringComparison]::OrdinalIgnoreCase)) {
        if ($Plan.Scenario -cne 'NoSetting' -or $Profile -cne $SharedProfileName) { return "this is the Exchange VM, whose state is carried from run to run - no checkpoint restore would take the setting away. Only -Scenario NoSetting for its second profile, '$SharedProfileName', may run here" }
        if (@($Observed.ConnectedExperiencesOn).Count -gt 0) { return "this is the Exchange VM and Office's connected experiences are not off here ($(@($Observed.ConnectedExperiencesOn) -join ', ') is not 2 under HKCU\$ConnectedExperiencesKey) - a signature made here could reach a real mailbox" }
    }
    if (-not $Observed.Elevated) { return 'the session is not elevated - a policy key is written by an administrator (session 0 over PowerShell Direct is one)' }
    if ($Observed.OutlookRunning) { return 'Outlook is running - the setting is made before Outlook starts, which reads it then' }
    if (@($Observed.ValuesSet).Count -gt 0) { return "HKCU\$($Plan.Key) already holds $(@($Observed.ValuesSet) -join ' and ') - this changes nothing it did not make" }
    if (@($Observed.SignaturesThere).Count -gt 0) { return "the signature folder already holds $(@($Observed.SignaturesThere) -join ', ') - this changes nothing it did not make" }
    if (-not $Account) { return 'no account: pass -Account, or stage the live-test settings that name the hub' }
    if (@($Observed.Profiles | Where-Object { [string]::Equals([string]$_, $Profile, [System.StringComparison]::OrdinalIgnoreCase) }).Count -eq 0) { return "there is no Outlook profile '$Profile'" }
    if (@($Observed.AccountsOfProfile | Where-Object { [string]::Equals([string]$_, $Account, [System.StringComparison]::OrdinalIgnoreCase) }).Count -eq 0) { return "profile '$Profile' has no mail account '$Account'" }
    return ''
}

# SET when every part of the plan is in place, else NOT-SET and what is not. $Observed holds the values and their types as
# Read-PlanValues returns them, and the policy, the account's row and the signatures as Read-ListedState returns them.
function Get-SettingsVerdict {
    param([object] $Plan, [hashtable] $Observed)
    $missing = New-Object System.Collections.Generic.List[string]
    $policy = $Observed.Policy
    if (-not $Plan.WritesSetting) {
        # The control: neither value is there, and OutlookAI reads no setting.
        foreach ($name in @('NewSignature', 'ReplySignature')) {
            if ($null -ne $Observed.Values[$name]) { $missing.Add("HKCU\$($Plan.Key)\$name holds '$($Observed.Values[$name])', where the control has none") }
        }
        if ($null -ne $policy -and ($policy.newMessage -or $policy.replyForward)) { $missing.Add("OutlookAI reads a setting ('$($policy.newMessage)', '$($policy.replyForward)') where the control has none") }
    }
    foreach ($pair in @(@('NewSignature', $Plan.SettingNew), @('ReplySignature', $Plan.SettingReply))) {
        if (-not $Plan.WritesSetting) { break }
        $data = $Observed.Values[$pair[0]]
        if ([string]$data -cne $pair[1]) { $missing.Add("HKCU\$($Plan.Key)\$($pair[0]) is '$data', not '$($pair[1])'") }
        $kind = [string]$Observed.Kinds[$pair[0]]
        if ($null -ne $data -and $kind -cne $Plan.ValueKind) { $missing.Add("HKCU\$($Plan.Key)\$($pair[0]) is a $kind value, not $($Plan.ValueKind)") }
    }
    if (-not $Plan.WritesSetting) { }
    elseif ($null -eq $policy) { $missing.Add('list_signatures reported no policy or deployed default') }
    else {
        if ([string]$policy.newMessage -cne $Plan.SettingNew -or [string]$policy.newMessageFrom -cne $Plan.Source) { $missing.Add("OutlookAI reads the new-mail default as '$($policy.newMessage)' from '$($policy.newMessageFrom)', not '$($Plan.SettingNew)' from '$($Plan.Source)'") }
        if ([string]$policy.replyForward -cne $Plan.SettingReply -or [string]$policy.replyForwardFrom -cne $Plan.Source) { $missing.Add("OutlookAI reads the reply default as '$($policy.replyForward)' from '$($policy.replyForwardFrom)', not '$($Plan.SettingReply)' from '$($Plan.Source)'") }
    }
    $own = $Observed.Own
    if ($null -eq $own) { $missing.Add("the account's row is not in the profile list_signatures reports") }
    else {
        if ([string]$own.newMessage -cne [string]$Plan.OwnNew) { $missing.Add("the account's own new-mail default is '$($own.newMessage)', not '$($Plan.OwnNew)'") }
        $expectedReply = [string]$Plan.OwnReply
        if ([string]$own.replyForward -cne $expectedReply) { $missing.Add("the account's own reply default is '$($own.replyForward)', not '$expectedReply'") }
    }
    foreach ($name in $Plan.Signatures) {
        if (@($Observed.Signatures | Where-Object { [string]$_ -ceq $name }).Count -eq 0) { $missing.Add("signature '$name' is not listed") }
    }
    $verdict = 'SET'
    if ($missing.Count -gt 0) { $verdict = 'NOT-SET' }
    return [pscustomobject]@{ Verdict = $verdict; Missing = @($missing) }
}

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "Set-SignatureSettings.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Pure: no server, no registry, no file."

    $g = Get-SignatureSettingsPlan 'GroupPolicy' '16.0'
    Assert-SelfTestEqual 'the policy is Group Policy''s MailSettings key' 'Software\Policies\Microsoft\Office\16.0\Common\MailSettings' $g.Key
    Assert-SelfTestEqual 'and list_signatures names its source groupPolicy' 'groupPolicy' $g.Source
    Assert-SelfTestEqual 'it names a new-mail and a reply default, and the hub has its own reply default' @('OutlookAI-McpTest-Q200-Forced-New', 'OutlookAI-McpTest-Q200-Forced-Reply', 'OutlookAI-McpTest-Q200-Own-Reply') $g.Signatures
    Assert-SelfTestEqual 'and no new-mail default of its own' @('OutlookAI-McpTest-Q200-Own-Reply', 'True') @($g.OwnReply, ($null -eq $g.OwnNew))
    $p = Get-SignatureSettingsPlan 'Preference' '16.0'
    Assert-SelfTestEqual 'the deployed default is in Outlook''s own MailSettings, not a policy' 'Software\Microsoft\Office\16.0\Common\MailSettings' $p.Key
    Assert-SelfTestEqual 'and list_signatures names its source preference' 'preference' $p.Source
    Assert-SelfTestEqual 'the hub has its own new-mail default only' @('OutlookAI-McpTest-Q201-Own-New', 'True') @($p.OwnNew, ($null -eq $p.OwnReply))
    Assert-SelfTestEqual 'three signatures' 3 @($p.Signatures).Count
    $n = Get-SignatureSettingsPlan 'PreferenceNoOwnNew' '16.0'
    Assert-SelfTestEqual 'the third scenario is the deployed setting too' @('Software\Microsoft\Office\16.0\Common\MailSettings', 'preference') @($n.Key, $n.Source)
    Assert-SelfTestEqual 'and the hub has its own reply default only' @('OutlookAI-McpTest-Q201-Deployed-New', 'OutlookAI-McpTest-Q201-Deployed-Reply', 'OutlookAI-McpTest-Q201-Own-Reply', 'True') (@($n.Signatures) + @($null -eq $n.OwnNew))
    $c = Get-SignatureSettingsPlan 'NoSetting' '16.0'
    Assert-SelfTestEqual 'the control writes no setting, and gives the hub both own defaults' @('False', 'OutlookAI-McpTest-Q156-Own-New', 'OutlookAI-McpTest-Q156-Own-Reply') (@($c.WritesSetting) + @($c.Signatures))
    Assert-SelfTestEqual 'the other three write theirs' @('True', 'True', 'True') @($g.WritesSetting, $p.WritesSetting, $n.WritesSetting)
    foreach ($plan in @($g, $p, $n, $c)) {
        foreach ($name in $plan.Signatures) {
            Assert-SelfTestEqual "$name is a test signature" $true $name.StartsWith($TestPrefix, [System.StringComparison]::Ordinal)
            Assert-SelfTestEqual "$name is in no other name of its plan" 1 @($plan.Signatures | Where-Object { $_.Contains($name) }).Count
        }
    }
    Assert-SelfTestEqual 'the Office major is the one asked for' 'Software\Policies\Microsoft\Office\17.0\Common\MailSettings' (Get-SignatureSettingsPlan 'GroupPolicy' '17.0').Key
    Assert-SelfTestEqual 'the values are expandable strings unless asked otherwise' @('ExpandString', 'String') @($g.ValueKind, (Get-SignatureSettingsPlan 'Preference' '16.0' 'String').ValueKind)
    $threw = $false; try { [void](Get-SignatureSettingsPlan 'GroupPolicy' '16.0' 'Binary') } catch { $threw = $true }
    Assert-SelfTestEqual 'an unknown value kind is refused' $true $threw
    $threw = $false; try { [void](Get-SignatureSettingsPlan 'CloudPolicy' '16.0') } catch { $threw = $true }
    Assert-SelfTestEqual 'an unknown scenario is refused' $true $threw
    Assert-SelfTestEqual 'a signature''s HTML holds its own name' $true ((Get-SignatureHtml 'OutlookAI-McpTest-X').Contains('<p>OutlookAI-McpTest-X</p>'))

    $ok = @{ User = 'vmadmin'; Computer = 'OAI-UNINDEXED'; Elevated = $true; OutlookRunning = $false; ValuesSet = @(); SignaturesThere = @(); Profiles = @('OutlookAI-Tier', 'CorpusProfile'); AccountsOfProfile = @('tier@vm.invalid', 'identity@vm.invalid') }
    Assert-SelfTestEqual 'a closed Outlook on a test guest, elevated, may be set' '' (Get-StepRefusal $g $ok 'tier@vm.invalid' 'OutlookAI-Tier')
    $cases = [ordered]@{
        'another user'          = @{ User = 'someone' }
        'another machine'       = @{ Computer = 'WORKSTATION' }
        'the Exchange VM'       = @{ Computer = 'oai-exchange' }
        'not elevated'          = @{ Elevated = $false }
        'Outlook running'       = @{ OutlookRunning = $true }
        'a value already there' = @{ ValuesSet = @('NewSignature') }
        'a signature there'     = @{ SignaturesThere = @('OutlookAI-McpTest-Q200-Own-New') }
        'no such profile'       = @{ Profiles = @('Outlook') }
        'no such account'       = @{ AccountsOfProfile = @('identity@vm.invalid') }
    }
    foreach ($case in $cases.Keys) {
        $o = @{}
        foreach ($k in $ok.Keys) { $o[$k] = $ok[$k] }
        foreach ($k in $cases[$case].Keys) { $o[$k] = $cases[$case][$k] }
        Assert-SelfTestEqual "refused: $case" $true ((Get-StepRefusal $g $o 'tier@vm.invalid' 'OutlookAI-Tier') -ne '')
    }
    $second = @{}
    foreach ($k in $ok.Keys) { $second[$k] = $ok[$k] }
    $second['Computer'] = 'OAI-EXCHANGE'; $second['Profiles'] = @('Outlook', 'OutlookAI-Shared'); $second['ConnectedExperiencesOn'] = @()
    Assert-SelfTestEqual 'the control may run in the Exchange VM''s second profile' '' (Get-StepRefusal $c $second 'tier@vm.invalid' 'OutlookAI-Shared')
    Assert-SelfTestEqual 'and in no other profile there' $true ((Get-StepRefusal $c $second 'tier@vm.invalid' 'Outlook').Contains('Exchange VM'))
    foreach ($plan in @($g, $p, $n)) { Assert-SelfTestEqual "nor $($plan.Scenario) in the second" $true ((Get-StepRefusal $plan $second 'tier@vm.invalid' 'OutlookAI-Shared').Contains('Exchange VM')) }
    $second['ConnectedExperiencesOn'] = @('disconnectedstate')
    Assert-SelfTestEqual 'nor while Office may copy a signature to the mailbox' $true ((Get-StepRefusal $c $second 'tier@vm.invalid' 'OutlookAI-Shared').Contains('disconnectedstate is not 2'))
    Assert-SelfTestEqual 'refused: no account' $true ((Get-StepRefusal $g $ok '' 'OutlookAI-Tier') -ne '')
    Assert-SelfTestEqual 'the profile and the account are compared ignoring case' '' (Get-StepRefusal $g $ok 'TIER@vm.invalid' 'outlookai-tier')

    $set = @{
        Values     = @{ NewSignature = $g.SettingNew; ReplySignature = $g.SettingReply }
        Kinds      = @{ NewSignature = 'ExpandString'; ReplySignature = 'ExpandString' }
        Policy     = [pscustomobject]@{ newMessage = $g.SettingNew; newMessageFrom = 'groupPolicy'; replyForward = $g.SettingReply; replyForwardFrom = 'groupPolicy' }
        Own        = [pscustomobject]@{ newMessage = $null; replyForward = $g.OwnReply }
        Signatures = @($g.Signatures) + @('Identity')
    }
    $v = Get-SettingsVerdict $g $set
    Assert-SelfTestEqual 'everything in place is SET' @('SET', '0') @($v.Verdict, @($v.Missing).Count)
    $wrongSource = @{}
    foreach ($k in $set.Keys) { $wrongSource[$k] = $set[$k] }
    $wrongSource['Policy'] = [pscustomobject]@{ newMessage = $g.SettingNew; newMessageFrom = 'preference'; replyForward = $g.SettingReply; replyForwardFrom = 'groupPolicy' }
    Assert-SelfTestEqual 'a default read from the wrong source is NOT-SET' 'NOT-SET' (Get-SettingsVerdict $g $wrongSource).Verdict
    $wrongKind = @{}
    foreach ($k in $set.Keys) { $wrongKind[$k] = $set[$k] }
    $wrongKind['Kinds'] = @{ NewSignature = 'String'; ReplySignature = 'ExpandString' }
    $v = Get-SettingsVerdict $g $wrongKind
    Assert-SelfTestEqual 'a value of the other kind is NOT-SET, and named' $true ($v.Verdict -eq 'NOT-SET' -and (@($v.Missing)[0]).Contains('a String value, not ExpandString'))
    $noReply = @{}
    foreach ($k in $set.Keys) { $noReply[$k] = $set[$k] }
    $noReply['Values'] = @{ NewSignature = $g.SettingNew; ReplySignature = $null }
    $v = Get-SettingsVerdict $g $noReply
    Assert-SelfTestEqual 'a value not written is NOT-SET, and named' $true ($v.Verdict -eq 'NOT-SET' -and (@($v.Missing)[0]).Contains('ReplySignature'))
    $noSignature = @{}
    foreach ($k in $set.Keys) { $noSignature[$k] = $set[$k] }
    $noSignature['Signatures'] = @($g.SettingNew)
    Assert-SelfTestEqual 'a signature not listed is NOT-SET' 2 @((Get-SettingsVerdict $g $noSignature).Missing).Count
    $pSet = @{
        Values     = @{ NewSignature = $p.SettingNew; ReplySignature = $p.SettingReply }
        Kinds      = @{ NewSignature = 'ExpandString'; ReplySignature = 'ExpandString' }
        Policy     = [pscustomobject]@{ newMessage = $p.SettingNew; newMessageFrom = 'preference'; replyForward = $p.SettingReply; replyForwardFrom = 'preference' }
        Own        = [pscustomobject]@{ newMessage = $p.OwnNew; replyForward = $null }
        Signatures = @($p.Signatures)
    }
    Assert-SelfTestEqual 'the deployed setting with no own reply default is SET' 'SET' (Get-SettingsVerdict $p $pSet).Verdict
    $gOwnReply = @{}
    foreach ($k in $set.Keys) { $gOwnReply[$k] = $set[$k] }
    $gOwnReply['Own'] = [pscustomobject]@{ newMessage = 'Identity'; replyForward = $g.OwnReply }
    Assert-SelfTestEqual 'under the policy too, an own default the plan did not set is NOT-SET' 'NOT-SET' (Get-SettingsVerdict $g $gOwnReply).Verdict
    $pSet['Own'] = [pscustomobject]@{ newMessage = $p.OwnNew; replyForward = 'Identity' }
    Assert-SelfTestEqual 'an own reply default the plan did not set is NOT-SET' 'NOT-SET' (Get-SettingsVerdict $p $pSet).Verdict
    $nSet = @{
        Values     = @{ NewSignature = $n.SettingNew; ReplySignature = $n.SettingReply }
        Kinds      = @{ NewSignature = 'ExpandString'; ReplySignature = 'ExpandString' }
        Policy     = [pscustomobject]@{ newMessage = $n.SettingNew; newMessageFrom = 'preference'; replyForward = $n.SettingReply; replyForwardFrom = 'preference' }
        Own        = [pscustomobject]@{ newMessage = $null; replyForward = $n.OwnReply }
        Signatures = @($n.Signatures)
    }
    Assert-SelfTestEqual 'the deployed setting with no own new-mail default is SET' 'SET' (Get-SettingsVerdict $n $nSet).Verdict
    $nSet['Own'] = [pscustomobject]@{ newMessage = $p.OwnNew; replyForward = $n.OwnReply }
    Assert-SelfTestEqual 'and NOT-SET when the hub has a new-mail default of its own' 'NOT-SET' (Get-SettingsVerdict $n $nSet).Verdict
    $cSet = @{
        Values     = @{ NewSignature = $null; ReplySignature = $null }
        Kinds      = @{ NewSignature = $null; ReplySignature = $null }
        Policy     = [pscustomobject]@{ newMessage = $null; newMessageFrom = $null; replyForward = $null; replyForwardFrom = $null }
        Own        = [pscustomobject]@{ newMessage = $c.OwnNew; replyForward = $c.OwnReply }
        Signatures = @($c.Signatures)
    }
    Assert-SelfTestEqual 'the control with both own defaults and no setting is SET' 'SET' (Get-SettingsVerdict $c $cSet).Verdict
    $cSet['Values'] = @{ NewSignature = 'Somebody'; ReplySignature = $null }
    Assert-SelfTestEqual 'and NOT-SET where a setting is there after all' 'NOT-SET' (Get-SettingsVerdict $c $cSet).Verdict
    Assert-SelfTestEqual 'no policy at all is NOT-SET' 'NOT-SET' (Get-SettingsVerdict $g @{ Values = @{}; Kinds = @{}; Policy = $null; Own = $null; Signatures = @() }).Verdict

    # The stdio client's pure parts (McpStdioClient.ps1).
    Assert-SelfTestEqual 'a request carries its id and params' '{"jsonrpc":"2.0","method":"tools/call","id":7,"params":{"name":"list_signatures"}}' (ConvertTo-McpMessage -Method 'tools/call' -Params ([ordered]@{ name = 'list_signatures' }) -Id 7)
    Assert-SelfTestEqual 'a notification carries no id' '{"jsonrpc":"2.0","method":"notifications/initialized"}' (ConvertTo-McpMessage -Method 'notifications/initialized' -Notification)
    Assert-SelfTestEqual 'the reply to the request is found' 'ok' (Get-McpReplyFor '{"jsonrpc":"2.0","id":7,"result":{"v":"ok"}}' 7).result.v
    Assert-SelfTestEqual 'another request''s reply is skipped' $true ($null -eq (Get-McpReplyFor '{"jsonrpc":"2.0","id":8,"result":{}}' 7))
    Assert-SelfTestEqual 'a notification is skipped' $true ($null -eq (Get-McpReplyFor '{"jsonrpc":"2.0","method":"notifications/message","params":{}}' 7))
    Assert-SelfTestEqual 'a line that is not JSON is skipped' $true ($null -eq (Get-McpReplyFor 'info: starting' 7))
    $answer = Get-McpToolResult ('{"jsonrpc":"2.0","id":3,"result":{"content":[{"type":"text","text":"{\"name\":\"x\"}"}]}}' | ConvertFrom-Json) 'manage_signature'
    Assert-SelfTestEqual 'a tool''s answer is its text, parsed' 'x' $answer.name
    $threw = $false; try { [void](Get-McpToolResult ('{"jsonrpc":"2.0","id":3,"result":{"isError":true,"content":[{"type":"text","text":"{\"error\":{\"type\":\"InvalidArgument\"}}"}]}}' | ConvertFrom-Json) 'manage_signature') } catch { $threw = $_.Exception.Message.Contains('manage_signature refused') }
    Assert-SelfTestEqual 'a tool''s refusal throws, naming the tool' $true $threw
    $threw = $false; try { [void](Get-McpToolResult ('{"jsonrpc":"2.0","id":3,"error":{"code":-32602,"message":"bad"}}' | ConvertFrom-Json) 'list_signatures') } catch { $threw = $_.Exception.Message.Contains('list_signatures failed') }
    Assert-SelfTestEqual 'a JSON-RPC error throws' $true $threw
    Assert-SelfTestEqual 'an error answer to the request is its reply too' '-32601' ([string](Get-McpReplyFor '{"jsonrpc":"2.0","id":3,"error":{"code":-32601}}' 3).error.code)
    Assert-SelfTestEqual 'a line that carries the id but neither a result nor an error is no reply' $true ($null -eq (Get-McpReplyFor '{"jsonrpc":"2.0","id":7,"method":"sampling/createMessage","params":{}}' 7))

    $slow = '{"jsonrpc":"2.0","id":3,"result":{"content":[{"type":"text","text":"{\"status\":\"still_running\",\"call\":\"5f0c2a9be1d34786a0b1c2d3e4f50617\",\"tool\":\"list_folders\"}"}]}}' | ConvertFrom-Json
    Assert-SelfTestEqual 'a call that still runs is known by its value' '5f0c2a9be1d34786a0b1c2d3e4f50617' (Get-McpStillRunningCall $slow)
    Assert-SelfTestEqual 'and a tool''s own answer is not taken for one' $true ($null -eq (Get-McpStillRunningCall ('{"jsonrpc":"2.0","id":3,"result":{"content":[{"type":"text","text":"{\"name\":\"still_running\"}"}]}}' | ConvertFrom-Json)))

    # The client against a stand-in server, for what the checks above cannot show: reading, a silence, the read that a
    # silence leaves waiting, and the end. The stand-in is a Windows PowerShell that answers each request on a line of its
    # own, after a notification that carries the request's id in its params, and takes 4 s over one called 'slow'.
    $standIn = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-mcp-standin-' + [guid]::NewGuid().ToString('N') + '.ps1')
    $standInText = @'
$reader = [Console]::In
[Console]::Error.WriteLine('stand-in: started')
while ($null -ne ($line = $reader.ReadLine())) {
    $m = $line | ConvertFrom-Json
    if (-not ($m.PSObject.Properties.Name -contains 'id')) { continue }
    if ($m.method -eq 'slow') { Start-Sleep -Seconds 4 }
    if ($m.method -eq 'tools/call') {
        $text = '{\"done\":\"' + $m.params.arguments.call + '\"}'
        if ($m.params.name -ne 'wait_for_result') { $text = '{\"status\":\"still_running\",\"call\":\"5f0c2a9be1d34786a0b1c2d3e4f50617\"}' }
        [Console]::Out.WriteLine('{"jsonrpc":"2.0","id":' + $m.id + ',"result":{"content":[{"type":"text","text":"' + $text + '"}]}}')
        [Console]::Out.Flush()
        continue
    }
    [Console]::Out.WriteLine('{"jsonrpc":"2.0","method":"notifications/message","params":{"id":' + $m.id + '}}')
    [Console]::Out.WriteLine('{"jsonrpc":"2.0","id":' + $m.id + ',"result":{"method":"' + $m.method + '"}}')
    [Console]::Out.Flush()
}
[Console]::Error.WriteLine('stand-in: input closed')
'@
    [System.IO.File]::WriteAllText($standIn, $standInText)
    $standInShell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $s = $null
    $inputBefore = [Console]::InputEncoding
    try {
        # The hardest case for the start: on a console set to UTF-8 no byte-order mark may reach the server.
        [Console]::InputEncoding = New-Object System.Text.UTF8Encoding($true)
        $s = Start-McpStdioServer -ServerExe $standInShell -ArgumentList ('-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' + $standIn + '"') -TimeoutSeconds 30
        Assert-SelfTestEqual 'the client starts a server and initializes it, also from a UTF-8 console: request 1, then the initialized notification' 2 $s.NextId
        Assert-SelfTestEqual 'a request is answered by its own reply, past a notification that carries its id' 'tools/list' ([string](Invoke-McpRequest -Session $s -Method 'tools/list').result.method)
        $slowId = Send-McpRequest -Session $s -Method 'slow'
        Assert-SelfTestEqual 'a request sent now is numbered next, for a reply read later' 3 $slowId
        Assert-SelfTestEqual 'a reply that has not come within its time is $null with -NullWhenNone' $true ($null -eq (Read-McpReply -Session $s -Id $slowId -TimeoutSeconds 1 -NullWhenNone))
        Assert-SelfTestEqual 'and the read still waiting is kept for the next call' $true ($null -ne $s.PendingRead)
        Assert-SelfTestEqual 'which takes it up: the late reply is skipped and the next request''s found' 'ping' ([string](Invoke-McpRequest -Session $s -Method 'ping').result.method)
        Assert-SelfTestEqual 'and the line a reply came in is kept as the server wrote it' $true ([string]$s.LastReplyLine).Contains('"method":"ping"')
        Assert-SelfTestEqual 'a tool call that answers still_running is waited for by its value' '5f0c2a9be1d34786a0b1c2d3e4f50617' (Invoke-McpTool -Session $s -Tool 'list_folders').done
        $threw = ''
        try { [void](Read-McpReply -Session $s -Id 999 -TimeoutSeconds 1) } catch { $threw = $_.Exception.Message }
        Assert-SelfTestEqual 'without -NullWhenNone a silence throws, naming the request' $true ($threw.Contains('request 999'))
        $stderr = Stop-McpStdioServer -Session $s -WaitMilliseconds 15000
        Assert-SelfTestEqual 'closing its input ends the server, and what it wrote to standard error comes back to the end' 'True|True' ('{0}|{1}' -f $s.Process.HasExited, $stderr.Contains('stand-in: input closed'))
        $s = $null
    }
    finally {
        if ($null -ne $s) { [void](Stop-McpStdioServer -Session $s -WaitMilliseconds 5000 -KillIfStillRunning) }
        [Console]::InputEncoding = $inputBefore
        Remove-Item -LiteralPath $standIn -Force -ErrorAction SilentlyContinue
    }

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- The guest.

if (-not $Scenario) { Write-Host 'REFUSED: name the setting with -Scenario GroupPolicy or -Scenario Preference.'; exit 4 }
if (-not $PSBoundParameters.ContainsKey('Account')) {
    $path = $SettingsPath
    if (-not $path) { $path = $StagedSettingsPath }
    $Account = Get-StagedSettingsValue $path 'testHubStoreDisplayName'
}
$plan = Get-SignatureSettingsPlan $Scenario $OfficeVersion $ValueKind
Write-Host "scenario  : $($plan.Scenario) - HKCU\$($plan.Key): NewSignature='$($plan.SettingNew)', ReplySignature='$($plan.SettingReply)', as $($plan.ValueKind)"
Write-Host "own       : $Account in profile '$OutlookProfile': new mail '$(if ($plan.OwnNew) { $plan.OwnNew } else { '(none)' })', replies and forwards '$(if ($plan.OwnReply) { $plan.OwnReply } else { '(none)' })'"
Write-Host "signatures: $($plan.Signatures -join ', ')"

if (-not $Execute -and -not $Verify) {
    Write-Host 'DRY RUN - nothing touched. -Execute makes the setting (elevated, Outlook closed); -Verify reads it back.'
    exit 0
}

# The plan's registry values as they are now: Values (name -> data, unexpanded, or $null) and Kinds (name -> type, or
# $null).
function Read-PlanValues {
    $values = @{ NewSignature = $null; ReplySignature = $null }
    $kinds = @{ NewSignature = $null; ReplySignature = $null }
    $path = "HKCU:\$($plan.Key)"
    if (Test-Path -LiteralPath $path) {
        $item = Get-Item -LiteralPath $path
        foreach ($name in @('NewSignature', 'ReplySignature')) {
            $values[$name] = $item.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
            if ($null -ne $values[$name]) { $kinds[$name] = [string]$item.GetValueKind($name) }
        }
    }
    return @{ Values = $values; Kinds = $kinds }
}

# What list_signatures says of the setting, of the account in its profile, and of the signatures there are.
function Read-ListedState {
    param([hashtable] $Session)
    $listing = Invoke-McpTool -Session $Session -Tool 'list_signatures'
    $row = $null
    foreach ($p in @($listing.profiles)) {
        if ([string]::Equals([string]$p.name, $OutlookProfile, [System.StringComparison]::OrdinalIgnoreCase)) {
            foreach ($a in @($p.accounts)) {
                if ([string]::Equals([string]$a.account, $Account, [System.StringComparison]::OrdinalIgnoreCase)) { $row = $a }
            }
        }
    }
    return @{ Listing = $listing; Policy = $listing.policy; Own = $row; Signatures = @($listing.signatures | ForEach-Object { [string]$_.name }) }
}

function Show-Verdict([object] $Verdict) {
    if ($Verdict.Verdict -eq 'SET') {
        Write-Host "VERDICT: SET - $($plan.Scenario): the setting, its signatures and the account's own defaults are in place; Outlook reads them when it starts."
        return 0
    }
    Write-Host 'VERDICT: NOT-SET'
    foreach ($m in $Verdict.Missing) { Write-Host "  - $m" }
    return 1
}

# The guard comes first. Get-StepRefusal below then says whether -Execute may run here.
Assert-TestbedGuest -ExpectedUser $ExpectedUser

$session = $null
$code = 1
try {
    if (-not (Test-Path -LiteralPath $ServerExe)) { Write-Host "REFUSED: the MCP server is not at $ServerExe - the live runner stages it there."; exit 4 }
    if (-not (Test-Path -LiteralPath "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook")) { Write-Host "REFUSED: Outlook keeps nothing under Office $OfficeVersion here - name the major with -OfficeVersion."; exit 4 }
    $session = Start-McpStdioServer -ServerExe $ServerExe -ClientName 'set-signature-settings' -TimeoutSeconds $ReplyTimeoutSeconds
    $before = Read-ListedState $session

    if ($Execute) {
        $values = (Read-PlanValues).Values
        $observed = @{
            User              = $env:USERNAME
            Computer          = $env:COMPUTERNAME
            Elevated          = (Test-IsElevated)
            ConnectedExperiencesOn = @($ConnectedExperiencesValues | Where-Object { (Get-ItemProperty -LiteralPath "HKCU:\$ConnectedExperiencesKey" -Name $_ -ErrorAction SilentlyContinue).$_ -ne 2 })
            OutlookRunning    = (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -gt 0)
            ValuesSet         = @($values.Keys | Where-Object { $null -ne $values[$_] } | Sort-Object)
            SignaturesThere   = @($plan.Signatures | Where-Object { $before.Signatures -contains $_ })
            Profiles          = @($before.Listing.profiles | ForEach-Object { [string]$_.name })
            AccountsOfProfile = @($before.Listing.profiles | Where-Object { [string]::Equals([string]$_.name, $OutlookProfile, [System.StringComparison]::OrdinalIgnoreCase) } | ForEach-Object { @($_.accounts) } | ForEach-Object { [string]$_.account })
        }
        $refusal = Get-StepRefusal $plan $observed $Account $OutlookProfile
        if ($refusal) { Write-Host "REFUSED: $refusal. Nothing was written."; exit 4 }

        foreach ($name in $plan.Signatures) {
            [void](Invoke-McpTool -Session $session -Tool 'manage_signature' -Arguments @{ action = 'create'; name = $name; body_html = (Get-SignatureHtml $name) })
            Write-Host "made      : $name"
        }
        $defaults = @()
        if ($plan.OwnNew) { $defaults += [pscustomobject]@{ Name = $plan.OwnNew; Scope = 'new' } }
        if ($plan.OwnReply) { $defaults += [pscustomobject]@{ Name = $plan.OwnReply; Scope = 'reply' } }
        foreach ($d in $defaults) {
            [void](Invoke-McpTool -Session $session -Tool 'manage_signature' -Arguments @{ action = 'set_default'; name = $d.Name; default_for = @{ profile = $OutlookProfile; account = $Account; scope = $d.Scope } })
            Write-Host "default   : $Account, $($d.Scope): $($d.Name)"
        }
        if ($plan.WritesSetting) {
            $path = "HKCU:\$($plan.Key)"
            if (-not (Test-Path -LiteralPath $path)) { New-Item -Path $path -Force | Out-Null }
            New-ItemProperty -LiteralPath $path -Name 'NewSignature' -PropertyType $plan.ValueKind -Value $plan.SettingNew -Force | Out-Null
            New-ItemProperty -LiteralPath $path -Name 'ReplySignature' -PropertyType $plan.ValueKind -Value $plan.SettingReply -Force | Out-Null
            Write-Host "written   : HKCU\$($plan.Key) NewSignature, ReplySignature, as $($plan.ValueKind)"
        }
        else { Write-Host 'written   : no setting - the control' }
    }

    $after = Read-ListedState $session
    $now = Read-PlanValues
    $code = Show-Verdict (Get-SettingsVerdict $plan @{ Values = $now.Values; Kinds = $now.Kinds; Policy = $after.Policy; Own = $after.Own; Signatures = $after.Signatures })
}
finally {
    [void](Stop-McpStdioServer -Session $session)
}
exit $code
