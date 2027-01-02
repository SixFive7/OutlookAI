# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Creates the live tests' own mail profile on an offline Outlook guest: one POP3 account on the mail sink of that machine,
    whose data file Outlook makes itself. Also stores the account's password and checks the result.

.DESCRIPTION
    Runs on an Outlook test guest, under Windows PowerShell 5.1. It refuses any other machine: it makes the next Outlook
    start build a profile and open it by default.

    The profile comes from a .prf file that Outlook imports at its next start (the registry value ImportPRF). That is the
    way without a bought component: Outlook's object model cannot make an account, and Extended MAPI makes no POP3 account.

    The template names no data file and no DefaultStore. Instead the registry value ForcePSTPath says where Outlook makes
    the data file. An account delivers into a data file that Outlook makes itself; into one that the .prf names it does not,
    because a .prf cannot carry the binary id that binds the two, and then making a draft fails.

    The steps, in this order, after Set-OfficeFirstRunSuppressed.ps1:

        .\New-TierProfile.ps1                 # dry run: prints the plan and changes nothing
        .\New-TierProfile.ps1 -Execute        # writes ForcePSTPath, the .prf and the Setup values
        <start Outlook once, in session 1, and let it settle: it imports the .prf and makes the data file>
        .\Rename-OutlookStore.ps1 -StoreFilePath C:\OutlookAI-Tier\Outlook.pst -DisplayName tier@vm.invalid -Execute
        <quit Outlook gracefully, Testbed/README.md step 4d>
        .\New-TierProfile.ps1 -StoreSinkPassword -Execute
        .\New-TierProfile.ps1 -Verify

    Make this profile before the corpus profile, so that the import happens at the machine's first Outlook start. At a later
    start the account came up without its data file, and had it only after one more start (Office 16.0.17932).

    The password is needed because Outlook without one asks for it at every start and never connects to the sink, so that no
    mail arrives and every test that waits for mail times out. The sink accepts any password.

    -Execute refuses when Outlook runs, when Office has no key for this user, when a profile of that name exists and -Force
    is not given, and when the template names a data file. It does not start Outlook.

    What it writes in the registry, all under HKCU\...\Outlook: -Execute sets ForcePSTPath and Setup\ImportPRF, and deletes
    Setup\First-Run and Setup\FirstRun, because Outlook ignores ImportPRF while one of them exists. -StoreSinkPassword writes
    the value 'POP3 Password' of each account that reads from the sink. -Verify removes ImportPRF when it is still there
    after the import, because a later start could then build the profile again. ForcePSTPath stays: every data file that
    Outlook makes by default from then on lands in -WorkDir too, that of a profile made with /PIM included.

    It never opens a store and never reads or writes a mail. It touches no other profile.

.PARAMETER ProfileName
    The profile to create.

.PARAMETER StoreDisplayName
    The name that the account's store has to get. Outlook calls the store it makes 'Outlook Data File', so this is only
    printed, in the line for Rename-OutlookStore.ps1. The live tests use that name as an address, so keep it the same as
    -EmailAddress.

.PARAMETER EmailAddress
    The account's address.

.PARAMETER AccountName
    The name of the account in Outlook.

.PARAMETER DisplayName
    The sender's name on mail from this account.

.PARAMETER Pop3User
    The POP3 user name. It has to be the part of the address before the @, which the sink uses as the mailbox name.

.PARAMETER WorkDir
    Where the rendered .prf goes and where Outlook makes the data file (Outlook.pst). Use a path without spaces: ImportPRF
    takes it without quotes.

.PARAMETER TemplatePath
    The .prf template. Default: tier-profile-forcepst.prf beside this script. A template that names a data file or a
    DefaultStore is refused before anything is written.

.PARAMETER SinkHost
    The address of the mail sink, for both POP3 and SMTP.

.PARAMETER Pop3Port
    The sink's POP3 port.

.PARAMETER SmtpPort
    The sink's SMTP port.

.PARAMETER OfficeVersion
    The version number in Office's registry paths. Every Outlook that OutlookAI supports uses 16.0.

.PARAMETER LogPath
    Where -Execute and -Verify write their report.

.PARAMETER Execute
    Write. Without it nothing changes and the plan is printed.

.PARAMETER Verify
    Check whether Outlook imported the profile as it should, and write the report to -LogPath. Removes ImportPRF when it is
    still set after the import, without -Execute. Touches no profile, no store and no mail. Safe to repeat.

.PARAMETER SelfTest
    Check the decisions this script makes, and exit. Touches nothing; opens only the templates beside this script.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.PARAMETER StoreSinkPassword
    Store a POP3 password on every account of -ProfileName whose POP3 server is -SinkHost. Writes only with -Execute, and
    refuses while Outlook runs; without -Execute it says what is stored now. Run it once Outlook has imported the account,
    and again after Add-IdentityAccount.ps1.

.PARAMETER StoredPop3Value
    The password to store. Any value will do. The sink writes it in its debug log, which proves that it arrived. The sink
    writes that log in blocks of 4 KB, so the line can come minutes later.

.PARAMETER Force
    Allow -Execute to proceed when a profile of the target name already exists.

.EXAMPLE
    .\New-TierProfile.ps1
    .\New-TierProfile.ps1 -Execute
    .\New-TierProfile.ps1 -Verify
#>
[CmdletBinding()]
param(
    [string] $ProfileName      = 'OutlookAI-Tier',
    [string] $StoreDisplayName = 'tier@vm.invalid',
    [string] $EmailAddress     = 'tier@vm.invalid',
    [string] $AccountName      = 'OutlookAI tier sink',
    [string] $DisplayName      = 'OutlookAI Tier',
    [string] $Pop3User         = 'tier',
    [string] $WorkDir          = 'C:\OutlookAI-Tier',
    [string] $SinkHost         = '127.0.0.1',
    [int]    $Pop3Port         = 110,
    [int]    $SmtpPort         = 25,
    [string] $OfficeVersion    = '16.0',
    [string] $TemplatePath,
    [string] $LogPath          = 'C:\OutlookAI-Tier\new-tier-profile.log',
    [string[]] $ExpectedUser   = @('vmadmin'),
    [string] $StoredPop3Value  = 'any-value',
    [switch] $StoreSinkPassword,
    [switch] $Execute,
    [switch] $Verify,
    [switch] $Force,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# ---- Pure decisions, which -SelfTest checks. No registry, no files, no output.

<#
    What is wrong with a template, as a list of reasons; empty means usable. Pure.

    A template that names a data file and points [General] DefaultStore at it imports without an error and leaves the POP3
    account without a delivery store, and making a draft then fails. The shape that works has neither, so each of the two is
    refused on its own too. A template without an internet account is no template for this profile.
#>
function Test-TierTemplateShape {
    param([string] $Text)

    $problems = @()
    if ([string]::IsNullOrEmpty($Text)) { return , @('the template is empty') }

    $section = ''
    $accounts = 0
    foreach ($raw in ($Text -split "`r?`n")) {
        $line = $raw.Trim()
        if ($line.Length -eq 0 -or $line.StartsWith(';')) { continue }
        if ($line.StartsWith('[') -and $line.EndsWith(']')) {
            $section = $line.Substring(1, $line.Length - 2).Trim()
            continue
        }
        $eq = $line.IndexOf('=')
        if ($eq -lt 1) { continue }
        $key = $line.Substring(0, $eq).Trim()
        $value = $line.Substring($eq + 1).Trim()
        if ($section -eq 'General' -and $key -eq 'DefaultStore') {
            $problems += "[General] carries DefaultStore=$value. DefaultStore binds the PROFILE's default store, not the POP3 account's delivery store: with it the account gets none."
        }
        if ($section -eq 'Service List' -and @('Personal Folders', 'Unicode Personal Folders') -contains $value) {
            $problems += "[Service List] names a PST service ($key=$value). The template must name none and let Outlook mint the delivery store under ForcePSTPath; a named PST is a store Outlook does not bind to the account."
        }
        if ($section -eq 'Internet Account List' -and $key -like 'Account*' -and $value.Length -gt 0) { $accounts++ }
    }
    if ($accounts -eq 0) { $problems += 'the template has no [Internet Account List] entry, so it would create no POP3 account - it is not a tier template.' }
    return , $problems
}

<#
    What -Execute does about ForcePSTPath, which decides where Outlook makes the account's data file. Pure.

    Decision: AlreadySet | Set | Replace | RefusePolicy | RefuseKind.
      RefusePolicy  a policy names another directory. It outranks the user's value, so the data file would be made there and
                    the later steps would look in the wrong place.
      RefuseKind    the value exists and is no string.
#>
function Resolve-ForcePstPathPlan {
    param(
        [string] $Current,
        [string] $CurrentKind,
        [Parameter(Mandatory = $true)] [string] $Wanted,
        [string[]] $PolicyValues
    )

    foreach ($policy in @($PolicyValues)) {
        if (-not [string]::IsNullOrEmpty($policy) -and $policy.TrimEnd('\') -ne $Wanted.TrimEnd('\')) {
            return [pscustomobject]@{ Decision = 'RefusePolicy'; Message = "A POLICY value ForcePSTPath = '$policy' is set, and policy outranks the user value this script writes: Outlook would mint the tier store there, not in '$Wanted', and every later step looks for it in the wrong place. Remove the policy or pass -WorkDir '$policy'." }
        }
    }
    if ([string]::IsNullOrEmpty($Current)) {
        return [pscustomobject]@{ Decision = 'Set'; Message = "ForcePSTPath is not set; it will be written as REG_EXPAND_SZ '$Wanted'." }
    }
    if (@('ExpandString', 'String') -notcontains $CurrentKind) {
        return [pscustomobject]@{ Decision = 'RefuseKind'; Message = "ForcePSTPath exists as $CurrentKind, not a string. Nothing here knows what wrote it; remove it by hand and re-run." }
    }
    if ($Current.TrimEnd('\') -eq $Wanted.TrimEnd('\') -and $CurrentKind -eq 'ExpandString') {
        return [pscustomobject]@{ Decision = 'AlreadySet'; Message = "ForcePSTPath is already REG_EXPAND_SZ '$Current'." }
    }
    return [pscustomobject]@{ Decision = 'Replace'; Message = "ForcePSTPath is $CurrentKind '$Current'; it will be rewritten as REG_EXPAND_SZ '$Wanted'. It is per-user, so every PST Outlook mints by default from now on lands there too." }
}

<#
    The .pst path inside a store's EntryID, from the account's 'Delivery Store EntryID' value. A data file's EntryID holds its
    path as text, ANSI or UTF-16 by provider, so both are searched. $null when neither holds a path.
#>
function Get-PstPathFromEntryId {
    param([byte[]] $Bytes)

    if ($null -eq $Bytes -or $Bytes.Length -eq 0) { return $null }
    foreach ($text in @([System.Text.Encoding]::Unicode.GetString($Bytes), [System.Text.Encoding]::ASCII.GetString($Bytes))) {
        $m = [regex]::Match($text, '[A-Za-z]:\\[^\x00-\x1f"<>*?|]*?\.pst', 'IgnoreCase')
        if ($m.Success) { return $m.Value }
    }
    return $null
}

<#
    Whether the profile holds exactly one .pst, which is the account's delivery store and lies under ForcePSTPath. Pure.

    Decision: Pass | Fail | Unknown.

    It looks at what the profile names and not at what lies in the folder: a folder can hold the data files of other
    profiles, such as the corpus profile's.
#>
function Resolve-TierPstLayout {
    param([string[]] $ProfilePstPaths, [string] $DeliveryStorePath, [Parameter(Mandatory = $true)] [string] $WorkDir)

    $paths = @($ProfilePstPaths | Where-Object { -not [string]::IsNullOrEmpty($_) } | Sort-Object -Unique)
    if ([string]::IsNullOrEmpty($DeliveryStorePath)) {
        return [pscustomobject]@{ Decision = 'Unknown'; Message = "the delivery store's EntryID carries no readable .pst path, so which file it is cannot be shown here. The profile references: $(if ($paths.Count) { $paths -join ', ' } else { '<none read>' })." }
    }
    if ((Split-Path -Parent $DeliveryStorePath).TrimEnd('\') -ine $WorkDir.TrimEnd('\')) {
        return [pscustomobject]@{ Decision = 'Fail'; Message = "the account delivers to $DeliveryStorePath, which is not under ForcePSTPath ($WorkDir): ForcePSTPath did not decide where the store was minted." }
    }
    if ($paths.Count -eq 0) {
        return [pscustomobject]@{ Decision = 'Unknown'; Message = "the delivery store is $DeliveryStorePath, under ForcePSTPath; no PST path value was read out of the profile itself, so whether it holds a second PST is not shown here." }
    }
    $others = @($paths | Where-Object { $_ -ine $DeliveryStorePath })
    if ($others.Count -gt 0) {
        return [pscustomobject]@{ Decision = 'Fail'; Message = "the profile references another PST besides the delivery store ${DeliveryStorePath}: $($others -join ', '). The route produces exactly one - a second means the import made a store the account is not bound to." }
    }
    if (@($paths | Where-Object { $_ -ieq $DeliveryStorePath }).Count -eq 0) {
        return [pscustomobject]@{ Decision = 'Fail'; Message = "the account delivers to $DeliveryStorePath and the profile references no such PST." }
    }
    return [pscustomobject]@{ Decision = 'Pass'; Message = "one PST in the profile, $DeliveryStorePath, and it is the account's delivery store" }
}

<#
    The stored POP3 password. Microsoft does not document how Outlook keeps it. It is a REG_BINARY 'POP3 Password' in the
    account's subkey under the profile's 9375CFF0413111d3B88A00104B2A6676 key: one byte 0x02, then a DPAPI blob
    (CryptProtectData, current user, no entropy) of the password as UTF-16LE with a NUL at the end. Outlook 16.0.17932 sent
    a password written like this to the sink.

    Only this user on this machine can open the blob, so it is written on the guest. A reset of the user's password by an
    administrator makes it unreadable.
#>
$Pop3PasswordValueName = 'POP3 Password'
$Pop3PasswordMarker = [byte]0x02

# The bytes the blob seals: UTF-16LE, with or without a NUL at the end.
function Get-SinkPasswordPlainBytes {
    param([Parameter(Mandatory = $true)] [string] $Password, [bool] $Terminated = $true)
    $text = $Password
    if ($Terminated) { $text = $Password + [char]0 }
    return , [System.Text.Encoding]::Unicode.GetBytes($text)
}

# The registry data: the marker byte, then the DPAPI blob.
function ConvertTo-Pop3PasswordValue {
    param([Parameter(Mandatory = $true)] [byte[]] $ProtectedBlob)
    $out = New-Object byte[] ($ProtectedBlob.Length + 1)
    $out[0] = $Pop3PasswordMarker
    [System.Array]::Copy($ProtectedBlob, 0, $out, 1, $ProtectedBlob.Length)
    return , $out
}

# The DPAPI blob back out of the registry data; $null when the marker is not there.
function ConvertFrom-Pop3PasswordValue {
    param([byte[]] $Value)
    if ($null -eq $Value -or $Value.Length -lt 2 -or $Value[0] -ne $Pop3PasswordMarker) { return $null }
    $blob = New-Object byte[] ($Value.Length - 1)
    [System.Array]::Copy($Value, 1, $blob, 0, $blob.Length)
    return , $blob
}

# The mailbox that an address has on the sink (Inbucket's rule, as in Install-MailSink.ps1): the part before the @, in lower
# case, cut at the first '+'.
function Get-SinkMailboxName {
    param([string] $Address)
    if ([string]::IsNullOrEmpty($Address)) { return $null }
    $at = $Address.LastIndexOf([char]'@')
    if ($at -lt 1) { return $null }
    $name = $Address.Substring(0, $at).ToLowerInvariant()
    $plus = $name.IndexOf('+')
    if ($plus -ge 0) { $name = $name.Substring(0, $plus) }
    return $name
}

<#
    The accounts that read from the sink, and what is wrong with each. Pure: the caller gives one hashtable per entry (Key,
    Clsid, ServiceName, Pop3Server, Pop3User, Email). The POP3 user has to be the mailbox name. With another one the account
    reads an empty mailbox for ever, and every test that waits for mail times out without a hint why.
#>
function Select-SinkAccounts {
    param([object[]] $Entries, [Parameter(Mandatory = $true)] [string] $SinkHost)
    $found = @()
    foreach ($e in @($Entries)) {
        if ($null -eq $e) { continue }
        if (-not (Test-IsMailAccountEntry -Clsid ([string]$e.Clsid) -ServiceName ([string]$e.ServiceName))) { continue }
        if ([string]$e.Pop3Server -ne $SinkHost) { continue }
        $problem = $null
        $mailbox = Get-SinkMailboxName -Address ([string]$e.Email)
        if ([string]::IsNullOrEmpty([string]$e.Pop3User)) { $problem = 'it has no POP3 user name' }
        elseif ($null -eq $mailbox) { $problem = "its address '$($e.Email)' is not an address" }
        elseif ([string]$e.Pop3User -cne $mailbox) { $problem = "its POP3 user '$($e.Pop3User)' is not its mailbox name '$mailbox' - it would read an empty mailbox for ever" }
        $found += [pscustomobject]@{ Key = $e.Key; Email = [string]$e.Email; Pop3User = [string]$e.Pop3User; Problem = $problem }
    }
    return , $found
}

function Invoke-SelfTest {
    Start-SelfTest

    Write-Host 'New-TierProfile self-test. Nothing is written and nothing is started; the only thing read is the committed template beside this script.'
    Write-Host ''
    Write-Host '== which profile a .prf names =='
    Assert-SelfTestEqual 'the [General] ProfileName is read' 'OutlookAI-Tier' (Get-PrfProfileName -Text "; c`r`n[General]`r`nCustom=1`r`nProfileName=OutlookAI-Tier`r`nDefaultProfile=Yes`r`n")
    Assert-SelfTestEqual 'a template token is returned as written, never guessed at' '{{PROFILE_NAME}}' (Get-PrfProfileName -Text "[General]`r`nProfileName={{PROFILE_NAME}}`r`n")
    Assert-SelfTestEqual 'outside [General] it does not count' $null (Get-PrfProfileName -Text "[Account1]`r`nProfileName=x`r`n")
    Assert-SelfTestEqual 'nothing in, nothing out, no throw' $null (Get-PrfProfileName -Text $null)
    Assert-SelfTestEqual 'a commented-out one does not count' 'Real' (Get-PrfProfileName -Text "[General]`r`n;ProfileName=Old`r`nProfileName=Real`r`n")
    Assert-SelfTestEqual 'an empty ProfileName= names nothing' $null (Get-PrfProfileName -Text "[General]`r`nProfileName=`r`n")
    Assert-SelfTestEqual 'LF-only line endings are read too' 'LfProfile' (Get-PrfProfileName -Text "[General]`nCustom=1`nProfileName=LfProfile`n")

    Write-Host ''
    Write-Host '== what -Verify does about ImportPRF =='
    $prf = 'C:\OutlookAI-Tier\tier-profile.prf'
    Assert-SelfTestEqual 'absent: NotSet' 'NotSet' (Resolve-ImportPrfClearance -ImportPrfValue '' -PrfProfileName $null -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $true).Decision
    Assert-SelfTestEqual 'ours, imported, Outlook ran since: Clear' 'Clear' (Resolve-ImportPrfClearance -ImportPrfValue $prf -PrfProfileName 'OutlookAI-Tier' -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $true).Decision
    Assert-SelfTestEqual 'ours, Outlook NOT started since -Execute: KeepPending, even with the profile there (-Force rebuild)' 'KeepPending' (Resolve-ImportPrfClearance -ImportPrfValue $prf -PrfProfileName 'OutlookAI-Tier' -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $false).Decision
    Assert-SelfTestEqual 'ours, Outlook ran, no profile: KeepFailed' 'KeepFailed' (Resolve-ImportPrfClearance -ImportPrfValue $prf -PrfProfileName 'OutlookAI-Tier' -ProfileName 'OutlookAI-Tier' -ProfileExists $false -FirstRunPresent $true).Decision
    Assert-SelfTestEqual "the corpus profile's .prf is never the tier script's to cancel" 'KeepOther' (Resolve-ImportPrfClearance -ImportPrfValue 'C:\OutlookAI-Profiles\CorpusProfile.prf' -PrfProfileName 'CorpusProfile' -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $true).Decision
    Assert-SelfTestEqual 'the name matches whatever its case, as registry key names do' 'Clear' (Resolve-ImportPrfClearance -ImportPrfValue $prf -PrfProfileName 'outlookai-tier' -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $true).Decision
    Assert-SelfTestEqual 'and another profile''s is left with the command that takes it out' $true (Resolve-ImportPrfClearance -ImportPrfValue 'C:\x.prf' -PrfProfileName 'Other' -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $true).Message.Contains('-ClearImportPrf -Execute')
    Assert-SelfTestEqual 'nor is a file whose profile cannot be read' 'KeepOther' (Resolve-ImportPrfClearance -ImportPrfValue 'C:\gone.prf' -PrfProfileName $null -ProfileName 'OutlookAI-Tier' -ProfileExists $true -FirstRunPresent $true).Decision

    Write-Host ''
    Write-Host '== which account-manager entries are MAIL accounts (the entries of the tier profile) =='
    Assert-SelfTestEqual "its POP3 account 'OutlookAI tier sink' ({ED475411-...}) is one" $true (Test-IsMailAccountEntry -Clsid '{ED475411-B0D6-11D2-8C3B-00104B2A6676}' -ServiceName '')
    Assert-SelfTestEqual "its 'Outlook Address Book' wrapper (CONTAB) is not" $false (Test-IsMailAccountEntry -Clsid '{ED475414-B0D6-11D2-8C3B-00104B2A6676}' -ServiceName 'CONTAB')
    Assert-SelfTestEqual "its 'Outlook Data File' wrapper (MSUPST MS) is not" $false (Test-IsMailAccountEntry -Clsid '{ED475414-B0D6-11D2-8C3B-00104B2A6676}' -ServiceName 'MSUPST MS')

    Write-Host ''
    Write-Host '== which templates the build accepts (no PST service, no DefaultStore) =='
    $good = "[General]`r`nProfileName=x`r`n[Service List]`r`nService1=Outlook Address Book`r`n[Internet Account List]`r`nAccount1=I_Mail`r`n"
    Assert-SelfTestEqual 'the forcepst shape is accepted' 0 (Test-TierTemplateShape -Text $good).Count
    $withDefaultStore = $good.Replace("ProfileName=x`r`n", "ProfileName=x`r`nDefaultStore=Service1`r`n")
    Assert-SelfTestEqual 'DefaultStore is refused: the account would get no delivery store' 1 (Test-TierTemplateShape -Text $withDefaultStore).Count
    $withPst = $good.Replace('Service1=Outlook Address Book', "Service1=Unicode Personal Folders`r`nService2=Outlook Address Book")
    Assert-SelfTestEqual 'a named PST service is refused' 1 (Test-TierTemplateShape -Text $withPst).Count
    Assert-SelfTestEqual 'both together are two reasons' 2 (Test-TierTemplateShape -Text ($withPst.Replace("ProfileName=x`r`n", "ProfileName=x`r`nDefaultStore=Service1`r`n"))).Count
    Assert-SelfTestEqual 'the ANSI PST service is refused too' 1 (Test-TierTemplateShape -Text ($good.Replace('Service1=Outlook Address Book', 'Service1=Personal Folders'))).Count
    Assert-SelfTestEqual 'a commented-out DefaultStore does not count' 0 (Test-TierTemplateShape -Text ($good.Replace("ProfileName=x`r`n", "ProfileName=x`r`n;DefaultStore=Service1`r`n"))).Count
    Assert-SelfTestEqual 'no internet account is not a tier template' 1 (Test-TierTemplateShape -Text ($good.Replace('Account1=I_Mail', ''))).Count
    Assert-SelfTestEqual 'an empty template is refused, and does not throw' 1 (Test-TierTemplateShape -Text '').Count
    # The COMMITTED template, read from beside this script - the only file -SelfTest opens, and only
    # to read. This is what pins the default to the working route.
    $path = Join-Path $PSScriptRoot 'tier-profile-forcepst.prf'
    if (Test-Path -LiteralPath $path) {
        Assert-SelfTestEqual 'committed tier-profile-forcepst.prf: no problem' 0 (Test-TierTemplateShape -Text ([System.IO.File]::ReadAllText($path))).Count
    }
    else { Write-Host '  --   committed tier-profile-forcepst.prf is not beside this script; not checked' }

    Write-Host ''
    Write-Host '== what -Execute does about ForcePSTPath =='
    Assert-SelfTestEqual 'absent: Set' 'Set' (Resolve-ForcePstPathPlan -Current $null -CurrentKind $null -Wanted 'C:\OutlookAI-Tier').Decision
    Assert-SelfTestEqual 'already the expandable string: AlreadySet' 'AlreadySet' (Resolve-ForcePstPathPlan -Current 'C:\OutlookAI-Tier' -CurrentKind 'ExpandString' -Wanted 'C:\OutlookAI-Tier').Decision
    Assert-SelfTestEqual 'a trailing backslash is the same directory' 'AlreadySet' (Resolve-ForcePstPathPlan -Current 'C:\OutlookAI-Tier\' -CurrentKind 'ExpandString' -Wanted 'C:\OutlookAI-Tier').Decision
    Assert-SelfTestEqual 'right directory, plain REG_SZ: Replace (the kind is part of the value)' 'Replace' (Resolve-ForcePstPathPlan -Current 'C:\OutlookAI-Tier' -CurrentKind 'String' -Wanted 'C:\OutlookAI-Tier').Decision
    Assert-SelfTestEqual 'another directory: Replace' 'Replace' (Resolve-ForcePstPathPlan -Current 'D:\Elsewhere' -CurrentKind 'ExpandString' -Wanted 'C:\OutlookAI-Tier').Decision
    Assert-SelfTestEqual 'a DWORD there: RefuseKind' 'RefuseKind' (Resolve-ForcePstPathPlan -Current '1' -CurrentKind 'DWord' -Wanted 'C:\OutlookAI-Tier').Decision
    Assert-SelfTestEqual 'a policy naming another directory: RefusePolicy' 'RefusePolicy' (Resolve-ForcePstPathPlan -Current $null -CurrentKind $null -Wanted 'C:\OutlookAI-Tier' -PolicyValues @('D:\Policy')).Decision
    Assert-SelfTestEqual 'a policy naming the same directory is no obstacle' 'Set' (Resolve-ForcePstPathPlan -Current $null -CurrentKind $null -Wanted 'C:\OutlookAI-Tier' -PolicyValues @('C:\OutlookAI-Tier\')).Decision
    Assert-SelfTestEqual 'empty policy slots are ignored' 'Set' (Resolve-ForcePstPathPlan -Current '' -CurrentKind $null -Wanted 'C:\OutlookAI-Tier' -PolicyValues @($null, '')).Decision

    Write-Host ''
    Write-Host '== the delivery store path, out of its EntryID bytes =='
    $prefix = [byte[]](0, 0, 0, 0, 0x38, 0xA1, 0xBB, 0x10, 5, 0xE5, 0x10, 0x1A, 0xA1, 0xBB, 8, 0, 0x2B, 0x2A, 0x56, 0xC2, 0, 0, 0x6D, 0x73, 0x70, 0x73, 0x74, 0x2E, 0x64, 0x6C, 0x6C, 0)
    $unicodeId = $prefix + [System.Text.Encoding]::Unicode.GetBytes('C:\OutlookAI-Tier\Outlook.pst') + [byte[]](0, 0)
    Assert-SelfTestEqual 'a UTF-16 path is found' 'C:\OutlookAI-Tier\Outlook.pst' (Get-PstPathFromEntryId -Bytes $unicodeId)
    $ansiId = $prefix + [System.Text.Encoding]::ASCII.GetBytes('C:\OutlookAI-Tier\Outlook Data File - CorpusProfile.pst') + [byte[]](0)
    Assert-SelfTestEqual 'an ANSI path with spaces is found' 'C:\OutlookAI-Tier\Outlook Data File - CorpusProfile.pst' (Get-PstPathFromEntryId -Bytes $ansiId)
    Assert-SelfTestEqual 'no path, no answer' $null (Get-PstPathFromEntryId -Bytes $prefix)
    Assert-SelfTestEqual 'nothing in, nothing out, no throw' $null (Get-PstPathFromEntryId -Bytes $null)

    Write-Host ''
    Write-Host "== the tier profile's PST layout: one PST, the delivery store, under ForcePSTPath =="
    $wd = 'C:\OutlookAI-Tier'
    $minted = 'C:\OutlookAI-Tier\Outlook.pst'
    Assert-SelfTestEqual 'one PST, and it is the delivery store: Pass' 'Pass' (Resolve-TierPstLayout -ProfilePstPaths @($minted) -DeliveryStorePath $minted -WorkDir $wd).Decision
    Assert-SelfTestEqual 'the comparison is case-insensitive' 'Pass' (Resolve-TierPstLayout -ProfilePstPaths @('c:\outlookai-tier\OUTLOOK.PST') -DeliveryStorePath $minted -WorkDir 'C:\OutlookAI-Tier\').Decision
    Assert-SelfTestEqual 'one PST named in two profile sections is still one PST' 'Pass' (Resolve-TierPstLayout -ProfilePstPaths @($minted, $minted) -DeliveryStorePath $minted -WorkDir $wd).Decision
    Assert-SelfTestEqual 'a second PST in the TIER profile: Fail' 'Fail' (Resolve-TierPstLayout -ProfilePstPaths @($minted, 'C:\OutlookAI-Tier\tier.pst') -DeliveryStorePath $minted -WorkDir $wd).Decision
    Assert-SelfTestEqual 'a delivery store outside ForcePSTPath: Fail' 'Fail' (Resolve-TierPstLayout -ProfilePstPaths @('C:\Users\vmadmin\Documents\Outlook Files\Outlook.pst') -DeliveryStorePath 'C:\Users\vmadmin\Documents\Outlook Files\Outlook.pst' -WorkDir $wd).Decision
    Assert-SelfTestEqual 'a delivery store the profile does not reference: Fail' 'Fail' (Resolve-TierPstLayout -ProfilePstPaths @('C:\OutlookAI-Tier\x.pst') -DeliveryStorePath $minted -WorkDir $wd).Decision
    Assert-SelfTestEqual 'no readable delivery path: Unknown, never Pass' 'Unknown' (Resolve-TierPstLayout -ProfilePstPaths @($minted) -DeliveryStorePath $null -WorkDir $wd).Decision
    Assert-SelfTestEqual 'no PST path read out of the profile: Unknown, never Pass' 'Unknown' (Resolve-TierPstLayout -ProfilePstPaths @() -DeliveryStorePath $minted -WorkDir $wd).Decision

    Write-Host ''
    Write-Host '== the stored POP3 password: its bytes, and which accounts get one =='
    Assert-SelfTestEqual 'NUL-terminated plaintext is UTF-16LE plus two zero bytes' '97 0 110 0 121 0 0 0' ((Get-SinkPasswordPlainBytes -Password 'any' -Terminated $true) -join ' ')
    Assert-SelfTestEqual 'bare plaintext has no terminator' '97 0 110 0 121 0' ((Get-SinkPasswordPlainBytes -Password 'any' -Terminated $false) -join ' ')
    $wrapped = ConvertTo-Pop3PasswordValue -ProtectedBlob ([byte[]](1, 2, 3))
    Assert-SelfTestEqual 'the registry value is the 0x02 marker and then the blob' '2 1 2 3' ($wrapped -join ' ')
    Assert-SelfTestEqual 'and the blob comes back out of it' '1 2 3' ((ConvertFrom-Pop3PasswordValue -Value $wrapped) -join ' ')
    Assert-SelfTestEqual 'a value without the marker is not a password blob' $null (ConvertFrom-Pop3PasswordValue -Value ([byte[]](1, 1, 2, 3)))
    Assert-SelfTestEqual 'nothing in, nothing out, no throw' $null (ConvertFrom-Pop3PasswordValue -Value $null)
    Assert-SelfTestEqual "tier@vm.invalid reads mailbox 'tier'" 'tier' (Get-SinkMailboxName -Address 'tier@vm.invalid')
    Assert-SelfTestEqual 'a +tag is cut and case is folded' 'identity' (Get-SinkMailboxName -Address 'Identity+x@vm.invalid')
    $tierEntry = @{ Key = 'k1'; Clsid = '{ED475411-B0D6-11D2-8C3B-00104B2A6676}'; ServiceName = ''; Pop3Server = '127.0.0.1'; Pop3User = 'tier'; Email = 'tier@vm.invalid' }
    $abEntry = @{ Key = 'k2'; Clsid = '{ED475414-B0D6-11D2-8C3B-00104B2A6676}'; ServiceName = 'CONTAB'; Pop3Server = ''; Pop3User = ''; Email = '' }
    $identityEntry = @{ Key = 'k3'; Clsid = '{ED475411-B0D6-11D2-8C3B-00104B2A6676}'; ServiceName = ''; Pop3Server = '127.0.0.1'; Pop3User = 'identity'; Email = 'identity@vm.invalid' }
    $elsewhere = @{ Key = 'k4'; Clsid = '{ED475411-B0D6-11D2-8C3B-00104B2A6676}'; ServiceName = ''; Pop3Server = 'mail.example.invalid'; Pop3User = 'x'; Email = 'x@example.invalid' }
    $picked = Select-SinkAccounts -Entries @($tierEntry, $abEntry, $identityEntry, $elsewhere) -SinkHost '127.0.0.1'
    Assert-SelfTestEqual 'the tier and identity accounts poll the sink; the address book and a foreign server do not' 'k1,k3' ((@($picked) | ForEach-Object { $_.Key }) -join ',')
    Assert-SelfTestEqual 'both are in order' '' ((@($picked) | Where-Object { $_.Problem } | ForEach-Object { $_.Key }) -join ',')
    $wrongUser = @{ Key = 'k5'; Clsid = '{ED475411-B0D6-11D2-8C3B-00104B2A6676}'; ServiceName = ''; Pop3Server = '127.0.0.1'; Pop3User = 'tier@vm.invalid'; Email = 'tier@vm.invalid' }
    Assert-SelfTestEqual 'a POP3 user that is the whole address is named as a problem' $true ([bool](Select-SinkAccounts -Entries @($wrongUser) -SinkHost '127.0.0.1')[0].Problem)
    Assert-SelfTestEqual 'no entries, no accounts, no throw' 0 (Select-SinkAccounts -Entries @() -SinkHost '127.0.0.1').Count

    Write-Host ''
    Write-Host 'NOT COVERED HERE. Guest-only: the guard, every registry read and write (ImportPRF, First-Run,'
    Write-Host 'ForcePSTPath and its read-back), the .prf render and read-back, whether Outlook honours the file'
    Write-Host 'and mints the store under ForcePSTPath, and the ImportPRF removal -Verify makes.'
    return (Complete-SelfTest)
}

# Before the self-test, which uses it too.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- Everything below touches the machine.

# Before anything else, the dry run and -Verify included: on another machine even -Verify would read a real profile and write
# its account values into a log.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser

# ---- Paths and constants. Every registry path this script touches is named here, so that one place shows all of it.

$setupKey    = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook\Setup"
$outlookKey  = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook"
# Outlook 2013 and later keep profiles under the Office key, older ones under the Windows Messaging Subsystem key. Read in
# the wrong one, a profile that works looks as if it were not there.
$profilesKeyModern = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook\Profiles"
$profilesKeyLegacy = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles'
$profilesKey = $profilesKeyLegacy
if (Test-Path $profilesKeyModern) { $profilesKey = $profilesKeyModern }

# The account-manager subkey of a profile.
$acctMgrSubkey = '9375CFF0413111d3B88A00104B2A6676'

# PROP_ACCT_DELIVERY_STORE (PT_BINARY, 0x00180102), which binds an account to its data file. A .prf cannot carry it.
$deliveryStoreValueName = '00180102'

# Where Outlook makes a data file that nobody named: REG_EXPAND_SZ under the Outlook key, not under Setup. The policy places
# are only read, to refuse a build that a policy would send elsewhere.
$forcePstName = 'ForcePSTPath'
$forcePstPolicyKeys = @(
    "HKCU:\Software\Policies\Microsoft\Office\$OfficeVersion\Outlook",
    "HKLM:\SOFTWARE\Policies\Microsoft\Office\$OfficeVersion\Outlook"
)

$prfPath = Join-Path $WorkDir 'tier-profile.prf'

if (-not $TemplatePath) {
    $TemplatePath = Join-Path $PSScriptRoot 'tier-profile-forcepst.prf'
}

<#
    ForcePSTPath as it stands: the user's value, not expanded, its kind, and every policy's value. Only reads.
#>
function Get-ForcePstPathState {
    $current = $null
    $kind = $null
    $key = Get-Item -LiteralPath $outlookKey -ErrorAction SilentlyContinue
    if ($null -ne $key -and @($key.GetValueNames()) -contains $forcePstName) {
        $current = [string] $key.GetValue($forcePstName, $null, 'DoNotExpandEnvironmentNames')
        $kind = [string] $key.GetValueKind($forcePstName)
    }
    $policies = @()
    foreach ($p in $forcePstPolicyKeys) {
        $pk = Get-Item -LiteralPath $p -ErrorAction SilentlyContinue
        if ($null -ne $pk -and @($pk.GetValueNames()) -contains $forcePstName) {
            $policies += [string] $pk.GetValue($forcePstName, $null, 'DoNotExpandEnvironmentNames')
        }
    }
    return [pscustomobject]@{ Current = $current; Kind = $kind; Policies = $policies }
}

$script:Failures = @()
$ReportLines = New-Object System.Collections.Generic.List[string]

function Pass {
    param([string] $What, [string] $Detail)
    Write-ReportLine ("  OK   {0}{1}" -f $What, $(if ($Detail) { " - $Detail" } else { '' }))
}

function Fail {
    param([string] $What, [string] $Why)
    $script:Failures += "$What : $Why"
    Write-ReportLine ("  FAIL {0} - {1}" -f $What, $Why)
}

function Save-Log {
    # A dry run creates nothing, not even a folder for its log.
    if (-not ($Execute -or $Verify)) { return }

    $dir = Split-Path -Parent $LogPath
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    Set-Content -LiteralPath $LogPath -Value $ReportLines -Encoding UTF8
    Write-Host ''
    Write-Host "Log: $LogPath"
}

# ---- Reading the profile's registry values. Reads only and opens no store.

function Get-ProfileNames {
    if (-not (Test-Path -LiteralPath $profilesKey)) {
        return @()
    }
    return @(Get-ChildItem -LiteralPath $profilesKey -ErrorAction SilentlyContinue |
        ForEach-Object { $_.PSChildName })
}

function ConvertTo-ReadableText {
    param($Data)
    if ($null -eq $Data) { return '' }
    if ($Data -is [string]) { return $Data }

    # Only REG_BINARY is decoded, as 8-bit and as UTF-16 text. A DWORD read as text would put words in the report that are not
    # in the registry.
    if (-not ($Data -is [byte[]] -or $Data -is [System.Array])) {
        return [string] $Data
    }

    $bytes = New-Object 'System.Collections.Generic.List[byte]'
    foreach ($b in $Data) {
        $n = 0
        if (-not [int]::TryParse([string] $b, [ref] $n)) { return [string] $Data }
        if ($n -lt 0 -or $n -gt 255) { return [string] $Data }
        $bytes.Add([byte] $n)
    }
    if ($bytes.Count -eq 0) { return '' }

    $arr     = $bytes.ToArray()
    $ascii   = [System.Text.Encoding]::ASCII.GetString($arr)
    $unicode = [System.Text.Encoding]::Unicode.GetString($arr)
    return ($ascii + '|' + $unicode)
}

function Get-AccountValueDump {
    param([string] $Profile)

    $result = New-Object psobject -Property @{
        AccountKeys        = @()
        MailAccountNames   = @()
        Text               = ''
        HasDeliveryStore   = $false
        DeliveryStoreBytes = 0
        DeliveryStorePath  = $null
    }

    $mgrPath = Join-Path (Join-Path $profilesKey $Profile) $acctMgrSubkey
    if (-not (Test-Path -LiteralPath $mgrPath)) {
        return $result
    }

    # Only mail accounts count: Outlook lists the profile's data files and address books under this key too.
    foreach ($entry in @(Get-ChildItem -LiteralPath $mgrPath -ErrorAction SilentlyContinue)) {
        if (Test-IsMailAccountEntry -Clsid ([string] $entry.GetValue('clsid', '')) -ServiceName ([string] $entry.GetValue('Service Name', ''))) {
            $result.MailAccountNames += [string] $entry.GetValue('Account Name', $entry.PSChildName)
        }
    }

    $texts = @()
    $keys  = @()
    foreach ($child in (Get-ChildItem -LiteralPath $mgrPath -Recurse -ErrorAction SilentlyContinue)) {
        $keys += $child.Name
        $props = $null
        try { $props = Get-ItemProperty -LiteralPath $child.PSPath -ErrorAction Stop } catch { $props = $null }
        if ($null -eq $props) { continue }
        foreach ($p in $props.PSObject.Properties) {
            if ($p.Name -like 'PS*') { continue }
            if ($p.Name -eq $Pop3PasswordValueName -and $p.Value -is [byte[]]) {
                # A DPAPI blob decodes to noise; its size and marker are the evidence.
                $texts += ("{0}=<0x{1:X2} + a sealed DPAPI blob, {2} byte(s) in all>" -f $p.Name, $p.Value[0], $p.Value.Length)
                continue
            }
            $texts += ("{0}={1}" -f $p.Name, (ConvertTo-ReadableText $p.Value))
            # The same property has two names: its hex tag, and the friendly name that Outlook 16.0.17932 writes.
            if ($p.Name -eq $deliveryStoreValueName -or $p.Name -eq 'Delivery Store EntryID') {
                $result.HasDeliveryStore = $true
                if ($p.Value -is [array]) {
                    $result.DeliveryStoreBytes = $p.Value.Count
                    $result.DeliveryStorePath = Get-PstPathFromEntryId -Bytes ([byte[]] $p.Value)
                }
            }
        }
    }

    $result.AccountKeys = $keys
    $result.Text        = ($texts -join "`n")
    return $result
}

<#
    Every .pst path that the profile names: PR_PST_PATH, a binary value called '001f6700' (UTF-16) or '001e6700' (ANSI). Only
    reads. An empty list means that none could be read, which Resolve-TierPstLayout reports as unknown.
#>
function Get-ProfilePstPath {
    param([string] $Profile)

    $root = Join-Path $profilesKey $Profile
    if (-not (Test-Path -LiteralPath $root)) { return , @() }
    $paths = @()
    foreach ($key in @(@(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Recurse -ErrorAction SilentlyContinue))) {
        foreach ($pair in @(@('001f6700', [System.Text.Encoding]::Unicode), @('001e6700', [System.Text.Encoding]::ASCII))) {
            $value = $key.GetValue($pair[0], $null)
            if ($value -is [byte[]] -and $value.Length -gt 0) {
                $text = $pair[1].GetString($value).TrimEnd([char]0)
                if ($text) { $paths += $text }
            }
            elseif ($value -is [string] -and $value) { $paths += $value.TrimEnd([char]0) }
        }
    }
    return , @($paths | Sort-Object -Unique)
}

# With the NUL at the end: the form that Outlook sent to the sink.
$Pop3PasswordTerminated = $true

# One value of an account entry as text. Outlook 16.0.17932 writes REG_SZ; a REG_BINARY of UTF-16 is decoded too.
function Read-AccountText {
    param($Key, [string] $Name)
    $v = $Key.GetValue($Name, $null)
    if ($v -is [byte[]]) { return ([System.Text.Encoding]::Unicode.GetString($v)).TrimEnd([char]0) }
    if ($null -eq $v) { return '' }
    return [string]$v
}

# Every entry of a profile's account-manager key, in the shape Select-SinkAccounts reads. Reads only.
function Get-AccountEntries {
    param([string] $Profile)
    $mgrPath = Join-Path (Join-Path $profilesKey $Profile) $acctMgrSubkey
    if (-not (Test-Path -LiteralPath $mgrPath)) { return , @() }
    $entries = @()
    foreach ($k in @(Get-ChildItem -LiteralPath $mgrPath -ErrorAction SilentlyContinue)) {
        $entries += @{
            Key         = $k.PSPath
            Clsid       = Read-AccountText -Key $k -Name 'clsid'
            ServiceName = Read-AccountText -Key $k -Name 'Service Name'
            Pop3Server  = Read-AccountText -Key $k -Name 'POP3 Server'
            Pop3User    = Read-AccountText -Key $k -Name 'POP3 User'
            Email       = Read-AccountText -Key $k -Name 'Email'
            Password    = $k.GetValue($Pop3PasswordValueName, $null)
        }
    }
    return , $entries
}

# Whether the stored password opens, as this user, to the value -StoreSinkPassword writes: 'absent', 'unreadable' (no marker,
# or DPAPI refused it), 'other' or 'ours'.
function Get-StoredPasswordState {
    param($Value)
    if ($null -eq $Value) { return 'absent' }
    $blob = ConvertFrom-Pop3PasswordValue -Value ([byte[]]$Value)
    if ($null -eq $blob) { return 'unreadable' }
    Add-Type -AssemblyName System.Security
    try { $opened = [System.Security.Cryptography.ProtectedData]::Unprotect($blob, $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser) }
    catch { return 'unreadable' }
    $wanted = Get-SinkPasswordPlainBytes -Password $StoredPop3Value -Terminated $Pop3PasswordTerminated
    if (($opened -join ',') -eq ($wanted -join ',')) { return 'ours' }
    return 'other'
}

<#
    Stores a POP3 password for every account of the profile that reads from the sink. Without -Execute it only reports. With
    it Outlook has to be closed, because Outlook holds the account settings while it runs.
#>
function Invoke-StoreSinkPassword {
    Write-ReportLine '== Store a POP3 password on every account that polls the sink =='
    Write-ReportLine ''
    if ($Execute) {
        $running = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)
        if ($running.Count -gt 0) {
            throw ("OUTLOOK.EXE is running (pid " + (($running | ForEach-Object { $_.Id }) -join ', ') +
                "). Outlook holds its account settings while it runs; write this with it closed. Quit it gracefully - never taskkill it (mailbox-safety rule 7).")
        }
    }
    if ((Get-ProfileNames) -notcontains $ProfileName) {
        Fail 'the tier profile exists' "No profile named '$ProfileName' - there is no account to store a password on yet."
        return
    }
    $entries = Get-AccountEntries -Profile $ProfileName
    $accounts = Select-SinkAccounts -Entries $entries -SinkHost $SinkHost
    if ($accounts.Count -eq 0) {
        Fail 'an account polls the sink' "No mail account in '$ProfileName' has POP3 server '$SinkHost'."
        return
    }
    Add-Type -AssemblyName System.Security
    foreach ($a in $accounts) {
        if ($a.Problem) { Fail "the account '$($a.Email)' can collect its mail" $a.Problem; continue }
        $entry = $entries | Where-Object { $_.Key -eq $a.Key } | Select-Object -First 1
        $before = Get-StoredPasswordState -Value $entry.Password
        if (-not $Execute) {
            Write-ReportLine ("  would store a POP3 password on '{0}' (POP3 user '{1}') - stored now: {2}" -f $a.Email, $a.Pop3User, $before)
            continue
        }
        $plain = Get-SinkPasswordPlainBytes -Password $StoredPop3Value -Terminated $Pop3PasswordTerminated
        $sealed = [System.Security.Cryptography.ProtectedData]::Protect($plain, $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
        $value = ConvertTo-Pop3PasswordValue -ProtectedBlob $sealed
        New-ItemProperty -LiteralPath $a.Key -Name $Pop3PasswordValueName -PropertyType Binary -Value $value -Force | Out-Null
        $after = Get-StoredPasswordState -Value ((Get-Item -LiteralPath $a.Key).GetValue($Pop3PasswordValueName, $null))
        if ($after -eq 'ours') {
            Pass "a POP3 password is stored for '$($a.Email)'" ("REG_BINARY '{0}', {1} byte(s): 0x02 + a DPAPI blob that opens, as {2}, to the value this script writes (it was: {3})" -f $Pop3PasswordValueName, $value.Length, $env:USERNAME, $before)
        }
        else {
            Fail "a POP3 password is stored for '$($a.Email)'" "It was written and reads back as '$after'."
        }
    }
    Write-ReportLine ''
    Write-ReportLine 'THE REGISTRY IS NOT THE PROOF. Start Outlook on the tier profile with the sink at -LogLevel debug:'
    Write-ReportLine "C:\OutlookAI-Sink\inbucket.log must show 'read USER <user>' and 'read PASS $StoredPop3Value' for each"
    Write-ReportLine 'account above, and no "Internet Email" logon dialog may appear in session 1.'
}

# ---- Verify. A check passes with what it saw or fails with a reason.

function Invoke-Verify {
    Write-ReportLine '== Verify: did Outlook honour the .prf? =='
    Write-ReportLine ''

    $profiles = Get-ProfileNames
    Write-ReportLine ("Profiles present: " + $(if ($profiles.Count -gt 0) { $profiles -join ', ' } else { '<none>' }))
    Write-ReportLine ''

    if ($profiles -contains $ProfileName) {
        Pass 'the tier profile exists' $ProfileName
    }
    else {
        Fail 'the tier profile exists' "No profile named '$ProfileName'. Outlook did not process the .prf, or it has not been started since -Execute ran. Check that ImportPRF is still set and that FirstRun/First-Run are absent under $setupKey."
    }

    $backups = @($profiles | Where-Object { $_ -like 'Backup Of*' })
    if ($backups.Count -eq 0) {
        Pass 'no backup profile was created' 'BackupProfile=No held'
    }
    else {
        Fail 'no backup profile was created' ("Found: " + ($backups -join ', ') + ". BackupProfile=No was not honoured - try BackupProfile=False in the template, and delete these before re-running. A repeat import that keeps making these makes the guest non-reproducible.")
    }

    $dump = Get-AccountValueDump -Profile $ProfileName
    if ($dump.MailAccountNames.Count -gt 0) {
        Pass 'the account manager holds at least one account' ("{0} mail account(s): {1} ({2} entries in all - the rest are data-file and address-book wrappers)" -f $dump.MailAccountNames.Count, (($dump.MailAccountNames | ForEach-Object { "'$_'" }) -join ', '), $dump.AccountKeys.Count)
    }
    else {
        Fail 'the account manager holds at least one account' "Nothing under $acctMgrSubkey. Outlook did not process the .prf's internet-account sections (3, 5, 7). The rest of the import may still have worked: check the profile above."
    }

    if ($dump.Text -match [regex]::Escape($SinkHost)) {
        Pass 'the POP3 host reached the profile' $SinkHost
    }
    else {
        Fail 'the POP3 host reached the profile' "'$SinkHost' appears in no account value. The account subkeys exist but the section-5 values did not land - which points at a section-7 mapping problem rather than at the import as a whole."
    }

    # 0x0104 is PROP_ACCT_POP3_PORT. Only its presence is checked; the number stands in the dump at the end. Outlook stores no
    # port when it is the default (110, 25), so a missing default port is a warning and a missing other port a failure.
    if ($dump.Text -match '(?m)^([0-9a-fA-F]{4}0104|POP3 Port)=') {
        Pass 'a POP3 port property exists' 'read its value in the dump below'
    }
    elseif ($Pop3Port -eq 110) {
        Write-ReportLine "  WARN a POP3 port property exists - none stored, and -Pop3Port is the default 110: Outlook stores no port (POP3 or SMTP) at its default. Only a NON-default port that is missing here would mean section 5's port did not land."
    }
    else {
        Fail 'a POP3 port property exists' "No port value under the account, and -Pop3Port is $Pop3Port, not the default 110. Section 5's port did not land - read the dump before concluding more than that."
    }

    # Reported here because it stays after the import and decides where every later data file goes.
    $forceState = Get-ForcePstPathState
    if ($forceState.Current -and $forceState.Current.TrimEnd('\') -eq $WorkDir.TrimEnd('\') -and $forceState.Kind -eq 'ExpandString') {
        Pass 'ForcePSTPath names the work directory' ("REG_EXPAND_SZ '{0}' under {1}" -f $forceState.Current, $outlookKey)
    }
    else {
        Fail 'ForcePSTPath names the work directory' ("It reads '{0}' ({1}); -Execute writes REG_EXPAND_SZ '{2}'. Outlook mints the tier's delivery store wherever this points, so the rename step and this check would look in the wrong place." -f $forceState.Current, $forceState.Kind, $WorkDir)
    }
    foreach ($policy in @($forceState.Policies)) { Write-ReportLine "  WARN a POLICY ForcePSTPath is set: '$policy' - policy outranks the value above." }

    if ($dump.HasDeliveryStore) {
        Pass 'the account has a delivery store' ("{0} byte(s)" -f $dump.DeliveryStoreBytes)
    }
    else {
        Fail 'the account has a delivery store' "No '$deliveryStoreValueName' / 'Delivery Store EntryID' value, so the account is UNBOUND and NewDraft will fail. That is what a template naming a PST service and DefaultStore produces; this script refuses such a template, so check which one was imported: $prfPath."
    }

    # Where the delivery store is, and whether it is the profile's only .pst.
    $profilePsts = Get-ProfilePstPath -Profile $ProfileName
    Write-ReportLine ("  delivery store file (from its EntryID): {0}" -f $(if ($dump.DeliveryStorePath) { $dump.DeliveryStorePath } else { '<no readable path>' }))
    Write-ReportLine ("  PST files the tier profile references : {0}" -f $(if ($profilePsts.Count) { $profilePsts -join ', ' } else { '<none read>' }))
    $layout = Resolve-TierPstLayout -ProfilePstPaths $profilePsts -DeliveryStorePath $dump.DeliveryStorePath -WorkDir $WorkDir
    switch ($layout.Decision) {
        'Pass' {
            if (Test-Path -LiteralPath $dump.DeliveryStorePath) { Pass 'the one PST is the store Outlook minted under ForcePSTPath' $layout.Message }
            else { Fail 'the one PST is the store Outlook minted under ForcePSTPath' "$($layout.Message) - and there is no such file on disk. Outlook creates a minted store at the first start that opens the profile; has it opened the tier profile yet?" }
        }
        'Fail' { Fail 'the one PST is the store Outlook minted under ForcePSTPath' $layout.Message }
        default { Write-ReportLine ("  WARN the one PST is the store Outlook minted under ForcePSTPath - not shown: {0}" -f $layout.Message) }
    }

    # Without a stored password Outlook asks before it connects.
    foreach ($a in @(Select-SinkAccounts -Entries (Get-AccountEntries -Profile $ProfileName) -SinkHost $SinkHost)) {
        if ($a.Problem) { Fail "the account '$($a.Email)' can collect its mail" $a.Problem; continue }
        $entry = Get-AccountEntries -Profile $ProfileName | Where-Object { $_.Key -eq $a.Key } | Select-Object -First 1
        $state = Get-StoredPasswordState -Value $entry.Password
        if ($state -eq 'ours') { Pass "'$($a.Email)' has a stored POP3 password" "it opens, as $env:USERNAME, to the value -StoreSinkPassword writes; POP3 user '$($a.Pop3User)' is its mailbox name" }
        else { Fail "'$($a.Email)' has a stored POP3 password" "it is $state. Without one Outlook raises its logon dialog at every start and never connects to the sink, so no mail is ever collected. Quit Outlook and run: .\New-TierProfile.ps1 -StoreSinkPassword -Execute" }
    }

    # The one write that -Verify makes, without -Execute, so that nobody has to remember it. It removes only a value that names
    # this profile's .prf, and only once First-Run is back: removed any earlier, it would cancel the import.
    $setupItem = Get-Item -LiteralPath $setupKey -ErrorAction SilentlyContinue
    $importNow = $null
    $firstRunPresent = $false
    if ($null -ne $setupItem) {
        $importNow = $setupItem.GetValue('ImportPRF', $null)
        $firstRunPresent = ($null -ne $setupItem.GetValue('First-Run', $null)) -or ($null -ne $setupItem.GetValue('FirstRun', $null))
    }
    $prfProfileName = $null
    if (-not [string]::IsNullOrEmpty($importNow)) {
        try { $prfProfileName = Get-PrfProfileName -Text ([System.IO.File]::ReadAllText($importNow)) } catch { $prfProfileName = $null }
    }
    $clearance = Resolve-ImportPrfClearance -ImportPrfValue $importNow -PrfProfileName $prfProfileName `
        -ProfileName $ProfileName -ProfileExists ($profiles -contains $ProfileName) -FirstRunPresent $firstRunPresent
    Write-ReportLine ("  ImportPRF now: {0}; First-Run back: {1}; decision: {2}" -f $(if ([string]::IsNullOrEmpty($importNow)) { '<not set>' } else { "'$importNow'" }), $firstRunPresent, $clearance.Decision)

    switch ($clearance.Decision) {
        'NotSet' { Pass 'ImportPRF is no longer set' 'no Outlook start can re-import the tier profile' }
        'Clear' {
            Remove-ItemProperty -LiteralPath $setupKey -Name 'ImportPRF' -Force
            $readBack = (Get-ItemProperty -LiteralPath $setupKey -Name 'ImportPRF' -ErrorAction SilentlyContinue).ImportPRF
            if ([string]::IsNullOrEmpty($readBack)) {
                Pass 'ImportPRF is no longer set' 'it was still set after the import had run, so -Verify removed it and read the removal back'
            }
            else {
                Fail 'ImportPRF is no longer set' "It was removed and still reads '$readBack'. Do not start Outlook until that is resolved: the template carries OverwriteProfile=Yes, so a start that honours it rebuilds the tier profile."
            }
        }
        'KeepPending' { Fail 'ImportPRF is no longer set' $clearance.Message }
        default { Write-ReportLine ("  WARN ImportPRF is no longer set - {0}" -f $clearance.Message) }
    }

    Write-ReportLine ''
    Write-ReportLine '-- account value dump (this is the evidence; read it before trusting any line above) --'
    if ($dump.Text) { Write-ReportLine $dump.Text } else { Write-ReportLine '<empty>' }
}

# ---- The plan and -Execute.

function Get-RenderedPrf {
    if (-not (Test-Path -LiteralPath $TemplatePath)) {
        throw "PRF template not found: $TemplatePath. It ships beside this script as tier-profile-forcepst.prf - stage it beside the script, or pass -TemplatePath."
    }
    $text = Get-Content -LiteralPath $TemplatePath -Raw

    # Before anything is written: nothing later says that the account has no delivery store until making a draft fails.
    $shapeProblems = Test-TierTemplateShape -Text $text
    if ($shapeProblems.Count -gt 0) {
        throw ("REFUSING the template $TemplatePath - it is not the shape that produces a bound POP3 account:`n  - " +
            ($shapeProblems -join "`n  - ") +
            "`nUse the default, tier-profile-forcepst.prf.")
    }

    $map = @{
        '{{PROFILE_NAME}}'      = $ProfileName
        '{{ACCOUNT_NAME}}'      = $AccountName
        '{{POP3_HOST}}'         = $SinkHost
        '{{SMTP_HOST}}'         = $SinkHost
        '{{POP3_USER}}'         = $Pop3User
        '{{EMAIL_ADDRESS}}'     = $EmailAddress
        '{{DISPLAY_NAME}}'      = $DisplayName
        '{{POP3_PORT}}'         = [string] $Pop3Port
        '{{SMTP_PORT}}'         = [string] $SmtpPort
    }
    foreach ($k in $map.Keys) {
        $text = $text.Replace($k, $map[$k])
    }

    $left = [regex]::Matches($text, '\{\{[A-Z0-9_]+\}\}')
    if ($left.Count -gt 0) {
        $names = @($left | ForEach-Object { $_.Value } | Sort-Object -Unique)
        throw ("The template still holds unsubstituted tokens after rendering: " + ($names -join ', ') +
            ". A token Outlook cannot parse is a value written silently wrong, so this refuses rather than shipping it.")
    }

    # ASCII with CRLF, without a byte order mark, as every published .prf is.
    $normalised = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
    return $normalised
}

function Show-NextSteps {
    $minted = Join-Path $WorkDir 'Outlook.pst'
    Write-ReportLine 'NEXT - none of this is done by this script:'
    Write-ReportLine '  1. Start Outlook once, IN SESSION 1 (Register-InteractiveTask.ps1), and let it finish starting.'
    Write-ReportLine '     It imports the .prf, creates the profile, and mints the delivery store under ForcePSTPath.'
    Write-ReportLine '     Expect the POP3 password dialog on screen; it does not block COM.'
    Write-ReportLine "  2. .\Rename-OutlookStore.ps1 -StoreFilePath '$minted' -DisplayName '$StoreDisplayName' -Execute"
    Write-ReportLine "     (Outlook names the store it mints 'Outlook Data File'; the hub has to be named as the address.)"
    Write-ReportLine '  3. Quit Outlook gracefully (Testbed/README.md step 4d), then .\New-TierProfile.ps1 -StoreSinkPassword -Execute'
    Write-ReportLine '     (with no stored password Outlook prompts at every start and never connects to the sink).'
    Write-ReportLine '  4. .\New-TierProfile.ps1 -Verify'
    Write-ReportLine 'This script does not start Outlook: importing is a startup-time action, and owning'
    Write-ReportLine "Outlook's lifetime from a setup script is how a guest ends up with a zombie OUTLOOK.EXE."
}

function Show-Plan {
    Write-ReportLine '== Plan (nothing below has been done) =='
    Write-ReportLine ''
    Write-ReportLine "  profile name        : $ProfileName"
    Write-ReportLine "  email address       : $EmailAddress"
    Write-ReportLine "  hub store name      : $StoreDisplayName  (set AFTER the import, by Rename-OutlookStore.ps1)"
    Write-ReportLine "  POP3                : $SinkHost`:$Pop3Port  (no SSL, no SPA, no stored password)"
    Write-ReportLine "  SMTP                : $SinkHost`:$SmtpPort  (no SSL, no auth)"
    Write-ReportLine "  PRF template        : $TemplatePath"
    Write-ReportLine "  PRF written to      : $prfPath"
    Write-ReportLine "  delivery store      : minted by Outlook under ForcePSTPath, expected $(Join-Path $WorkDir 'Outlook.pst')"
    Write-ReportLine ''
    Write-ReportLine '  Registry it would write:'
    Write-ReportLine "    $outlookKey"
    Write-ReportLine "      ForcePSTPath REG_EXPAND_SZ = $WorkDir   (per-user: every PST Outlook mints by default lands here afterwards)"
    Write-ReportLine "    $setupKey"
    Write-ReportLine "      ImportPRF    REG_SZ        = $prfPath"
    Write-ReportLine '      First-Run    DELETED       (ImportPRF is ignored while it exists)'
    Write-ReportLine '      FirstRun     DELETED       (same)'
    Write-ReportLine ''
    Write-ReportLine '  It writes nothing else, and it does NOT start Outlook.'
    Write-ReportLine ''
    Show-NextSteps
}

function Invoke-Execute {
    Write-ReportLine '== Execute =='
    Write-ReportLine ''

    # -- the starting state -------------------------------------------------------------------

    $running = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)
    if ($running.Count -gt 0) {
        throw ("OUTLOOK.EXE is running (pid " + (($running | ForEach-Object { $_.Id }) -join ', ') +
            "). A .prf is read at startup, so importing into a running Outlook does nothing visible now " +
            "and something surprising later. Close Outlook and re-run. This script will not kill it.")
    }

    if (-not (Test-Path -LiteralPath $outlookKey)) {
        throw ("Not found: $outlookKey. Office $OfficeVersion does not look installed for this user. " +
            "Pass -OfficeVersion if the guest has a different major version.")
    }

    $existing = Get-ProfileNames
    if ($existing -contains $ProfileName -and -not $Force) {
        throw ("A profile named '$ProfileName' already exists. This script expects a checkpoint where it does not. " +
            "Re-run with -Force to import over it - the template's OverwriteProfile=Yes + BackupProfile=No are " +
            "what should make that idempotent, and -Verify will tell you whether they did.")
    }
    Write-ReportLine ("Profiles before: " + $(if ($existing.Count -gt 0) { $existing -join ', ' } else { '<none>' }))

    # Before anything is written, because a policy can send the data file elsewhere.
    $forceState = Get-ForcePstPathState
    $forcePlan = Resolve-ForcePstPathPlan -Current $forceState.Current -CurrentKind $forceState.Kind -Wanted $WorkDir -PolicyValues $forceState.Policies
    if ($forcePlan.Decision -like 'Refuse*') { throw $forcePlan.Message }
    Write-ReportLine "ForcePSTPath: $($forcePlan.Message)"

    # -- render and write the .prf ------------------------------------------------------------

    $prfText = Get-RenderedPrf

    # The folder has to exist: Outlook creates the .pst and not the folder.
    if (-not (Test-Path -LiteralPath $WorkDir)) {
        New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
        Write-ReportLine "Created $WorkDir"
    }
    else {
        Write-ReportLine "$WorkDir already exists"
        $already = @(Get-ChildItem -LiteralPath $WorkDir -Filter '*.pst' -File -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        if ($already.Count -gt 0) {
            Write-ReportLine ("  WARN it already holds: {0}. If one is called Outlook.pst, the store Outlook mints now may get another name - read the path -Verify reports before renaming." -f ($already -join ', '))
        }
    }

    [System.IO.File]::WriteAllText($prfPath, $prfText, (New-Object System.Text.ASCIIEncoding))
    Write-ReportLine "Wrote $prfPath ($($prfText.Length) chars, ASCII, CRLF)"

    $readBack = [System.IO.File]::ReadAllText($prfPath)
    if ($readBack -ne $prfText) {
        throw "The .prf read back differently from what was written. Refusing to continue."
    }
    if ($readBack -notmatch '(?m)^ProfileName=') {
        throw "The written .prf has no ProfileName= line. The template is not what this script expects."
    }
    Pass 'the .prf reads back byte-identical' $prfPath

    # -- registry -----------------------------------------------------------------------------

    # ForcePSTPath before ImportPRF: the start that imports is the one that makes the data file. No New-Item on the Outlook
    # key: with -Force it deletes every value and subkey of a key that exists.
    if ($forcePlan.Decision -ne 'AlreadySet') {
        New-ItemProperty -LiteralPath $outlookKey -Name $forcePstName -Value $WorkDir -PropertyType ExpandString -Force | Out-Null
    }
    $forceBack = Get-ForcePstPathState
    if ($forceBack.Current -eq $WorkDir -and $forceBack.Kind -eq 'ExpandString') {
        Pass 'ForcePSTPath reads back' ("REG_EXPAND_SZ '{0}' under {1}" -f $forceBack.Current, $outlookKey)
    }
    else {
        throw ("ForcePSTPath was written as REG_EXPAND_SZ '$WorkDir' and reads back as {0} '{1}'. Do not start Outlook: the store would be minted somewhere the next steps do not look." -f $forceBack.Kind, $forceBack.Current)
    }

    if (-not (Test-Path -LiteralPath $setupKey)) {
        New-Item -Path $setupKey -Force | Out-Null
        Write-ReportLine "Created $setupKey"
    }

    New-ItemProperty -LiteralPath $setupKey -Name 'ImportPRF' -Value $prfPath -PropertyType String -Force | Out-Null
    Write-ReportLine "Set ImportPRF = $prfPath"

    foreach ($name in @('First-Run', 'FirstRun')) {
        $present = $null
        try { $present = Get-ItemProperty -LiteralPath $setupKey -Name $name -ErrorAction Stop } catch { $present = $null }
        if ($null -ne $present) {
            Remove-ItemProperty -LiteralPath $setupKey -Name $name -Force
            Write-ReportLine "Deleted $name"
        }
        else {
            Write-ReportLine "$name already absent"
        }
    }

    # -- read back what was written -----------------------------------------------------------

    $back = Get-ItemProperty -LiteralPath $setupKey
    if ($back.ImportPRF -eq $prfPath) {
        Pass 'ImportPRF reads back' $prfPath
    }
    else {
        Fail 'ImportPRF reads back' ("Expected '$prfPath', found '" + $back.ImportPRF + "'.")
    }

    foreach ($name in @('First-Run', 'FirstRun')) {
        $still = $back.PSObject.Properties | Where-Object { $_.Name -eq $name }
        if ($null -eq $still) {
            Pass "$name is absent" 'ImportPRF will be honoured at the next Outlook start'
        }
        else {
            Fail "$name is absent" "It is still present, and ImportPRF is ignored while it exists - with no diagnostic anywhere."
        }
    }

    Write-ReportLine ''
    Show-NextSteps
}

# ---- Start.

Write-ReportLine "New-TierProfile.ps1 - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
Write-ReportLine ''

if ($Verify -and $Execute) {
    throw 'Pass -Execute or -Verify, not both: verifying in the same run as writing would assert against a profile Outlook has not read yet, and would pass for the wrong reason.'
}

if ($StoreSinkPassword) {
    if ($Verify) { throw '-StoreSinkPassword takes -Execute or nothing; run -Verify separately.' }
    Invoke-StoreSinkPassword
}
elseif ($Verify) {
    Invoke-Verify
}
elseif ($Execute) {
    Invoke-Execute
}
else {
    Show-Plan
    Write-ReportLine ''
    Write-ReportLine 'Dry run. Nothing written. Re-run with -Execute.'
}

Write-ReportLine ''
if ($script:Failures.Count -gt 0) {
    Write-ReportLine ("{0} check(s) FAILED:" -f $script:Failures.Count)
    foreach ($f in $script:Failures) { Write-ReportLine "  - $f" }
    Save-Log
    exit 1
}

if ($Verify -or $Execute) {
    Write-ReportLine 'All checks passed.'
}
Save-Log
exit 0
