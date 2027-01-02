# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Finishes the guest's configuration at first logon: the things an answer file cannot say.

.DESCRIPTION
    The answer file runs this once on a new guest, at the first logon. Testbed/host/New-AnswerFile.ps1 puts it
    beside autounattend.xml on the answer volume, and the FirstLogonCommands entry of
    Testbed/guest/autounattend.template.xml finds it on whatever drive letter that volume got. Running it
    again by hand is safe: every step sets a value and no step adds one.

    What it sets, and why the answer file cannot:

    1. The preferred languages. Windows has no fixed number for English (Netherlands): it hands one out at run
       time, from 0x2000 on, so an answer file cannot name the language. The list is set here, with the
       keyboard United States-International on every language.

    2. The home location, and the system and user locale.

    3. Power. A guest that sleeps in the middle of a long run does not fail, it hangs, and that looks like a
       COM call that never returned. Fast startup goes too: it keeps an old kernel session over a shutdown.

    4. The account's password never expires. Windows lets a password expire after 42 days, and that ends
       PowerShell Direct and the autologon.

    5. The weekly defragmentation is off. The guest's disk is a file on the host that grows by every block
       Windows moves in it.

    It sets no display language (Set-WinUILanguageOverride). English (Netherlands) has no display texts of its
    own, so Windows falls back to en-GB, on the host too, and the guest shows that fallback and not a setting.

    Every step is logged, and one that fails does not stop the rest. The log ends with every setting read
    back, to compare with the table of the host's settings in Testbed/MEDIA.md.

    It needs administrator rights, for Set-WinSystemLocale and powercfg. FirstLogonCommands have them. The
    system locale and the languages are fully in effect after the next restart, which this script leaves to
    Windows' setup.

    It refuses to run unless the user is -ExpectedUser and the computer's name starts with
    -ExpectedComputerNamePrefix, as on every guest that New-AnswerFile.ps1 makes. It refuses before it opens
    the log, so on a guest a missing first-logon.log means a refusal; run it by hand to read why. When the
    script is not found, the answer file's own command writes a log that says so.

.PARAMETER LogPath
    Where the log goes: by default under C:\Windows\Setup, beside Windows' own setup logs.

.PARAMETER LanguageList
    The preferred languages, most preferred first. en-NL then nl-NL matches the host.

.PARAMETER KeyboardLayout
    The KLID forced onto every language in the list. 00020409 is United States-International.

.PARAMETER GeoId
    Home location. 176 is the Netherlands.

.PARAMETER SystemLocaleName
    The non-Unicode (ANSI) system locale. en-US on the host.

.PARAMETER UserLocaleName
    The formats culture - dates, numbers, currency, first day of week. nl-NL on the host.

.PARAMETER SkipPower
    Leave the power policy, fast startup and the screen saver alone.

.PARAMETER ExpectedUser
    The users this runs for. The answer file's account is vmadmin. The default is the guard: do not widen it.

.PARAMETER ExpectedComputerNamePrefix
    What the computer's name must start with. New-AnswerFile.ps1 makes a guest's name by putting 'OAI-' in
    place of 'OutlookAI-'. An empty string matches no computer.

.EXAMPLE
    .\Complete-FirstLogon.ps1
    .\Complete-FirstLogon.ps1 -SkipPower -LogPath C:\Temp\relocale.log
#>
[CmdletBinding()]
param(
    [string]   $LogPath = 'C:\Windows\Setup\first-logon.log',
    [string[]] $LanguageList = @('en-NL', 'nl-NL'),
    [string]   $KeyboardLayout = '00020409',
    [int]      $GeoId = 176,
    [string]   $SystemLocaleName = 'en-US',
    [string]   $UserLocaleName = 'nl-NL',
    [switch]   $SkipPower,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-'
)

$ErrorActionPreference = 'Continue'

# The guard: first, before the log is opened and before any step.
function Test-GuestIdentity {
    param([string] $UserName, [string] $ComputerName, [string[]] $Users, [string] $Prefix)
    $userOk = $false
    foreach ($u in $Users) { if ($UserName -eq $u) { $userOk = $true } }
    $machineOk = [bool]($Prefix -and $ComputerName -and $ComputerName.StartsWith($Prefix, [System.StringComparison]::OrdinalIgnoreCase))
    return ($userOk -and $machineOk)
}

# travels-alone: the answer volume Testbed/host/New-AnswerFile.ps1 builds carries this one script to a new guest.
# The answer volume holds no other script, so the two functions of the guard are copies of ScriptHelpers.ps1's,
# and Tools/Checks/check-powershell-51.ps1, check 4, holds them identical.
function Assert-TestbedGuestIdentity {
    param([string] $Why = 'This script changes Outlook or Windows on the machine it runs on. On a PC that somebody uses, that would be a real profile with real mail.')
    $users = @($script:ExpectedUser)
    $prefix = $script:ExpectedComputerNamePrefix
    if ($null -eq $prefix) { $prefix = 'OAI-' }
    if (Test-GuestIdentity -UserName $env:USERNAME -ComputerName $env:COMPUTERNAME -Users $users -Prefix $prefix) { return }
    throw ("REFUSING TO RUN.`n`n  logged on as : '{0}'          (allowed: {1})`n  computer name: '{2}'      (must start with: '{3}')`n`n{4}" -f $env:USERNAME, ($users -join ', '), $env:COMPUTERNAME, $prefix, $Why)
}

$GuestGuardWhy = @"
This script rewrites the language list, the system and user locales, the home location, the
power policy, fast startup, the screen saver and the weekly defragmentation of the machine it
runs on. On the maintainer's workstation that is a working machine's regional, power and disk
settings, changed without a word.

It is meant to run once, unattended, at a test guest's first logon, from the answer volume
Testbed/host/New-AnswerFile.ps1 builds. That answer file creates the account from the guest
credential - 'vmadmin' (Testbed/README.md section 2) - and names the computer by replacing
'OutlookAI-' with 'OAI-' in the VM name, so a guest built from it matches both axes. If you built
a guest outside that convention, say so and run this by hand:

    -ExpectedUser <username> -ExpectedComputerNamePrefix <prefix>

Nothing has been written - not even the log, which is opened only once this check has passed.
Do not 'fix' this by widening either default. The defaults are the guard.
"@

Assert-TestbedGuestIdentity -Why $GuestGuardWhy

$script:Failed = 0
$script:Ran = 0

$logDir = Split-Path -Parent $LogPath
if ($logDir -and -not (Test-Path -LiteralPath $logDir)) {
    New-Item -ItemType Directory -Force -Path $logDir | Out-Null
}

function Write-Line([string] $text) {
    $stamped = ('{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $text)
    Write-Output $stamped
    try { Add-Content -LiteralPath $LogPath -Value $stamped -Encoding UTF8 } catch { }
}

function Invoke-Step([string] $what, [scriptblock] $body) {
    $script:Ran++
    try {
        & $body
        Write-Line ("  OK      {0}" -f $what)
    }
    catch {
        $script:Failed++
        Write-Line ("  FAILED  {0} :: {1}" -f $what, $_.Exception.Message)
    }
}

Write-Line '================================================================'
Write-Line ("Complete-FirstLogon.ps1 on {0} as {1}" -f $env:COMPUTERNAME, $env:USERNAME)
Write-Line '================================================================'

# ---- Languages, keyboards, locale ----

# The number of a language as its input methods carry it, four hex digits, or '' when it has none. A language without a
# fixed number gets one from Windows at run time, which Windows keeps in the language's own key as TransientLangId. Until
# then it reads as 0x1000, like every other language without one.
function Get-LanguageNumber([string] $Tag, $TransientLangId) {
    if ($TransientLangId) { return ('{0:x4}' -f [int]$TransientLangId) }
    $fixed = [System.Globalization.CultureInfo]::GetCultureInfo($Tag).LCID
    if ($fixed -eq 0x1000) { return '' }
    return ('{0:x4}' -f $fixed)
}

# What is wrong with the input methods a language has, or ''. Each has to be this keyboard under the language's own number.
# Without that number only the keyboard can be compared.
function Get-InputMethodProblem([string] $Tag, [string[]] $Tips, [string] $Number, [string] $Keyboard) {
    if (@($Tips).Count -eq 0) { return "'$Tag' has no input method." }
    foreach ($tip in $Tips) {
        if ($tip -notmatch (':' + [regex]::Escape($Keyboard) + '$')) { return "'$Tag' kept input method tip '$tip', which is not keyboard $Keyboard." }
        if ($Number -and $tip -ne "${Number}:$Keyboard") { return "'$Tag' has input method tip '$tip', and its own number is $Number." }
    }
    return ''
}

$LanguageKeys = 'HKCU:\Control Panel\International\User Profile'
Invoke-Step ("preferred language list = " + ($LanguageList -join ', ') + " (keyboard $KeyboardLayout on every entry)") {
    if ($LanguageList.Count -lt 1) { throw 'No languages given.' }

    # First the list as it is, so that Windows gives en-NL its number. Until the list has been set, that
    # language has none, and no input method either.
    $seed = New-WinUserLanguageList -Language $LanguageList[0]
    for ($i = 1; $i -lt $LanguageList.Count; $i++) { $seed.Add($LanguageList[$i]) }
    Set-WinUserLanguageList -LanguageList $seed -Force

    # Then the keyboard. An input method reads '<language number, hex>:<keyboard>', and the number is the one
    # Windows just gave, so only the half after the colon is rewritten.
    $list = Get-WinUserLanguageList
    foreach ($entry in $list) {
        $wanted = New-Object System.Collections.Generic.List[string]
        foreach ($tip in @($entry.InputMethodTips)) {
            $forced = [regex]::Replace($tip, ':[0-9A-Fa-f]+$', (':' + $KeyboardLayout))
            if (-not $wanted.Contains($forced)) { $wanted.Add($forced) }
        }
        if ($wanted.Count -eq 0) {
            $number = Get-LanguageNumber $entry.LanguageTag (Get-ItemProperty -LiteralPath "$LanguageKeys\$($entry.LanguageTag)" -ErrorAction SilentlyContinue).TransientLangId
            if (-not $number) { throw "Windows gave '$($entry.LanguageTag)' no input method and no number to make one with." }
            $wanted.Add("${number}:$KeyboardLayout")
        }
        $entry.InputMethodTips.Clear()
        foreach ($tip in $wanted) { $entry.InputMethodTips.Add($tip) }
    }
    Set-WinUserLanguageList -LanguageList $list -Force

    # Both steps can succeed and still leave something else set.
    $final = Get-WinUserLanguageList
    $tags = @($final | ForEach-Object { $_.LanguageTag })
    foreach ($requested in $LanguageList) {
        if ($tags -notcontains $requested) {
            throw ("'{0}' is not in the language list afterwards; got: {1}" -f $requested, ($tags -join ', '))
        }
    }
    foreach ($entry in $final) {
        $number = Get-LanguageNumber $entry.LanguageTag (Get-ItemProperty -LiteralPath "$LanguageKeys\$($entry.LanguageTag)" -ErrorAction SilentlyContinue).TransientLangId
        $problem = Get-InputMethodProblem -Tag $entry.LanguageTag -Tips @($entry.InputMethodTips) -Number $number -Keyboard $KeyboardLayout
        if ($problem) { throw $problem }
    }
}

Invoke-Step "home location GeoId $GeoId" {
    Set-WinHomeLocation -GeoId $GeoId
}

Invoke-Step "system locale (non-Unicode) = $SystemLocaleName" {
    Set-WinSystemLocale -SystemLocale $SystemLocaleName
}

Invoke-Step "user locale / formats = $UserLocaleName" {
    Set-Culture -CultureInfo $UserLocaleName
}

# ---- The account: a password that expires ends PowerShell Direct and the autologon after 42 days ----

Invoke-Step "the password of '$env:USERNAME' never expires" {
    Set-LocalUser -Name $env:USERNAME -PasswordNeverExpires $true
    $account = Get-LocalUser -Name $env:USERNAME
    if ($null -ne $account.PasswordExpires) { throw "PasswordExpires still reads $($account.PasswordExpires) after Set-LocalUser" }
}

# ---- The disk: a file on the host, which defragmenting only makes larger ----

Invoke-Step 'weekly defragmentation off (the task ScheduledDefrag disabled)' {
    $task = Disable-ScheduledTask -TaskPath '\Microsoft\Windows\Defrag\' -TaskName 'ScheduledDefrag' -ErrorAction Stop
    if ([string]$task.State -ne 'Disabled') { throw "the task still reads $($task.State) after Disable-ScheduledTask" }
}

# ---- Power: a guest that sleeps in the middle of a run looks like one that hangs ----

if ($SkipPower) {
    Write-Line '  SKIPPED power policy and fast startup (-SkipPower)'
}
else {
    Invoke-Step 'fast startup off (hibernation disabled, HiberbootEnabled = 0)' {
        # Two separate switches: hibernation can be off while fast startup is still on in the registry.
        $out = & powercfg.exe /hibernate off 2>&1
        if ($LASTEXITCODE -ne 0) { throw ("powercfg /hibernate off exited $LASTEXITCODE : " + ($out -join ' ')) }
        New-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' `
            -Name 'HiberbootEnabled' -PropertyType DWord -Value 0 -Force | Out-Null
    }

    # Zero is never, on mains and on battery: Hyper-V can show a guest a battery.
    $timeouts = @(
        'standby-timeout-ac', 'standby-timeout-dc',
        'monitor-timeout-ac', 'monitor-timeout-dc',
        'disk-timeout-ac', 'disk-timeout-dc',
        'hibernate-timeout-ac', 'hibernate-timeout-dc'
    )
    foreach ($t in $timeouts) {
        Invoke-Step "$t = 0 (never)" {
            $out = & powercfg.exe /change $t 0 2>&1
            if ($LASTEXITCODE -ne 0) { throw ("powercfg /change $t 0 exited $LASTEXITCODE : " + ($out -join ' ')) }
        }
    }

    Invoke-Step 'screen saver off, so session 1 is never locked out from under a running test' {
        Set-ItemProperty -Path 'HKCU:\Control Panel\Desktop' -Name 'ScreenSaveActive' -Value '0' -Force
        Set-ItemProperty -Path 'HKCU:\Control Panel\Desktop' -Name 'ScreenSaverIsSecure' -Value '0' -Force
        Set-ItemProperty -Path 'HKCU:\Control Panel\Desktop' -Name 'ScreenSaveTimeOut' -Value '0' -Force
    }
}

# ---- Everything read back, to compare with the host's settings in Testbed/MEDIA.md ----

Write-Line ''
Write-Line 'READBACK (some values only settle after the next reboot):'
foreach ($probe in @(
        @{ What = 'display language (Get-UICulture)'; Body = { (Get-UICulture).Name } }
        @{ What = 'user locale (Get-Culture)'; Body = { (Get-Culture).Name } }
        @{ What = 'short date pattern'; Body = { (Get-Culture).DateTimeFormat.ShortDatePattern } }
        @{ What = 'number format 4000.5'; Body = { (4000.5).ToString('N2', (Get-Culture)) } }
        @{ What = 'system locale (Get-WinSystemLocale)'; Body = { (Get-WinSystemLocale).Name } }
        @{ What = 'home location (Get-WinHomeLocation)'; Body = { (Get-WinHomeLocation).GeoId } }
        @{ What = 'time zone (Get-TimeZone)'; Body = { (Get-TimeZone).Id } }
        @{ What = "password expires ($env:USERNAME)"; Body = { $a = Get-LocalUser -Name $env:USERNAME; if ($null -eq $a.PasswordExpires) { 'never' } else { $a.PasswordExpires.ToString('yyyy-MM-dd HH:mm') } } }
        @{ What = 'weekly defragmentation'; Body = { (Get-ScheduledTask -TaskPath '\Microsoft\Windows\Defrag\' -TaskName 'ScheduledDefrag' -ErrorAction Stop).State } }
        @{ What = 'language list'; Body = {
                ((Get-WinUserLanguageList) | ForEach-Object {
                    $_.LanguageTag + ' [' + (($_.InputMethodTips) -join ',') + ']'
                }) -join ' ; '
            }
        }
        @{ What = 'Windows'; Body = { (Get-CimInstance Win32_OperatingSystem -Property Caption).Caption + ' ' + [Environment]::OSVersion.Version } }
    )) {
    try {
        Write-Line ("  {0,-38} {1}" -f $probe.What, (& $probe.Body))
    }
    catch {
        Write-Line ("  {0,-38} <could not read: {1}>" -f $probe.What, $_.Exception.Message)
    }
}

Write-Line ''
if ($script:Failed -gt 0) {
    Write-Line ("DONE WITH {0} FAILURE(S) out of {1} step(s). The guest is NOT fully configured; read the FAILED lines above." -f $script:Failed, $script:Ran)
}
else {
    Write-Line ("DONE. All {0} step(s) succeeded. Log: {1}" -f $script:Ran, $LogPath)
}
