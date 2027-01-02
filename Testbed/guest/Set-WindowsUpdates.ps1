# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Windows' own updates on the one test machine that has internet, OutlookAI-Exchange: paused while tests run there, and
    installed when the host asks for it.

.DESCRIPTION
    Runs on the guest, elevated, in Windows PowerShell 5.1; a session over PowerShell Direct is elevated.

    Without a pause Windows installs its monthly update during a live run and restarts the machine in the middle of the
    tests. The policy NoAutoRebootWithLoggedOnUsers does not stop that, also not with somebody logged on: Windows goes by
    its active hours (measured on Windows 11 25H2; Docs/live-tier-on-the-vm.md section 4.23).

    Windows' own pause does stop it. Microsoft says: "Updates that might require a restart won't be downloaded or
    installed until the pause ends", "Your device won't restart automatically to finish installation of the updates until
    the pause ends", and "If updates are in progress when you pause updates, those updates are canceled". Defender's
    signatures need no restart and go on coming, which this machine needs (Testbed/README.md section 4e).
    https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/pause-updates-in-windows

    Each step prints lines that Testbed/host/Invoke-LiveTierOnGuest.ps1 reads, and exits with 0 when what it was asked
    holds, else with 1. A call asks for one step.

.PARAMETER Pause
    Pauses the updates for 35 days from now, the longest Windows allows. It writes the six values that Windows' Settings
    writes, and waits until Windows itself says that it is paused since that moment (PausedQualityStatus and
    PausedFeatureStatus, which Microsoft documents). The pause ends by itself; every live run on the machine renews it.

    The pause leaves the Microsoft Store alone, whose apps update by themselves, also while Outlook starts. So this also
    sets the policy that stops those updates, AutoDownload, which stays set:
    https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-applicationmanagement#allowappstoreautoupdate

.PARAMETER Install
    Ends the pause and installs everything Windows would install by itself, through the Windows Update Agent. Outlook has
    to be closed. This is one round: what it installed can need a restart, after which there can be more. The host
    restarts the machine and calls this again until it says NONE-LEFT, and then pauses again (-UpdateWindows of
    Testbed/host/Invoke-LiveTierOnGuest.ps1).

    It first holds Windows at the version it has, because Windows offers its next version as an automatic update and the
    testbed's measurements are those of 25H2. Security updates of that version go on until Microsoft ends its support.
    It uses the documented policy, TargetReleaseVersion, ProductVersion and TargetReleaseVersionInfo; to let go of the
    version, remove those three values under HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate:
    https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-update#targetreleaseversion

.PARAMETER Report
    Says what Windows' event log holds on updates, and on restarts by Windows, since -Since.

.PARAMETER Since
    With -Report, which needs it: from when, as a time in UTC that .NET reads ('o').

.PARAMETER SelfTest
    Checks the decisions on made-up updates and events. Needs no Windows Update and runs on any machine.

.PARAMETER ExpectedUser
    The users the machine may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What the machine's name starts with. Any other computer is refused.

.EXAMPLE
    & 'C:\OutlookAI-Q5\Set-WindowsUpdates.ps1' -Pause
    & 'C:\OutlookAI-Q5\Set-WindowsUpdates.ps1' -Report -Since '2026-12-30T04:00:00Z'
#>
[CmdletBinding(DefaultParameterSetName = 'Nothing')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Pause')]    [switch] $Pause,
    [Parameter(Mandatory = $true, ParameterSetName = 'Install')]  [switch] $Install,
    [Parameter(Mandatory = $true, ParameterSetName = 'Report')]   [switch] $Report,
    [Parameter(Mandatory = $true, ParameterSetName = 'Report')]   [string] $Since,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-EXCHANGE'
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# The longest pause Windows allows; it does not take a longer one.
$PauseDays = 35
$SettingsKey = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings'
$StatusKey = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UpdatePolicy\Settings'
$PolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'
$StoreKey = 'HKLM:\SOFTWARE\Policies\Microsoft\WindowsStore'
$PauseStarts = @('PauseUpdatesStartTime', 'PauseFeatureUpdatesStartTime', 'PauseQualityUpdatesStartTime')
$PauseEnds = @('PauseUpdatesExpiryTime', 'PauseFeatureUpdatesEndTime', 'PauseQualityUpdatesEndTime')
$ActiveHours = @('SetActiveHours', 'ActiveHoursStart', 'ActiveHoursEnd')

# ---- Decisions, without Windows Update. The self-test checks them.

# Whether Windows says that it is paused since the moment that was written. A status of 2 is a pause that ran out.
function Test-Paused($Status, [DateTime] $StartUtc) {
    $since = $StartUtc.ToString('yyyy-MM-dd HH:mm:ss')
    return ($null -ne $Status -and [string]$Status.PausedQualityStatus -eq '1' -and [string]$Status.PausedFeatureStatus -eq '1' -and
        [string]$Status.PausedQualityDate -eq $since -and [string]$Status.PausedFeatureDate -eq $since)
}

# What Windows would install by itself: no driver that somebody has to choose, nothing hidden, and never the next version
# of Windows, in case Windows has not yet taken the policy that holds the version.
function Select-Automatic([object[]] $Updates) {
    return @($Updates | Where-Object { $_.AutoSelectOnWebSites -and -not $_.IsHidden -and @($_.Categories | Where-Object { $_.Name -eq 'Upgrades' }).Count -eq 0 })
}

# Whose update a title names: Defender's go on during a pause and need no restart, and the Store's apps are not Windows'
# updates. Everything else is Windows'.
function Get-UpdateKind([string] $Title) {
    if ($Title -match 'KB(2267602|4052623|5007651)\b') { return 'defender' }
    if ($Title -match '^[0-9A-Z]{12}-') { return 'store' }
    return 'windows'
}

# The day Windows last installed an update of its own, from Windows Update's history (operation 1 is an installation,
# result 2 is that it succeeded).
function Get-LastUpdate([object[]] $History) {
    $last = $History | Where-Object { $_.Operation -eq 1 -and $_.ResultCode -eq 2 -and (Get-UpdateKind ([string]$_.Title)) -eq 'windows' -and $_.Title -match '\bUpdate\b' } | ForEach-Object { [DateTime]$_.Date } | Sort-Object | Select-Object -Last 1
    if ($null -eq $last) { return 'never' }
    return $last.ToString('yyyy-MM-dd')
}

# Whether Windows itself restarted the machine. The event names the program that asked; shutdown.exe is the testbed's own
# (Testbed/host/Restart-Guest.ps1).
function Test-RestartByWindows([string] $Program) { return ($Program -and $Program -notmatch '(?i)\\shutdown\.exe\b') }

function Invoke-SelfTest {
    Start-SelfTest
    $at = [DateTime]::new(2026, 12, 30, 4, 46, 19, [DateTimeKind]::Utc)
    $paused = [pscustomobject]@{ PausedQualityStatus = 1; PausedFeatureStatus = 1; PausedQualityDate = '2026-12-30 04:46:19'; PausedFeatureDate = '2026-12-30 04:46:19' }
    Assert-SelfTestTrue 'paused since the moment that was written' (Test-Paused $paused $at)
    $paused.PausedFeatureStatus = 0
    Assert-SelfTestTrue 'one of the two not paused is not paused' (-not (Test-Paused $paused $at))
    $paused.PausedFeatureStatus = 1; $paused.PausedQualityDate = '2026-12-30 04:42:16'
    Assert-SelfTestTrue 'an earlier pause is not this one, which Windows has not taken yet' (-not (Test-Paused $paused $at))
    $paused.PausedQualityDate = '2026-12-30 04:46:19'; $paused.PausedQualityStatus = 2
    Assert-SelfTestTrue 'one that ran out is no pause' (-not (Test-Paused $paused $at))
    Assert-SelfTestTrue 'and no status at all is none either' (-not (Test-Paused $null $at))

    $offered = @(
        [pscustomobject]@{ Title = 'a security update'; AutoSelectOnWebSites = $true; IsHidden = $false; Categories = @([pscustomobject]@{ Name = 'Security Updates' }) },
        [pscustomobject]@{ Title = 'a driver to choose'; AutoSelectOnWebSites = $false; IsHidden = $false; Categories = @([pscustomobject]@{ Name = 'Drivers' }) },
        [pscustomobject]@{ Title = 'one that was hidden'; AutoSelectOnWebSites = $true; IsHidden = $true; Categories = @() },
        [pscustomobject]@{ Title = 'the next Windows'; AutoSelectOnWebSites = $true; IsHidden = $false; Categories = @([pscustomobject]@{ Name = 'Upgrades' }) })
    Assert-SelfTestEqual 'of four offered, what Windows would install by itself' 'a security update' (@(Select-Automatic $offered | ForEach-Object { $_.Title }) -join ', ')
    Assert-SelfTestEqual 'and of none, none' 0 @(Select-Automatic @()).Count

    Assert-SelfTestEqual 'whose each title is' 'defender defender defender store windows windows' ((@(
        'Security Intelligence Update for Microsoft Defender Antivirus - KB2267602 (Version 1.469.20.0) - Current Channel (Broad)',
        'Update for Microsoft Defender Antivirus antimalware platform - KB4052623 (Version 4.18.26110.10) - Current Channel (Broad)',
        'Update for Windows Security platform - KB5007651 (Version 10.0.29700.1004) - Current Channel (Broad)',
        '9WZDNCRFJBH4-Microsoft.Windows.Photos', '2026-11 Security Update (KB5132061) (26200.9974)', 'Windows 11, version 26H2') | ForEach-Object { Get-UpdateKind $_ }) -join ' ')
    $history = @(
        [pscustomobject]@{ Operation = 1; ResultCode = 2; Date = [DateTime]::new(2026, 11, 12); Title = '2026-11 Security Update (KB5132061) (26200.9974)' },
        [pscustomobject]@{ Operation = 1; ResultCode = 2; Date = [DateTime]::new(2026, 10, 14); Title = '2026-10 .NET Framework Security Update (KB5127690)' },
        [pscustomobject]@{ Operation = 1; ResultCode = 4; Date = [DateTime]::new(2026, 12, 9); Title = '2026-12 Security Update (KB5143579) (26200.10251)' },
        [pscustomobject]@{ Operation = 1; ResultCode = 2; Date = [DateTime]::new(2026, 12, 29); Title = 'Security Intelligence Update for Microsoft Defender Antivirus - KB2267602 (Version 1.469.20.0) - Current Channel (Broad)' })
    Assert-SelfTestEqual 'the last update of Windows'' own is the newest that went in, not one that failed nor Defender''s' '2026-11-12' (Get-LastUpdate $history)
    Assert-SelfTestEqual 'of one update too, and of none there is none' '2026-10-14 never' "$(Get-LastUpdate @($history[1])) $(Get-LastUpdate @())"
    Assert-SelfTestTrue 'a restart by Windows'' updates is Windows''' (Test-RestartByWindows 'C:\WINDOWS\uus\packages\preview\AMD64\MoUsoCoreWorker.exe (OAI-EXCHANGE)')
    Assert-SelfTestTrue 'and one by the testbed is not' (-not (Test-RestartByWindows 'C:\WINDOWS\system32\shutdown.exe (OAI-EXCHANGE)'))

    # A call with two steps would do one of them and say nothing of the other.
    $sets = @((Get-Command $PSCommandPath).ParameterSets)
    $steps = @('Pause', 'Install', 'Report')
    $together = @($sets | Where-Object { $set = $_; @($set.Parameters | Where-Object { $steps -contains $_.Name }).Count -gt 1 })
    Assert-SelfTestEqual 'no two steps go in one call' '' (@($together | ForEach-Object { $_.Name }) -join ', ')
    $report = @($sets | Where-Object { @($_.Parameters | Where-Object { $_.Name -eq 'Report' }).Count -gt 0 })
    Assert-SelfTestEqual 'and -Report asks for the moment it reports from' $true ([bool]@($report[0].Parameters | Where-Object { $_.Name -eq 'Since' -and $_.IsMandatory }).Count)

    $own = [System.IO.File]::ReadAllText($PSCommandPath)
    $guardAt = $own.LastIndexOf('Assert-TestbedGuestIdentity -Why')
    Assert-SelfTestTrue 'the guest guard comes before anything is written' ($guardAt -gt 0 -and $guardAt -lt $own.LastIndexOf('if ($Pause) {'))
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- The guest.
Assert-TestbedGuestIdentity -Why @"
This script pauses and installs Windows' own updates and holds Windows at its version. That is meant for
the one test machine with internet, OutlookAI-Exchange, and for no other PC.
"@
Assert-Elevated 'Windows'' update settings are the machine''s, and only an administrator may change them.'

function Get-Windows { return Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' }
function New-UpdateSearcher { return (New-Object -ComObject Microsoft.Update.Session).CreateUpdateSearcher() }

# A search among what Windows already knows starts its update service, which then reads the pause that was written.
function Start-UpdateService {
    $searcher = New-UpdateSearcher
    $searcher.Online = $false
    try { [void]$searcher.Search('IsInstalled=0') } catch { Write-Host "  (a search that was to start the update service: $($_.Exception.Message))" }
}

# Which Windows runs, and when it last installed an update of its own.
function Write-WindowsLine {
    $windows = Get-Windows
    $searcher = New-UpdateSearcher
    Write-Host "WINDOWS $($windows.DisplayVersion) $($windows.CurrentBuild).$($windows.UBR) updated=$(Get-LastUpdate @($searcher.QueryHistory(0, [Math]::Max(1, $searcher.GetTotalHistoryCount()))))"
}

if ($Pause) {
    # The pause leaves the Store's apps alone. 2 turns their automatic updates off.
    if (-not (Test-Path -LiteralPath $StoreKey)) { [void](New-Item -Path $StoreKey -Force) }
    Set-ItemProperty -LiteralPath $StoreKey -Name 'AutoDownload' -Value 2 -Type DWord
    $start = [DateTime]::UtcNow
    $end = $start.AddDays($PauseDays)
    foreach ($name in $PauseStarts) { Set-ItemProperty -LiteralPath $SettingsKey -Name $name -Value $start.ToString('yyyy-MM-ddTHH:mm:ssZ') -Type String }
    foreach ($name in $PauseEnds) { Set-ItemProperty -LiteralPath $SettingsKey -Name $name -Value $end.ToString('yyyy-MM-ddTHH:mm:ssZ') -Type String }
    # -Install sets these.
    foreach ($name in $ActiveHours) { Remove-ItemProperty -LiteralPath $PolicyKey -Name $name -ErrorAction SilentlyContinue }
    # Windows takes the pause within seconds when its update service runs. A search starts that service.
    $status = $null
    $held = $false
    for ($try = 1; $try -le 24 -and -not $held; $try++) {
        Start-Sleep -Seconds 5
        $status = Get-ItemProperty -LiteralPath $StatusKey -ErrorAction SilentlyContinue
        $held = Test-Paused $status $start
        if (-not $held -and $try -eq 4) { Start-UpdateService }
    }
    if (-not $held) { Write-Host "PAUSE-FAILED Windows does not say that it is paused since $($start.ToString('o')): quality $($status.PausedQualityStatus) $($status.PausedQualityDate), feature $($status.PausedFeatureStatus) $($status.PausedFeatureDate)"; exit 1 }
    Write-Host "PAUSED until $($end.ToString('yyyy-MM-dd'))"
    Write-WindowsLine
    exit 0
}

if ($Install) {
    Assert-OutlookNotRunning 'An update can restart Windows, which would end Outlook with its data files open.'
    $windows = Get-Windows
    if (-not (Test-Path -LiteralPath $PolicyKey)) { [void](New-Item -Path $PolicyKey -Force) }
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'TargetReleaseVersion' -Value 1 -Type DWord
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'ProductVersion' -Value 'Windows 11' -Type String
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'TargetReleaseVersionInfo' -Value ([string]$windows.DisplayVersion) -Type String
    # Without the pause Windows also installs by itself, and restarts outside its active hours. So the next 18 hours, the
    # most it allows, are active, and only the host restarts the machine.
    $hour = (Get-Date).Hour
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'SetActiveHours' -Value 1 -Type DWord
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'ActiveHoursStart' -Value $hour -Type DWord
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'ActiveHoursEnd' -Value (($hour + 18) % 24) -Type DWord
    foreach ($name in $PauseStarts + $PauseEnds) { Remove-ItemProperty -LiteralPath $SettingsKey -Name $name -ErrorAction SilentlyContinue }

    $session = New-Object -ComObject Microsoft.Update.Session
    $installer = $session.CreateUpdateInstaller()
    Start-UpdateService
    # A paused Windows offers next to nothing, which would look like nothing left. And if Windows is installing by itself,
    # wait until it is done.
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $stillPaused = [string](Get-ItemProperty -LiteralPath $StatusKey -ErrorAction SilentlyContinue).PausedQualityStatus -eq '1'
        if (-not $stillPaused -and -not $installer.IsBusy) { break }
        if ($stillPaused -and $waited.Elapsed.TotalMinutes -gt 5) { Write-Host 'INSTALL-FAILED Windows still says that it is paused, 5 minutes after the pause was taken off'; exit 1 }
        if ($waited.Elapsed.TotalMinutes -gt 90) { Write-Host 'INSTALL-FAILED Windows was still installing by itself after 90 minutes'; exit 1 }
        Start-Sleep -Seconds 10
    }
    $offered = Select-Automatic @($session.CreateUpdateSearcher().Search('IsInstalled=0').Updates)
    if ((New-Object -ComObject Microsoft.Update.SystemInfo).RebootRequired) { Write-Host 'RESTART-NEEDED before the rest can be installed'; exit 0 }
    if ($offered.Count -eq 0) { Write-Host 'NONE-LEFT'; Write-WindowsLine; exit 0 }

    $updates = New-Object -ComObject Microsoft.Update.UpdateColl
    foreach ($update in $offered) {
        if (-not $update.EulaAccepted) { $update.AcceptEula() }
        [void]$updates.Add($update)
    }
    $downloader = $session.CreateUpdateDownloader()
    $downloader.Updates = $updates
    $got = $downloader.Download()
    Write-Host "  downloaded: result $($got.ResultCode)"
    $installer.Updates = $updates
    $result = $installer.Install()
    $failed = 0
    for ($i = 0; $i -lt $updates.Count; $i++) {
        $one = $result.GetUpdateResult($i)
        if ($one.ResultCode -ne 2) { $failed++ }
        Write-Host ('INSTALLED result={0} error=0x{1:X8} {2}' -f $one.ResultCode, $one.HResult, $updates.Item($i).Title)
    }
    if ($failed -eq $updates.Count) { Write-Host "INSTALL-FAILED none of $failed update(s) went in"; exit 1 }
    Write-Host 'RESTART-NEEDED to finish and to look for more'
    exit 0
}

if ($Report) {
    $from = [DateTime]::Parse($Since, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime()
    # Event 43: an installation began. 19: it succeeded. 20: it failed.
    $verbs = @{ 43 = 'began'; 19 = 'installed'; 20 = 'failed' }
    foreach ($e in @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-WindowsUpdateClient'; Id = 19, 20, 43; StartTime = $from } -ErrorAction SilentlyContinue | Sort-Object TimeCreated)) {
        $title = [string](@(([xml]$e.ToXml()).Event.EventData.Data | Where-Object { $_.Name -eq 'updateTitle' } | ForEach-Object { $_.'#text' }) -join '')
        Write-Host "UPDATE $($e.TimeCreated.ToString('HH:mm:ss')) $(Get-UpdateKind $title) $($verbs[[int]$e.Id]) $title"
    }
    foreach ($e in @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'User32'; Id = 1074; StartTime = $from } -ErrorAction SilentlyContinue | Sort-Object TimeCreated)) {
        $program = [string](@(([xml]$e.ToXml()).Event.EventData.Data)[0].'#text')
        if (Test-RestartByWindows $program) { Write-Host "RESTART-BY-WINDOWS $($e.TimeCreated.ToString('HH:mm:ss')) $program" }
    }
    Write-Host 'REPORT-DONE'
    exit 0
}

Write-Host 'Nothing asked: -Pause, -Install or -Report.'
exit 1
