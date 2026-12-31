# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Windows' own updates on the one test machine that has internet, OutlookAI-Exchange: paused while
    tests run there, and installed to the end in the one moment that is meant for it.

.DESCRIPTION
    WHY (Docs/live-tier-on-the-vm.md section 4.23). On 2026-12-30 Windows installed its monthly update
    under a whole live run and restarted the machine 42 minutes into the tests, although the policy
    NoAutoRebootWithLoggedOnUsers was set and somebody was logged on. What Windows went by was its active
    hours, which had ended 14 minutes before.

    Windows' own pause does prevent it, and Microsoft says what it does: "Updates that might require a
    restart won't be downloaded or installed until the pause ends", "Your device won't restart
    automatically to finish installation of the updates until the pause ends", and "If updates are in
    progress when you pause updates, those updates are canceled". Defender's signatures need no restart
    and go on coming, which this machine needs (Testbed/README.md section 4e).
    https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/pause-updates-in-windows

      -Pause     Pauses for 35 days from now, the longest Windows allows, by the six values Settings
                 writes, and waits until Windows itself says that it is paused since that moment:
                 PausedQualityStatus and PausedFeatureStatus, which Microsoft documents. It ends by
                 itself; every live run on the machine renews it. The pause leaves the Microsoft Store
                 alone: twelve of its apps began to update by themselves on a new machine, just as Outlook
                 was started for the first time (2026-12-31). So this also sets the policy that stops
                 those, AutoDownload, and it stays set.
                 https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-applicationmanagement#allowappstoreautoupdate
      -Install   Ends the pause, holds Windows at the version it has, and installs everything Windows
                 would install by itself, through the Windows Update Agent. One round: what it installed
                 can need a restart, after which there can be more. The host restarts and calls it again
                 until it says NONE-LEFT, and then pauses again (-UpdateWindows of
                 Testbed/host/Invoke-LiveTierOnGuest.ps1). Outlook has to be closed.
      -Report    What Windows' event log says of updates and restarts since -Since, a time in UTC.
      -SelfTest  The decisions, on made-up updates and events. No Windows Update, any machine.

    THE VERSION IS HELD because on 2026-12-30 Windows offered the machine its next version, 26H2, as an
    automatic update, and the testbed's measurements are those of 25H2. It is the documented policy for
    it - TargetReleaseVersion, ProductVersion and TargetReleaseVersionInfo - and security updates of the
    version go on, until Microsoft ends its support. To let go of it, remove those three values under
    HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate.
    https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-update#targetreleaseversion

    Each step prints lines the runner reads, and exits 0 when what it was asked holds, else 1.

.PARAMETER Since
    With -Report: from when, as a time in UTC that .NET reads ('o').

.EXAMPLE
    # On the guest, elevated (session 0 over PowerShell Direct is):
    & 'C:\OutlookAI-Q5\Set-WindowsUpdates.ps1' -Pause
    & 'C:\OutlookAI-Q5\Set-WindowsUpdates.ps1' -Report -Since '2026-12-30T04:00:00Z'
#>
[CmdletBinding()]
param(
    [switch]   $Pause,
    [switch]   $Install,
    [switch]   $Report,
    [string]   $Since,
    [switch]   $SelfTest,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-EXCHANGE'
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# The longest pause Windows allows; a longer one it does not take.
$PauseDays = 35
$SettingsKey = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings'
$StatusKey = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UpdatePolicy\Settings'
$PolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'
$StoreKey = 'HKLM:\SOFTWARE\Policies\Microsoft\WindowsStore'
$PauseStarts = @('PauseUpdatesStartTime', 'PauseFeatureUpdatesStartTime', 'PauseQualityUpdatesStartTime')
$PauseEnds = @('PauseUpdatesExpiryTime', 'PauseFeatureUpdatesEndTime', 'PauseQualityUpdatesEndTime')
$ActiveHours = @('SetActiveHours', 'ActiveHoursStart', 'ActiveHoursEnd')

# =============================================================================================
# PURE DECISIONS. -SelfTest pins them.
# =============================================================================================

# Whether Windows says that it is paused since the moment that was written. A status of 2 is a pause that ran out.
function Test-Paused($Status, [DateTime] $StartUtc) {
    $since = $StartUtc.ToString('yyyy-MM-dd HH:mm:ss')
    return ($null -ne $Status -and [string]$Status.PausedQualityStatus -eq '1' -and [string]$Status.PausedFeatureStatus -eq '1' -and
        [string]$Status.PausedQualityDate -eq $since -and [string]$Status.PausedFeatureDate -eq $since)
}

# What Windows would install by itself: not a driver somebody has to choose, not what was hidden, and never the next
# version of Windows, should the policy that holds it not have been taken yet.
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

# The day an update of Windows' own was last installed (operation 1, result 2), of Windows Update's history.
function Get-LastUpdate([object[]] $History) {
    $last = $History | Where-Object { $_.Operation -eq 1 -and $_.ResultCode -eq 2 -and (Get-UpdateKind ([string]$_.Title)) -eq 'windows' -and $_.Title -match '\bUpdate\b' } | ForEach-Object { [DateTime]$_.Date } | Sort-Object | Select-Object -Last 1
    if ($null -eq $last) { return 'never' }
    return $last.ToString('yyyy-MM-dd')
}

# A restart somebody asked for names the program: shutdown.exe is the testbed's own (Testbed/host/Restart-Guest.ps1).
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

    $own = [System.IO.File]::ReadAllText($PSCommandPath)
    $guardAt = $own.LastIndexOf('Assert-TestbedGuestIdentity -Why')
    Assert-SelfTestTrue 'the guest guard comes before anything is written' ($guardAt -gt 0 -and $guardAt -lt $own.LastIndexOf('if ($Pause) {'))
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# THE GUEST.
# =============================================================================================
Assert-TestbedGuestIdentity -Why @"
This script pauses and installs Windows' own updates and holds Windows at its version. That is meant for
the one test machine with internet, OutlookAI-Exchange, and for no other PC.
"@
Assert-Elevated 'Windows'' update settings are the machine''s, and only an administrator may change them.'

function Get-Windows { return Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' }
function New-UpdateSearcher { return (New-Object -ComObject Microsoft.Update.Session).CreateUpdateSearcher() }

# A search among what Windows already knows starts its update service, which then reads the pause as it was written.
function Start-UpdateService {
    $searcher = New-UpdateSearcher
    $searcher.Online = $false
    try { [void]$searcher.Search('IsInstalled=0') } catch { Write-Host "  (a search that was to start the update service: $($_.Exception.Message))" }
}

# The Windows that runs, and when Windows last installed an update of its own.
function Write-WindowsLine {
    $windows = Get-Windows
    $searcher = New-UpdateSearcher
    Write-Host "WINDOWS $($windows.DisplayVersion) $($windows.CurrentBuild).$($windows.UBR) updated=$(Get-LastUpdate @($searcher.QueryHistory(0, [Math]::Max(1, $searcher.GetTotalHistoryCount()))))"
}

if ($Pause) {
    # The Store's apps, which the pause leaves alone. 2 is off.
    if (-not (Test-Path -LiteralPath $StoreKey)) { [void](New-Item -Path $StoreKey -Force) }
    Set-ItemProperty -LiteralPath $StoreKey -Name 'AutoDownload' -Value 2 -Type DWord
    $start = [DateTime]::UtcNow
    $end = $start.AddDays($PauseDays)
    foreach ($name in $PauseStarts) { Set-ItemProperty -LiteralPath $SettingsKey -Name $name -Value $start.ToString('yyyy-MM-ddTHH:mm:ssZ') -Type String }
    foreach ($name in $PauseEnds) { Set-ItemProperty -LiteralPath $SettingsKey -Name $name -Value $end.ToString('yyyy-MM-ddTHH:mm:ssZ') -Type String }
    # The hours -Install sets for itself.
    foreach ($name in $ActiveHours) { Remove-ItemProperty -LiteralPath $PolicyKey -Name $name -ErrorAction SilentlyContinue }
    # Windows takes it within seconds when its update service runs, and a search starts that.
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
    # Unpaused, Windows installs by itself as well, and would restart outside its active hours: the 18 hours from now,
    # the longest it allows, are active, and the restart is the host's.
    $hour = (Get-Date).Hour
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'SetActiveHours' -Value 1 -Type DWord
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'ActiveHoursStart' -Value $hour -Type DWord
    Set-ItemProperty -LiteralPath $PolicyKey -Name 'ActiveHoursEnd' -Value (($hour + 18) % 24) -Type DWord
    foreach ($name in $PauseStarts + $PauseEnds) { Remove-ItemProperty -LiteralPath $SettingsKey -Name $name -ErrorAction SilentlyContinue }

    $session = New-Object -ComObject Microsoft.Update.Session
    $installer = $session.CreateUpdateInstaller()
    Start-UpdateService
    # A paused Windows offers next to nothing, which would read as nothing left; and one that installs by itself is let be.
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
    # 43 an installation began, 19 it succeeded, 20 it failed.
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
