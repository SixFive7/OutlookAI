#Requires -Version 5.1
<#
.SYNOPSIS
    On a test guest: the released OutlookAI, installed as a person installs it, updates itself to a release
    candidate; then the new version's Settings button and one request from its AI pane. One phase per call.

.DESCRIPTION
    RUN BY Testbed/host/Invoke-ReleaseRehearsal.ps1 and by nothing else: it takes the guest, stages what the
    phases need, calls them in order, fetches the results and puts the guest back. The clean-machine item of
    2026-12-26: three things nobody had seen work. Docs/live-tier-on-the-vm.md section 4.19 is the record.

    THE LOOPBACK STAND-IN FOR GITHUB. The released version is not changed in any way, so it asks
    https://api.github.com itself. This guest has no network; its hosts file names the four hosts below as
    127.0.0.1, a server of this script answers there, and a certificate made here, which only this guest
    trusts, names them:
      api.github.com                          the latest release: GitHub's own answer for the released
                                              version, with the candidate's tag, name, size and notes in it;
                                              304 when asked with the ETag it gave, as GitHub does
      github.com                              the installer's address: 302, as GitHub answers
      release-assets.githubusercontent.com    the installer
      builds.dotnet.microsoft.com             Microsoft's .NET runtime package, which setup downloads

    THE PHASES, each its own process, in this order:
      Prepare      elevated, session 0. Takes out the add-in the guest's checkpoint holds, and every trace of
                   it for this user, so that OutlookAI was never here; certificate, hosts file, the server.
      Serve        the server, as SYSTEM, until the guest is restored.
      Install      the released installer, double-clicked: no arguments.
      FirstStart   Outlook started as Explorer starts it; the "Publisher cannot be verified" question
                   answered with Install, as a person does; the update polled, downloaded and checked; the
                   pane's own words about it.
      Update       Outlook's window closed with its X; the update installs itself. With -WithServer an agent's
                   mail server of the released version is connected to Outlook meanwhile.
      SecondStart  the new version: nothing asked, the group on the Home tab, its Settings button, the poll
                   that finds nothing newer, what the update kept, the mail server on its own .NET runtime.
      Pane         a new mail, one instruction, the answer of a stand-in for Claude Code in the draft.
      Uninstall    the uninstaller, and what it leaves of the person's settings.

    THE STAND-IN FOR CLAUDE CODE is the live pane tests' own (T2 ClaudeCliStandIn): the host takes its source
    out of that class, and the guest compiles it to where the pane starts Claude Code. No login, no model.

    MAIL. A phase opens one compose window as a person does, never sends, never saves and closes it without
    saving; the pane writes into that window, which is what is measured. No item is made, changed, moved or
    deleted by this script, and the checkpoint takes back whatever Outlook did.

    WHAT EACH PHASE WRITES into <Dir>\results: <phase>.json - every check with its verdict and what was seen -
    and numbered pictures of the screen. The exit code is 0 when every check held, else 1.

    THE GUARD: vmadmin (Assert-TestbedGuest) on an Outlook guest, and -Execute. Windows PowerShell 5.1 only:
    no ternary, no `??`, ASCII only.

.PARAMETER Phase
    The phase to run.

.PARAMETER Dir
    The folder the host staged everything in, rehearsal.json among it.

.PARAMETER SelfTest
    The pure decisions, against made-up inputs. Touches nothing; runs on the build VM.
#>
[CmdletBinding()]
param(
    [ValidateSet('', 'Prepare', 'Serve', 'Install', 'FirstStart', 'Update', 'SecondStart', 'Pane', 'Uninstall')] [string] $Phase = '',
    [string]   $Dir = 'C:\OutlookAI-Q5\release-rehearsal',
    [switch]   $Execute,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

$OutlookExe = 'C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE'
$SetupDir = Join-Path $env:LOCALAPPDATA 'OutlookAI\Setup'
$AppKey = 'HKCU:\Software\OutlookAI'
$AddInKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI'
$InclusionKey = 'Software\Microsoft\VSTO\Security\Inclusion'
$UninstallKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\{78AF2871-0CEB-4451-B80D-455552E37C91}_is1'
$ServedHosts = @('api.github.com', 'github.com', 'release-assets.githubusercontent.com', 'builds.dotnet.microsoft.com')
$ServerTask = 'OutlookAI-LoopbackGitHub'
$TrustPromptTitle = 'Microsoft Office Customization Installer'
$Instruction = 'Write a short mail that the rehearsal went well.'
$AnswerLine = 'The rehearsal went well, says the stand-in for Claude.'

# =================================================================================================
# PURE DECISIONS. -SelfTest pins them.
# =================================================================================================

# What the stand-in answers one request with: Status, and File, Location or Json. $Config is rehearsal.json.
function Get-Answer {
    param([string] $HostName, [string] $Path, [string] $IfNoneMatch, [string] $ETag, [object] $Config)
    if ($HostName -eq 'api.github.com' -and $Path -eq $Config.latestPath) {
        if ($IfNoneMatch -and $IfNoneMatch.Contains($ETag.Trim('W', '/', '"'))) { return [pscustomobject]@{ Status = 304; Json = $false; Location = $null; File = $null } }
        return [pscustomobject]@{ Status = 200; Json = $true; Location = $null; File = $null }
    }
    if ($HostName -eq 'github.com' -and $Path -eq $Config.downloadPath) {
        return [pscustomobject]@{ Status = 302; Json = $false; Location = 'https://release-assets.githubusercontent.com/github-production-release-asset/1/rehearsal?sp=r&spr=https'; File = $null }
    }
    if ($HostName -eq 'release-assets.githubusercontent.com' -and $Path -eq '/github-production-release-asset/1/rehearsal') {
        return [pscustomobject]@{ Status = 200; Json = $false; Location = $null; File = $Config.candidateFile }
    }
    if ($HostName -eq 'builds.dotnet.microsoft.com' -and $Path -eq $Config.runtimePath) {
        return [pscustomobject]@{ Status = 200; Json = $false; Location = $null; File = $Config.runtimeFile }
    }
    return [pscustomobject]@{ Status = 404; Json = $false; Location = $null; File = $null }
}

# What differs between two lists of 'name = value' lines: the values gone or changed, and the new ones.
function Compare-Lines {
    param([string[]] $Before, [string[]] $After)
    $now = @{}
    foreach ($l in @($After)) { if ($l) { $at = $l.IndexOf(' = '); $now[$l.Substring(0, $at)] = $l.Substring($at + 3) } }
    $was = @{}
    $lost = @()
    foreach ($l in @($Before)) {
        if (-not $l) { continue }
        $at = $l.IndexOf(' = ')
        $name = $l.Substring(0, $at)
        $was[$name] = $true
        if (-not $now.ContainsKey($name)) { $lost += "$name is gone" }
        elseif ($now[$name] -cne $l.Substring($at + 3)) { $lost += "$name was $($l.Substring($at + 3)), is $($now[$name])" }
    }
    return [pscustomobject]@{ Lost = @($lost); New = @(@($now.Keys) | Where-Object { -not $was.ContainsKey($_) } | Sort-Object) }
}

# Whether a line of the pane or of Settings is the version line of -Version: 'v3.2.0.1866 - checked 1m ago'.
function Test-VersionLine {
    param([string] $Text, [string] $Version)
    return [bool]($Text -match ('^v' + [regex]::Escape($Version) + '(\s|$)'))
}

function Invoke-SelfTest {
    Start-SelfTest
    $c = [pscustomobject]@{ latestPath = '/repos/a/b/releases/latest'; downloadPath = '/a/b/releases/download/v2/x.exe'; candidateFile = 'x.exe'; runtimePath = '/dotnet/r.zip'; runtimeFile = 'r.zip' }
    $etag = 'W/"abc"'
    $a = Get-Answer 'api.github.com' '/repos/a/b/releases/latest' '' $etag $c
    Assert-SelfTestTrue 'the latest release is answered with its JSON' ($a.Status -eq 200 -and $a.Json)
    Assert-SelfTestEqual 'and with 304 when the updater already has it, also without the W/' 304 (Get-Answer 'api.github.com' '/repos/a/b/releases/latest' '"abc"' $etag $c).Status
    Assert-SelfTestEqual 'another ETag gets the JSON' 200 (Get-Answer 'api.github.com' '/repos/a/b/releases/latest' '"x"' $etag $c).Status
    $a = Get-Answer 'github.com' '/a/b/releases/download/v2/x.exe' '' $etag $c
    Assert-SelfTestTrue 'the installer''s address answers 302 to the assets host, as GitHub does' ($a.Status -eq 302 -and $a.Location.StartsWith('https://release-assets.githubusercontent.com/'))
    $to = [Uri]$a.Location
    Assert-SelfTestEqual 'and that address is the installer' 'x.exe' (Get-Answer $to.Host $to.AbsolutePath '' $etag $c).File
    Assert-SelfTestEqual 'the runtime package is served under Microsoft''s own name' 'r.zip' (Get-Answer 'builds.dotnet.microsoft.com' '/dotnet/r.zip' '' $etag $c).File
    Assert-SelfTestEqual 'anything else is 404' 404 (Get-Answer 'github.com' '/a/b/other' '' $etag $c).Status
    Assert-SelfTestEqual 'and so is one host''s path on another' 404 (Get-Answer 'github.com' '/dotnet/r.zip' '' $etag $c).Status

    $d = Compare-Lines @('k\a = 1', 'k\b = x = y') @('k\b = x = y', 'k\a = 1', 'k\c = 3')
    Assert-SelfTestTrue 'nothing lost when every value is still there, an equals sign in one too' (@($d.Lost).Count -eq 0 -and $d.New -contains 'k\c')
    $d = Compare-Lines @('k\a = 1', 'k\b = 2') @('k\a = 0')
    Assert-SelfTestTrue 'a changed value and one that is gone are both lost' (@($d.Lost).Count -eq 2)
    Assert-SelfTestTrue 'the version line is known by its version' ((Test-VersionLine 'v3.2.0.7 - checked 1m ago' '3.2.0.7') -and (Test-VersionLine 'v3.2.0.7' '3.2.0.7'))
    Assert-SelfTestTrue 'and another version''s is not' (-not (Test-VersionLine 'v3.2.0.71 - checked' '3.2.0.7') -and -not (Test-VersionLine 'v3.1.0.325' '3.2.0.7'))
    exit (Complete-SelfTest)
}
if ($SelfTest) { Invoke-SelfTest }

# =================================================================================================
# THE GUARD, before anything else.
# =================================================================================================
. (Join-Path $PSScriptRoot 'OutlookMapiInterop.ps1')
Assert-TestbedGuest -ExpectedUser $ExpectedUser
if ($env:COMPUTERNAME -notmatch '^OAI-(UN)?INDEXED') { throw "REFUSING TO RUN on $($env:COMPUTERNAME): only an Outlook guest, never the build VM or the Exchange VM." }
if (-not $Phase) { throw 'say which -Phase.' }
if (-not $Execute) { Write-Host "DRY RUN - would run $Phase in $Dir"; exit 0 }

$config = [System.IO.File]::ReadAllText((Join-Path $Dir 'rehearsal.json')) | ConvertFrom-Json
$results = Join-Path $Dir 'results'
$state = Join-Path $Dir 'state'
$serverLog = Join-Path $results 'github-stand-in.log'
foreach ($d in @($results, $state)) { New-Item -ItemType Directory -Force -Path $d | Out-Null }

# =================================================================================================
# THE STAND-IN FOR GITHUB.
# =================================================================================================
if ($Phase -eq 'Serve') {
    $json = [System.IO.File]::ReadAllBytes((Join-Path $Dir 'latest.json'))
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $etag = 'W/"' + (([BitConverter]::ToString($sha.ComputeHash($json))) -replace '-', '').ToLowerInvariant() + '"'
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add('https://+:443/')
    $listener.Start()
    while ($true) {
        $ctx = $listener.GetContext()
        $rq = $ctx.Request
        $rs = $ctx.Response
        $sent = 0L
        $status = 0
        $began = [DateTime]::UtcNow
        try {
            $answer = Get-Answer -HostName $rq.Url.Host -Path $rq.Url.AbsolutePath -IfNoneMatch ([string]$rq.Headers['If-None-Match']) -ETag $etag -Config $config
            $status = $answer.Status
            $rs.StatusCode = $status
            if ($rq.Url.Host -eq 'api.github.com' -and $status -ne 404) { $rs.Headers['ETag'] = $etag }
            if ($answer.Location) { $rs.RedirectLocation = $answer.Location }
            if ($answer.Json) {
                $rs.ContentType = 'application/json; charset=utf-8'
                $rs.ContentLength64 = $json.Length
                $rs.OutputStream.Write($json, 0, $json.Length)
                $sent = $json.Length
            }
            if ($answer.File) {
                $file = [System.IO.File]::OpenRead((Join-Path $Dir $answer.File))
                try {
                    $rs.ContentType = 'application/octet-stream'
                    $rs.ContentLength64 = $file.Length
                    $file.CopyTo($rs.OutputStream, 1048576)
                    $sent = $file.Length
                }
                finally { $file.Dispose() }
            }
        }
        catch { $status = "FAILED $($_.Exception.Message)" }
        finally { try { $rs.Close() } catch { } }
        $line = [ordered]@{ utc = $began.ToString('o'); method = $rq.HttpMethod; host = $rq.Url.Host; path = $rq.Url.AbsolutePath; agent = $rq.UserAgent; ifNoneMatch = [string]$rq.Headers['If-None-Match']; status = $status; bytes = $sent; ms = [int]([DateTime]::UtcNow - $began).TotalMilliseconds }
        [System.IO.File]::AppendAllText($serverLog, (($line | ConvertTo-Json -Compress) + "`r`n"))
    }
}

# =================================================================================================
# WHAT THE PHASES SHARE.
# =================================================================================================
$script:checks = New-Object System.Collections.Generic.List[object]
$script:facts = [ordered]@{ phase = $Phase; guestStartUtc = [DateTime]::UtcNow.ToString('o') }
function Add-Check([string] $What, [bool] $Ok, [string] $Seen) {
    $script:checks.Add([pscustomobject]@{ what = $What; ok = $Ok; seen = $Seen })
    $mark = 'FAIL'
    if ($Ok) { $mark = 'ok  ' }
    Write-Host ("  {0} {1} {2} - {3}" -f (Get-Date -Format 'HH:mm:ss'), $mark, $What, $Seen)
}
function Note([string] $Text) { Write-Host ("  {0}      {1}" -f (Get-Date -Format 'HH:mm:ss'), $Text) }

function Read-ServerLog {
    if (-not (Test-Path -LiteralPath $serverLog)) { return @() }
    $fs = New-Object System.IO.FileStream($serverLog, 'Open', 'Read', 'ReadWrite')
    try { $text = (New-Object System.IO.StreamReader($fs)).ReadToEnd() } finally { $fs.Dispose() }
    return @($text -split "`r`n" | Where-Object { $_ } | ForEach-Object { $_ | ConvertFrom-Json })
}

# Every value under a key as 'path\name = value', its subkeys' too.
function Get-SettingLines([string] $Path) {
    $lines = @()
    if (-not (Test-Path -LiteralPath $Path)) { return $lines }
    $keys = @(Get-Item -LiteralPath $Path) + @(Get-ChildItem -LiteralPath $Path -Recurse -ErrorAction SilentlyContinue)
    foreach ($k in $keys) {
        foreach ($n in $k.GetValueNames()) {
            $v = $k.GetValue($n, $null, 'DoNotExpandEnvironmentNames')
            if ($v -is [byte[]]) { $v = [BitConverter]::ToString($v) }
            $lines += ('{0}\{1} = {2}' -f $k.Name, $n, ((@($v) -join '|') -replace "[\r\n]+", '\n'))
        }
    }
    return @($lines | Sort-Object)
}

function Get-InstalledState {
    $s = [ordered]@{}
    $u = Get-ItemProperty -LiteralPath $UninstallKey -ErrorAction SilentlyContinue
    if ($u) { $s.version = [string]$u.DisplayVersion } else { $s.version = '' }
    $a = Get-ItemProperty -LiteralPath $AddInKey -ErrorAction SilentlyContinue
    if ($a) { $s.manifest = [string]$a.Manifest; $s.loadBehavior = [int]$a.LoadBehavior } else { $s.manifest = ''; $s.loadBehavior = -1 }
    $s.files = [ordered]@{}
    foreach ($f in @('OutlookAI.dll', 'McpServer\OutlookAI.McpServer.exe', 'McpServer\OutlookAI.ComHost.exe', 'RuntimeSetup\OutlookAI.RuntimeSetup.exe', 'RegisterAI\RegisterAI.exe')) {
        $p = Join-Path $SetupDir $f
        if (Test-Path -LiteralPath $p) { $s.files[$f] = [string](Get-Item -LiteralPath $p).VersionInfo.FileVersion } else { $s.files[$f] = '' }
    }
    $url = ConvertTo-InclusionUrl ([string]$s.manifest)
    $s.trustEntries = @(Get-InclusionEntries $InclusionKey | Where-Object { Test-SameInclusionUrl $_.Url $url }).Count
    $s.trustedPublishers = @(Get-ChildItem Cert:\CurrentUser\TrustedPublisher -ErrorAction SilentlyContinue | ForEach-Object { $_.Thumbprint })
    $s.privateRuntimes = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet\shared\Microsoft.NETCore.App') -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    return $s
}

function Complete-Phase {
    $bad = @($script:checks | Where-Object { -not $_.ok })
    $script:facts.checks = @($script:checks.ToArray())
    $script:facts.ok = ($bad.Count -eq 0 -and $script:checks.Count -gt 0)
    [System.IO.File]::WriteAllText((Join-Path $results "$Phase.json"), ($script:facts | ConvertTo-Json -Depth 8))
    Write-Host "PHASE $Phase $($script:checks.Count) check(s), $($bad.Count) failed"
    if ($script:facts.ok) { exit 0 }
    exit 1
}

# =================================================================================================
# PREPARE: elevated, no desktop.
# =================================================================================================
if ($Phase -eq 'Prepare') {
    Assert-Elevated 'it writes the hosts file, a machine certificate and a SYSTEM task.'
    Assert-OutlookNotRunning 'the checkpoint holds Outlook closed; something started it.'
    $script:facts.windows = [Environment]::OSVersion.VersionString
    $script:facts.outlook = [string](Get-Item -LiteralPath $OutlookExe).VersionInfo.ProductVersion
    $script:facts.checkpointHeld = Get-InstalledState
    # Windows would set the frozen clock to today some 38 minutes after the restore (runbook section 4.5c).
    $hold = @(Invoke-NativeCommand { & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $Dir 'Set-GuestClockHold.ps1') -Execute 2>&1 }) -join ' '
    Add-Check 'the frozen clock is held' ($LASTEXITCODE -eq 0) "$([DateTime]::UtcNow.ToString('u')), $hold"

    # OutlookAI out, as if it never was here. The checkpoint's add-in was installed elevated, so its uninstaller is run so.
    $un = Join-Path $SetupDir 'unins000.exe'
    if (Test-Path -LiteralPath $un) {
        $p = Start-Process -FilePath $un -ArgumentList '/VERYSILENT', '/NORESTART', '/SUPPRESSMSGBOXES' -PassThru
        [void]$p.WaitForExit(120000)
        $until = (Get-Date).AddSeconds(30)
        while ((Test-Path -LiteralPath $UninstallKey) -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 500 }
    }
    foreach ($k in @($AppKey, $AddInKey, $UninstallKey)) { if (Test-Path -LiteralPath $k) { Remove-Item -LiteralPath $k -Recurse -Force } }
    $folder = Join-Path $env:LOCALAPPDATA 'OutlookAI'
    if (Test-Path -LiteralPath $folder) { Remove-Item -LiteralPath $folder -Recurse -Force }
    foreach ($e in @(Get-InclusionEntries $InclusionKey | Where-Object { $_.Url -like '*OutlookAI*' })) { Remove-Item -LiteralPath "HKCU:\$InclusionKey\$($e.Name)" -Recurse -Force }
    foreach ($cert in @(Get-ChildItem Cert:\CurrentUser\TrustedPublisher -ErrorAction SilentlyContinue | Where-Object { $_.Subject -like '*OutlookAI*' })) { Remove-Item -LiteralPath $cert.PSPath -Force }
    foreach ($f in @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue)) { Remove-Item -LiteralPath $f.FullName -Force }
    $left = Get-InstalledState
    Add-Check 'OutlookAI is not on this machine' (-not $left.version -and -not $left.manifest -and -not (Test-Path -LiteralPath $folder) -and -not (Test-Path -LiteralPath $AppKey)) "version '$($left.version)', manifest '$($left.manifest)', $(@(Get-InclusionEntries $InclusionKey).Count) VSTO trust entr(y/ies) of others"
    $claude = Join-Path $env:USERPROFILE '.local\bin\claude.exe'
    Add-Check 'no Claude Code here' (-not (Test-Path -LiteralPath $claude)) $claude

    # Four names, one certificate that only this machine trusts, and the server.
    $cert = New-SelfSignedCertificate -DnsName $ServedHosts -CertStoreLocation Cert:\LocalMachine\My -NotAfter (Get-Date).AddYears(1)
    $root = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root', 'LocalMachine')
    $root.Open('ReadWrite'); $root.Add($cert); $root.Close()
    $bind = @(Invoke-NativeCommand { & netsh.exe http add sslcert ipport=0.0.0.0:443 "certhash=$($cert.Thumbprint)" 'appid={5a2c9d0e-6f3b-4f6e-9a51-0e4b7c1d2f88}' certstorename=MY 2>&1 }) -join ' '
    $hosts = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
    [System.IO.File]::AppendAllText($hosts, "`r`n" + ((@($ServedHosts | ForEach-Object { "127.0.0.1 $_" })) -join "`r`n") + "`r`n")
    [void](Invoke-NativeCommand { & ipconfig.exe /flushdns 2>&1 })
    $line = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Phase Serve -Dir `"$Dir`" -Execute -ExpectedUser `"$($env:COMPUTERNAME)$`""
    Register-ScheduledTask -TaskName $ServerTask -Force -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $line) `
        -Principal (New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero)) | Out-Null
    Start-ScheduledTask -TaskName $ServerTask
    $tag = ''
    $why = ''
    $until = (Get-Date).AddSeconds(60)
    while (-not $tag -and (Get-Date) -lt $until) {
        try {
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
            $tag = [string]((Invoke-WebRequest -Uri "https://api.github.com$($config.latestPath)" -UseBasicParsing -TimeoutSec 20).Content | ConvertFrom-Json).tag_name
        }
        catch { $why = $_.Exception.Message; Start-Sleep -Seconds 2 }
    }
    Add-Check 'the stand-in for GitHub answers, over a certificate this machine trusts' ($tag -eq $config.candidateTag) "the latest release is '$tag' $why; netsh: $bind"
    Start-Sleep -Seconds 5
    Add-Check 'the hosts file keeps the four names' ([System.IO.File]::ReadAllText($hosts).Contains('127.0.0.1 builds.dotnet.microsoft.com')) $hosts
    $sig = Get-AuthenticodeSignature -LiteralPath (Join-Path $Dir $config.candidateFile)
    $script:facts.candidateSignature = [ordered]@{ status = [string]$sig.Status; signer = $sig.SignerCertificate.Thumbprint; timestamper = [string]$sig.TimeStamperCertificate.Subject; timestamperFrom = [string]$sig.TimeStamperCertificate.NotBefore; clock = [string](Get-Date) }
    Note "the candidate's signature by this machine's clock and roots: $($sig.Status)"
    Complete-Phase
}

# =================================================================================================
# THE DESKTOP: UI Automation, a real pointer, real keys, pictures.
# =================================================================================================
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing, System.Windows.Forms
. (Join-Path $PSScriptRoot 'OutlookDialogUia.ps1')
$pointerSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class OaiRehearsalDesk {
    [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
    public static void Move(int x, int y) { SetCursorPos(x, y); }
    public static void Click(int x, int y) {
        SetCursorPos(x, y); System.Threading.Thread.Sleep(150);
        mouse_event(2, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(4, 0, 0, 0, UIntPtr.Zero);
    }
    // Every window a person can see, the ones another window owns too, the front one first.
    public static IntPtr[] Visible() {
        List<IntPtr> found = new List<IntPtr>();
        OutlookAI.Core.AddIn.NativeWindows.EnumWindows(delegate(IntPtr h, IntPtr l) {
            OutlookAI.Core.AddIn.NativeWindows.RECT r;
            if (OutlookAI.Core.AddIn.NativeWindows.IsWindowVisible(h) && OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(h, out r)
                && r.Right - r.Left > 1 && r.Bottom - r.Top > 1) { found.Add(h); }
            return true;
        }, IntPtr.Zero);
        return found.ToArray();
    }
    public static int ProcessOf(IntPtr h) { uint p; OutlookAI.Core.AddIn.NativeWindows.GetWindowThreadProcessId(h, out p); return (int)p; }
}
'@
Add-Type -TypeDefinition ($pointerSource + "`n" + (Get-NativeWindowsSource)) -Language CSharp
$Uia = [System.Windows.Automation.AutomationElement]
$Kind = [System.Windows.Automation.ControlType]

function Save-Picture([string] $Name) {
    $n = @(Get-ChildItem -LiteralPath $results -Filter '*.png' -ErrorAction SilentlyContinue).Count + 1
    $file = Join-Path $results ('{0:00}-{1}.png' -f $n, $Name)
    $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
    $bmp = New-Object System.Drawing.Bitmap($b.Width, $b.Height)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try { $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size); $bmp.Save($file, [System.Drawing.Imaging.ImageFormat]::Png) }
    catch { Note "no picture '$Name': $($_.Exception.Message)" }
    finally { $g.Dispose(); $bmp.Dispose() }
    Note "picture $(Split-Path -Leaf $file)"
}

# The windows a person can see: handle, process, class, title, element.
function Get-Windows {
    $list = @()
    foreach ($h in [OaiRehearsalDesk]::Visible()) {
        try {
            $e = $Uia::FromHandle($h)
            $name = ''
            try { $name = (Get-Process -Id ([OaiRehearsalDesk]::ProcessOf($h)) -ErrorAction Stop).ProcessName } catch { }
            $list += [pscustomobject]@{ Handle = $h; Process = $name; Class = [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($h); Title = [string]$e.Current.Name; Element = $e }
        }
        catch { }
    }
    return $list
}
function Find-Window([string] $Title) { return @(Get-Windows | Where-Object { $_.Title -eq $Title }) | Select-Object -First 1 }
function Get-ExplorerWindow { return @(Get-Windows | Where-Object { $_.Class -eq 'rctrl_renwnd32' -and $_.Title -notmatch ' - (Message|Rich Text|Plain Text|HTML)' }) | Select-Object -First 1 }
function Get-ComposeWindow { return @(Get-Windows | Where-Object { $_.Class -eq 'rctrl_renwnd32' -and $_.Title -match ' - Message ' }) | Select-Object -First 1 }

function Click-Element($Element) {
    $r = $Element.Current.BoundingRectangle
    [OaiRehearsalDesk]::Click([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2))
}
function Move-PointerAway { [OaiRehearsalDesk]::Move(0, 32767) }
function Close-Window($Element) { $Element.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() }

# Every text under an element that a person can read: labels, buttons, tabs.
function Get-Texts($Element) {
    $out = @()
    foreach ($e in @(Get-UiaTree $Element 1500)) { try { $n = [string]$e.Current.Name; if ($n -and -not $e.Current.IsOffscreen) { $out += "$($e.Current.ControlType.ProgrammaticName -replace '^ControlType\.', ''): $n" } } catch { } }
    return $out
}
function Wait-Until([int] $Seconds, [scriptblock] $Test) {
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    while ($clock.Elapsed.TotalSeconds -lt $Seconds) {
        $r = & $Test
        if ($r) { return $r }
        Start-Sleep -Milliseconds 500
    }
    return $null
}

# Outlook as a person starts it: a shortcut handed to the running shell, so its parent and its token are Explorer's.
# Windows that come up are named, the VSTO question is answered with Install where -AnswerTrust says so.
# Returns the seconds to Outlook's window and every window that asked something.
function Start-OutlookAsAPerson([switch] $AnswerTrust, [int] $Seconds = 420) {
    $lnk = Join-Path $state 'Outlook.lnk'
    $shell = New-Object -ComObject WScript.Shell
    $s = $shell.CreateShortcut($lnk); $s.TargetPath = $OutlookExe; $s.Arguments = "/profile `"$($config.profile)`""; $s.Save()
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    Start-Process -FilePath explorer.exe -ArgumentList "`"$lnk`""
    $asked = @()
    $window = $null
    $quietSince = $null
    while ($clock.Elapsed.TotalSeconds -lt $Seconds) {
        $all = @(Get-Windows)
        $prompt = @($all | Where-Object { $_.Title -eq $TrustPromptTitle }) | Select-Object -First 1
        if ($prompt) {
            $quietSince = $null
            if ($asked -notcontains $TrustPromptTitle) {
                $asked += $TrustPromptTitle
                Start-Sleep -Seconds 1
                Save-Picture 'trust-question'
                $script:facts.trustQuestion = @(Get-Texts $prompt.Element)
            }
            if (-not $AnswerTrust) { break }
            $b = Find-Named $prompt.Element $Kind::Button 'Install'
            if ($b) { Click-Element $b; Note 'answered the trust question with Install' }
            Start-Sleep -Seconds 2
            continue
        }
        $e = Get-ExplorerWindow
        if ($e) {
            if (-not $window) { $window = $e; Note "Outlook's window after $([int]$clock.Elapsed.TotalSeconds) s: $($e.Title)" }
            if ($null -eq $quietSince) { $quietSince = $clock.Elapsed.TotalSeconds }
            if ($clock.Elapsed.TotalSeconds - $quietSince -gt 15) { break }
        }
        Start-Sleep -Milliseconds 500
    }
    foreach ($w in @(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Class -ne 'rctrl_renwnd32' -and $_.Title })) { $asked += "$($w.Class) '$($w.Title)'" }
    return [pscustomobject]@{ Window = $window; Asked = @($asked); Seconds = [math]::Round($clock.Elapsed.TotalSeconds, 1) }
}

# The X of Outlook's window, and how long its process then lives.
function Close-OutlookAsAPerson([int] $Seconds = 180) {
    $e = Get-ExplorerWindow
    if (-not $e) { return [pscustomobject]@{ Closed = $false; Seconds = 0; Left = 'no window of Outlook''s to close' } }
    $pids = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    Close-Window $e.Element
    $gone = Wait-Until $Seconds { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $pids -contains $_.Id }).Count -eq 0 }
    $left = ''
    if (-not $gone) {
        Save-Picture 'outlook-still-runs'
        $left = "still running; its windows: " + ((@(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' } | ForEach-Object { "$($_.Class) '$($_.Title)'" })) -join ', ')
    }
    return [pscustomobject]@{ Closed = [bool]$gone; Seconds = [math]::Round($clock.Elapsed.TotalSeconds, 1); Left = $left }
}

# A new mail as a person opens one, with the pane beside it: the window, and the pane's version line.
function Open-NewMail {
    Start-Process -FilePath $OutlookExe -ArgumentList '/c', 'ipm.note'
    $w = Wait-Until 90 { Get-ComposeWindow }
    if (-not $w) { return $null }
    [void](Wait-Until 60 { Find-Named $w.Element $Kind::Button 'Draft new email' })
    Start-Sleep -Seconds 2
    return $w
}
function Get-VersionLine($Element) {
    foreach ($t in @(Get-Texts $Element)) { if ($t -match ':\s(v\d+\.\d+\.\d+.*)$') { return $Matches[1] } }
    return ''
}
function Close-WithoutSaving($Window) {
    Close-Window $Window.Element
    $d = Wait-Until 6 { Find-Window 'Microsoft Outlook' }
    if ($d) { $no = Find-Named $d.Element $Kind::Button 'No'; if ($no) { Click-Element $no } }
    [void](Wait-Until 15 { -not (Get-ComposeWindow) })
}

# A process of the updater's or of setup's: OutlookAI-<random>.exe and Inno Setup's own .tmp beside it.
function Get-SetupProcesses { return @(Get-Process -Name 'OutlookAI-*' -ErrorAction SilentlyContinue) }

try {
    Move-PointerAway

    if ($Phase -eq 'Install') {
        $p = Start-Process -FilePath (Join-Path $Dir $config.releasedFile) -PassThru
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $seen = @()
        while (-not $p.HasExited -and $clock.Elapsed.TotalSeconds -lt 300) {
            foreach ($w in @(Get-Windows | Where-Object { $_.Process -like 'OutlookAI-*' })) { if ($seen -notcontains $w.Title) { $seen += $w.Title; Save-Picture 'released-setup' } }
            Start-Sleep -Milliseconds 700
        }
        $script:facts.setupWindows = $seen
        $done = $p.HasExited
        Add-Check 'the released installer ends by itself' ($done -and $p.ExitCode -eq 0) "ended $done, exit $(if ($done) { $p.ExitCode }), $([int]$clock.Elapsed.TotalSeconds) s, windows: $($seen -join ', ')"
        $now = Get-InstalledState
        $script:facts.installed = $now
        Add-Check "OutlookAI $($config.releasedVersion) is installed" ($now.version -eq $config.releasedVersion -and $now.files['OutlookAI.dll'] -eq $config.releasedVersion) "registered $($now.version), OutlookAI.dll $($now.files['OutlookAI.dll']), $($now.manifest)"
    }

    if ($Phase -eq 'FirstStart') {
        # The one choice of a person's that this version keeps - "do not register in Claude Code" - and a value no
        # version knows: the update has to leave both.
        New-Item -Path "$AppKey\Mcp" -Force | Out-Null
        New-ItemProperty -LiteralPath "$AppKey\Mcp" -Name 'GlobalRegistrationEnabled' -PropertyType DWord -Value 0 -Force | Out-Null
        New-ItemProperty -LiteralPath $AppKey -Name 'RehearsalMark' -PropertyType String -Value 'kept' -Force | Out-Null

        $o = Start-OutlookAsAPerson -AnswerTrust
        $script:facts.start = [ordered]@{ seconds = $o.Seconds; asked = $o.Asked }
        Add-Check 'Outlook opens with the released add-in' ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $file = Wait-Until 180 {
            $got = @(Read-ServerLog | Where-Object { $_.host -eq 'release-assets.githubusercontent.com' -and "$($_.status)" -eq '200' })
            if ($got.Count -gt 0) { @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue) | Select-Object -First 1 }
        }
        Start-Sleep -Seconds 8
        $log = @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' })
        Add-Check 'it polled GitHub and downloaded the candidate' ($log.Count -gt 0 -and $null -ne $file) ((@($log | ForEach-Object { "$($_.host) $($_.status) $($_.bytes) bytes" })) -join '; ')
        $kept = ($null -ne $file -and (Test-Path -LiteralPath $file.FullName))
        $hash = ''
        if ($kept) { $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash }
        Add-Check 'it accepted the installer: a refused one is deleted at once' ($kept -and $hash -eq $config.candidateSha256) "$(if ($file) { $file.Name }), sha256 $hash"
        $mail = Open-NewMail
        $line = ''
        if ($mail) { $line = Get-VersionLine $mail.Element; Move-PointerAway; Save-Picture 'released-pane-update-ready'; Close-WithoutSaving $mail }
        $script:facts.versionLine = $line
        Add-Check 'its pane says that the update waits for Outlook to close' ($line -match 'ready - installs on close') "'$line'"
        [System.IO.File]::WriteAllLines((Join-Path $state 'settings-before.txt'), @(Get-SettingLines $AppKey))
    }

    if ($Phase -eq 'Update') {
        $before = @([System.IO.File]::ReadAllLines((Join-Path $state 'settings-before.txt')))
        $agent = $null
        if ($config.withServer) {
            . (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
            try {
                $agent = Start-McpStdioServer -ServerExe (Join-Path $SetupDir 'McpServer\OutlookAI.McpServer.exe') -ClientName 'release-rehearsal' -TimeoutSeconds 120
                $reply = Invoke-McpRequest -Session $agent -Method 'tools/call' -Params @{ name = 'list_accounts'; arguments = @{} }
                Add-Check 'an agent''s mail server of the released version is connected to Outlook' (-not $reply.error -and -not $reply.result.isError) (([string]@($reply.result.content)[0].text) -replace '\s+', ' ')
            }
            catch { Add-Check 'an agent''s mail server of the released version is connected to Outlook' $false $_.Exception.Message }
        }
        $c = Close-OutlookAsAPerson
        $script:facts.outlookClosed = [ordered]@{ closed = $c.Closed; seconds = $c.Seconds; left = $c.Left }
        Add-Check 'Outlook ends when its window is closed' $c.Closed "$($c.Seconds) s $($c.Left)"
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $started = Wait-Until 60 { @(Get-SetupProcesses).Count -gt 0 }
        $script:facts.setupStartedAfterSeconds = [math]::Round($clock.Elapsed.TotalSeconds, 1)
        Add-Check 'the update starts by itself after that' ([bool]$started) "$($script:facts.setupStartedAfterSeconds) s after Outlook had ended"
        $titles = @()
        $pictures = 0
        $quiet = 0
        while ($started -and $clock.Elapsed.TotalSeconds -lt 420 -and $quiet -lt 6) {
            if (@(Get-SetupProcesses).Count -eq 0) { $quiet++ } else { $quiet = 0 }
            foreach ($w in @(Get-Windows | Where-Object { $_.Process -like 'OutlookAI-*' })) {
                $text = "$($w.Class) '$($w.Title)'"
                if ($titles -notcontains $text) { $titles += $text }
                if ($pictures -lt 4) { $pictures++; Save-Picture 'update-installs' }
            }
            Start-Sleep -Milliseconds 500
        }
        $script:facts.setupSeconds = [math]::Round($clock.Elapsed.TotalSeconds - 3, 1)
        $script:facts.setupWindows = $titles
        $now = Get-InstalledState
        $script:facts.installed = $now
        Add-Check 'setup ends by itself, nobody asked anything' ($started -and $quiet -ge 6) "about $($script:facts.setupSeconds) s; its windows: $($titles -join ', ')"
        Add-Check "OutlookAI $($config.candidateVersion) is installed" ($now.version -eq $config.candidateVersion -and $now.files['OutlookAI.dll'] -eq $config.candidateVersion -and $now.files['McpServer\OutlookAI.McpServer.exe'] -eq $config.candidateVersion) "registered $($now.version); $((@($now.files.Keys | ForEach-Object { "$_ $($now.files[$_])" })) -join ', ')"
        Add-Check 'the mail server''s own .NET runtime is in place' (@($now.privateRuntimes) -contains $config.runtimeVersion) "$(@($now.privateRuntimes) -join ', ')"
        $d = Compare-Lines $before @(Get-SettingLines $AppKey)
        $script:facts.settings = [ordered]@{ lost = $d.Lost; new = $d.New }
        Add-Check 'the update changed none of the settings that were there' ($d.Lost.Count -eq 0) "$($before.Count) value(s) before; lost or changed: $($d.Lost.Count) $($d.Lost -join '; '); new: $($d.New -join ', ')"
        Add-Check 'VSTO''s trust entry is still there' ($now.trustEntries -eq 1) "$($now.trustEntries)"
        if ($agent) {
            $gone = $agent.Process.WaitForExit(5000)
            Add-Check 'the old mail server was stopped for the update' $gone "exited $gone"
            [void](Stop-McpStdioServer -Session $agent -WaitMilliseconds 5000 -KillIfStillRunning)
        }
        foreach ($l in @('dotnet-setup.log')) { $f = Join-Path $env:LOCALAPPDATA "OutlookAI\$l"; if (Test-Path -LiteralPath $f) { Copy-Item -LiteralPath $f -Destination $results -Force } }
        $script:facts.leftInTemp = @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Name) $($_.Length)" })
        $script:facts.launchersLeft = @(Get-Process -Name powershell -ErrorAction SilentlyContinue | Where-Object { $_.Id -ne $PID -and $_.SessionId -eq (Get-Process -Id $PID).SessionId }).Count
        Save-Picture 'after-the-update'
    }

    if ($Phase -eq 'SecondStart') {
        $polledBefore = @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' }).Count
        $o = Start-OutlookAsAPerson
        $script:facts.start = [ordered]@{ seconds = $o.Seconds; asked = $o.Asked }
        Add-Check 'Outlook opens with the new version and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $(if (@($o.Asked).Count) { $o.Asked -join ', ' } else { 'nothing' })"
        $w = Get-ExplorerWindow
        if (-not $w) { Complete-Phase }
        try { $w.Element.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).SetWindowVisualState('Maximized'); Start-Sleep -Seconds 2 } catch { }
        $button = Wait-Until 60 {
            $g = Find-Named $w.Element $Kind::Group 'OutlookAI'
            if ($g) { Find-Named $g $Kind::Button 'Settings' }
        }
        Save-Picture 'home-tab'
        $homeTab = Find-Named $w.Element $Kind::TabItem 'Home'
        $onHome = $false
        if ($homeTab) { try { $onHome = $homeTab.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Current.IsSelected } catch { } }
        Add-Check 'the OutlookAI group with its Settings button is on the Home tab' ($null -ne $button -and $onHome) "button $(if ($button) { "at $($button.Current.BoundingRectangle)" } else { 'not found' }), Home selected $onHome, add-in LoadBehavior $((Get-InstalledState).loadBehavior)"
        if (-not $button) { [System.IO.File]::WriteAllLines((Join-Path $results 'outlook-window-texts.txt'), @(Get-Texts $w.Element)); Complete-Phase }
        Click-Element $button
        $s = Wait-Until 30 { Find-Window 'OutlookAI Settings' }
        if ($s) { $s = $s.Element }
        Start-Sleep -Seconds 3
        Move-PointerAway
        Save-Picture 'settings'
        $line = ''
        if ($s) {
            $texts = @(Get-Texts $s)
            [System.IO.File]::WriteAllLines((Join-Path $results 'settings-texts.txt'), $texts)
            $line = Get-VersionLine $s
        }
        Add-Check 'the button opens OutlookAI Settings' ($null -ne $s) "'$line'"
        # The new version's own first poll: 30 s after Outlook started. GitHub's latest is what it is, so it stays.
        $polled = Wait-Until 90 { @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' }).Count -gt $polledBefore }
        Start-Sleep -Seconds 10
        $new = @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' } | Select-Object -Skip $polledBefore)
        if ($s) { $line = Get-VersionLine $s; Save-Picture 'settings-after-the-poll' }
        Add-Check 'the new version polls GitHub and finds nothing newer' ($polled -and $new.Count -eq 1 -and $new[0].host -eq 'api.github.com' -and (Test-VersionLine $line $config.candidateVersion)) "$((@($new | ForEach-Object { "$($_.host) $($_.status)" })) -join '; '); Settings says '$line'"
        if ($s) { Close-Window $s }
        $d = Compare-Lines @([System.IO.File]::ReadAllLines((Join-Path $state 'settings-before.txt'))) @(Get-SettingLines $AppKey)
        $script:facts.settings = [ordered]@{ changed = $d.Lost; new = $d.New }
        Add-Check 'the choices made before the update still stand' (@($d.Lost | Where-Object { $_ -match 'GlobalRegistrationEnabled|RehearsalMark|\\Tuning\\Desired' }).Count -eq 0) "what the new version rewrote: $($d.Lost -join '; ')"
        [System.IO.File]::WriteAllLines((Join-Path $results 'registry-after.txt'), @(Get-SettingLines $AppKey))
        . (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
        $server = $null
        try {
            $server = Start-McpStdioServer -ServerExe (Join-Path $SetupDir 'McpServer\OutlookAI.McpServer.exe') -ClientName 'release-rehearsal' -TimeoutSeconds 120
            $reply = Invoke-McpRequest -Session $server -Method 'tools/call' -Params @{ name = 'outlook_health'; arguments = @{} }
            $text = [string]@($reply.result.content)[0].text
            [System.IO.File]::WriteAllText((Join-Path $results 'outlook-health.json'), $text)
            Add-Check 'the installed mail server answers an agent' (-not $reply.error -and -not $reply.result.isError -and $text.Contains($config.candidateVersion)) "outlook_health, $($text.Length) characters, names $($config.candidateVersion): $($text.Contains($config.candidateVersion))"
        }
        catch { Add-Check 'the installed mail server answers an agent' $false $_.Exception.Message }
        finally { if ($server) { [void](Stop-McpStdioServer -Session $server -KillIfStillRunning) } }
    }

    if ($Phase -eq 'Pane') {
        # The live pane tests' stand-in, compiled to where the pane starts Claude Code.
        $bin = Join-Path $env:USERPROFILE '.local\bin'
        New-Item -ItemType Directory -Force -Path $bin | Out-Null
        # Asked to choose a signature, it names the first there is, as Claude names one from the list it is given.
        $signature = @((Get-SignatureFiles).Files | Where-Object { $_.Extension -eq '.htm' } | ForEach-Object { $_.BaseName } | Sort-Object) | Select-Object -First 1
        [System.IO.File]::WriteAllText((Join-Path $bin 'standin-signature'), [string]$signature)
        [System.IO.File]::WriteAllText((Join-Path $bin 'standin-body'), "Hello,`n`n$AnswerLine`n`nKind regards")
        $csc = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
        $built = @(Invoke-NativeCommand { & $csc /nologo /target:exe "/out:$bin\claude.exe" (Join-Path $Dir 'claude-stand-in.cs') 2>&1 }) -join ' '
        Add-Check 'the stand-in for Claude Code is where the pane starts it' (Test-Path -LiteralPath "$bin\claude.exe") "$bin\claude.exe $built"
        $mail = Open-NewMail
        if (-not $mail) { Save-Picture 'no-new-mail'; Add-Check 'a new mail opens' $false 'no compose window within 90 s'; Complete-Phase }
        $line = Get-VersionLine $mail.Element
        $draft = Find-Named $mail.Element $Kind::Button 'Draft new email'
        $box = $null
        foreach ($e in @(Get-UiaTree $mail.Element 1500)) { try { if ($e.Current.ClassName -like 'WindowsForms10.EDIT*' -and -not $e.Current.IsOffscreen) { $box = $e; break } } catch { } }
        Add-Check 'the pane stands beside a new mail, the new version''s' ($null -ne $draft -and $null -ne $box -and (Test-VersionLine $line $config.candidateVersion)) "version line '$line'"
        if ($draft -and $box) {
            Click-Element $box
            Start-Sleep -Milliseconds 700
            [System.Windows.Forms.SendKeys]::SendWait($Instruction)
            Start-Sleep -Milliseconds 700
            Save-Picture 'pane-instruction'
            Click-Element $draft
            Move-PointerAway
            $body = ''
            $attach = Connect-RunningOutlook
            [void](Wait-Until 120 {
                    try { $script:body = [string]$attach.App.ActiveInspector().WordEditor.Content.Text } catch { $script:body = '' }
                    $script:body.Contains($AnswerLine)
                })
            $body = $script:body
            Start-Sleep -Seconds 4
            $texts = @(Get-Texts $mail.Element)
            [System.IO.File]::WriteAllLines((Join-Path $results 'pane-texts.txt'), $texts)
            Save-Picture 'pane-answer'
            if ($attach.App) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($attach.App) }
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            Add-Check 'the answer is in the draft' ($body.Contains($AnswerLine)) (($body -replace '\s+', ' ').Trim())
            $prompts = Join-Path $bin 'standin-log'
            $asked = ''
            if (Test-Path -LiteralPath $prompts) { $asked = [System.IO.File]::ReadAllText($prompts); Copy-Item -LiteralPath $prompts -Destination (Join-Path $results 'what-the-pane-asked.txt') -Force }
            Add-Check 'and what was typed is what was asked' ($asked.Contains($Instruction)) "$($asked.Length) characters to the stand-in"
        }
        Close-WithoutSaving $mail
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends with the new version too, so the next update can come' $c.Closed "$($c.Seconds) s $($c.Left)"
        Start-Sleep -Seconds 5
        Add-Check 'and no second installer starts' (@(Get-SetupProcesses).Count -eq 0) "$(@(Get-SetupProcesses).Count) running"
    }

    if ($Phase -eq 'Uninstall') {
        $before = @(Get-SettingLines $AppKey)
        $p = Start-Process -FilePath (Join-Path $SetupDir 'unins000.exe') -ArgumentList '/VERYSILENT', '/NORESTART', '/SUPPRESSMSGBOXES' -PassThru
        [void]$p.WaitForExit(120000)
        [void](Wait-Until 60 { -not (Test-Path -LiteralPath $UninstallKey) })
        Start-Sleep -Seconds 3
        $after = @(Get-SettingLines $AppKey)
        $d = Compare-Lines $before $after
        $script:facts.settingsBefore = $before.Count
        $script:facts.settingsAfter = $after.Count
        $script:facts.gone = $d.Lost
        $s = Get-InstalledState
        Add-Check 'the uninstaller takes OutlookAI out' (-not $s.version -and -not $s.manifest) "exit $($p.ExitCode), version '$($s.version)', manifest '$($s.manifest)'"
        # Said, not judged: see the runbook section.
        Note "settings values before $($before.Count), after $($after.Count)"
    }
}
catch {
    Save-Picture 'the-phase-threw'
    Add-Check 'the phase ran to its end' $false "$($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
}
Complete-Phase
