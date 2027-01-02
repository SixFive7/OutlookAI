# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Reads and sets how much mail Outlook keeps offline for the test account on the Exchange VM: "Download email for
    the past".

.DESCRIPTION
    For OutlookAI-Exchange only, in the guest's own session, through Testbed/guest/Register-InteractiveTask.ps1
    -RunLevel Limited.

    Testbed/host/Invoke-LiveTierOnGuest.ps1 uses -Step WritePair to set "All" for the length of a live run, because a
    search refuses a mailbox that is not kept whole. Afterwards it puts the old period back or restores the
    checkpoint. The live test of the account's offline settings uses -Step Read.

    It changes the test account's setting in the VM's Outlook profile and nothing else. The VM's other mailbox is a
    real one and its setting is never touched: a write goes only into a section of the profile that carries the test
    account's address, and in Outlook's dialogs, which are only read, the row is chosen by that address. No mail is read
    or written.

      -Step Read                   Opens Account Settings, the test account, Change, and reads the slider and, under
                                   More Settings > Advanced, the box "Download shared folders". Changes nothing.
      -Step WritePair -Months <m> -Days <d>
                                   With Outlook closed: writes the months and the days, which Outlook always writes as
                                   a pair, into the profile. Its last line says what the pair was, what it is, and
                                   whether every other account's is as it was:
                                   PAIR before=12,0 after=0,0 others=same

    In the profile the months are property 0x6649 and the days 0x665A, numbers of 4 bytes under the value names
    00036649 and 0003665a. Outlook's slider has eleven positions: 3 days, 1 week, 2 weeks, 1, 3 and 6 months, 1, 2, 3
    and 5 years, and All, which is 0 months and 0 days.

    The output also goes to a file under -Root. A step that fails says so in a line that begins with FAILED, and the
    script ends with 1.

.PARAMETER Hub
    The test account's address. Default: testHubStoreDisplayName in the staged live-test settings.

.PARAMETER SettingsPath
    Those settings, when they are not where the runner puts them.

.PARAMETER ProfileName
    The Outlook profile.

.PARAMETER Root
    Where the output goes.

.PARAMETER DialogWaitSeconds
    How long to wait for a dialog, and for the box on its tab.

.PARAMETER ExpectedUser
    The users this runs for. The default is the guard: do not widen it.

.PARAMETER ExpectedComputerNamePrefix
    What the computer's name must start with. The default is the guard: do not widen it.

.PARAMETER SelfTest
    Check this script's own decisions on made-up input. No Outlook, any machine.
#>
[CmdletBinding()]
param(
    [ValidateSet('Read', 'WritePair')] [string] $Step,
    [int]    $Months = -1,
    [int]    $Days = -1,
    [string] $Hub,
    [string] $SettingsPath,
    [string] $ProfileName = 'Outlook',
    [string] $Root = 'C:\OutlookAI-Q5\measure\offline-period',
    [int]    $DialogWaitSeconds = 25,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string] $ExpectedComputerNamePrefix = 'OAI-EXCHANGE',
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# ---- Pure parts ----

# A value as it may be printed: a 4-byte one as its number, a short one as hex, a longer one and a text by a hash only.
function Format-ProfileValue([string] $Hex) {
    if ($null -eq $Hex) { return '(absent)' }
    if ($Hex.StartsWith('STR:')) { return ('a string, sha256 {0}' -f (Get-HexHash $Hex)) }
    if ($Hex.Length -eq 8) {
        $b = for ($i = 0; $i -lt 8; $i += 2) { [Convert]::ToByte($Hex.Substring($i, 2), 16) }
        return ('{0} (0x{1})' -f [BitConverter]::ToInt32([byte[]]$b, 0), $Hex)
    }
    if ($Hex.Length -le 16) { return '0x' + $Hex }
    return ('{0} bytes, sha256 {1}' -f ($Hex.Length / 2), (Get-HexHash $Hex))
}

# The months and days that these sections hold; an absent value is 0, as Outlook reads it. When an account's sections
# disagree there is no one pair, and nothing is written.
function Get-OfflinePair($Sections, [string[]] $Names) {
    $pairs = @($Names | ForEach-Object {
        $values = $Sections[$_]
        (@('00036649', '0003665a') | ForEach-Object { if ($values[$_]) { $hex = [string]$values[$_]; [BitConverter]::ToInt32([byte[]]@(0, 2, 4, 6 | ForEach-Object { [Convert]::ToByte($hex.Substring($_, 2), 16) }), 0) } else { 0 } }) -join ','
    } | Sort-Object -Unique)
    if ($pairs.Count -ne 1) { throw "the test account's sections hold $($pairs.Count) different periods - nothing written" }
    return $pairs[0]
}

# The same two values in every other section, to compare before and after a write.
function Get-OtherPairs($Sections, [string[]] $Names) {
    return (@(foreach ($section in ($Sections.Keys | Where-Object { $Names -notcontains $_ } | Sort-Object)) {
        foreach ($name in '00036649', '0003665a') { if ($null -ne $Sections[$section][$name]) { "$section|$name=$($Sections[$section][$name])" } }
    }) -join ';')
}

function Get-HexHash([string] $Hex) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $h = $sha.ComputeHash([System.Text.Encoding]::ASCII.GetBytes($Hex)) } finally { $sha.Dispose() }
    return (($h[0..3] | ForEach-Object { $_.ToString('x2') }) -join '')
}

# A number as 4 bytes, the lowest first, in hex.
function ConvertTo-LongHex([int] $Value) { return (([BitConverter]::GetBytes([int]$Value) | ForEach-Object { $_.ToString('X2') }) -join '') }

# An address as Outlook stores it: UTF-16 with a NUL at the end, in hex.
function ConvertTo-Utf16Hex([string] $Text) { return (([System.Text.Encoding]::Unicode.GetBytes($Text + [char]0) | ForEach-Object { $_.ToString('X2') }) -join '') }

# May a write touch this section? Only when it holds 0x6649 and carries the test account's address.
function Test-SectionIsTheHubs($SectionValues, [string] $HubAddress) {
    if (-not $SectionValues.ContainsKey('00036649')) { return $false }
    $needle = ConvertTo-Utf16Hex $HubAddress
    foreach ($v in $SectionValues.Values) { if ($v -and $v.ToUpperInvariant().Contains($needle.ToUpperInvariant())) { return $true } }
    return $false
}

# Runs one step: 0 when it was done, else 1, and then a line that begins with FAILED says why.
function Invoke-Step([scriptblock] $Do) {
    # ps51-native-stderr-ok: a script block of this script, no program
    try { & $Do | Out-Null; return 0 }
    catch {
        Write-ReportLine ('FAILED: ' + $_.Exception.Message)
        Write-ReportLine ('  at ' + (($_.ScriptStackTrace -split "`n") -join ' <- '))
        return 1
    }
}

# The staged live-test settings.
. "$PSScriptRoot\StagedLiveTestSettings.ps1"
if (-not $SettingsPath) { $SettingsPath = $StagedSettingsPath }

# Write-ReportLine prints a line and keeps it in $ReportLines. Loaded before the self-test, which uses its assertions.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

function Invoke-SelfTest {
    Start-SelfTest
    Assert-SelfTestTrue 'a 4-byte value prints as its number' ((Format-ProfileValue '0C000000') -eq '12 (0x0C000000)')
    Assert-SelfTestTrue 'and 36 as 36' ((Format-ProfileValue (ConvertTo-LongHex 36)) -eq '36 (0x24000000)')
    Assert-SelfTestTrue 'a long value prints by length and hash only' ((Format-ProfileValue ('AB' * 40)) -match '^40 bytes, sha256 [0-9a-f]{8}$')
    Assert-SelfTestTrue 'a string value prints by hash only' ((Format-ProfileValue 'STR:mailbox') -match '^a string, sha256 [0-9a-f]{8}$')
    $hubHex = ConvertTo-Utf16Hex 'hub@example.invalid'
    Assert-SelfTestTrue 'a section with 0x6649 and the hub''s address may be written' (Test-SectionIsTheHubs @{ '00036649' = '0C000000'; '001f6641' = $hubHex } 'hub@example.invalid')
    Assert-SelfTestTrue 'one with 0x6649 and another address may not' (-not (Test-SectionIsTheHubs @{ '00036649' = '0C000000'; '001f6641' = (ConvertTo-Utf16Hex 'other@example.invalid') } 'hub@example.invalid'))
    Assert-SelfTestTrue 'one with the hub''s address and no 0x6649 may not' (-not (Test-SectionIsTheHubs @{ '001f6641' = $hubHex } 'hub@example.invalid'))
    $two = @{ H = @{ '00036649' = '0C000000'; '0003665a' = '00000000' }; I = @{ '00036649' = '0C000000' }; O = @{ '00036649' = '01000000'; '0003665a' = '00000000'; 'x' = 'AA' }; N = @{ 'x' = 'AA' } }
    Assert-SelfTestEqual 'an account''s pair reads as months and days, over its sections' '12,0' (Get-OfflinePair $two @('H', 'I'))
    $disagree = ''
    try { [void](Get-OfflinePair $two @('H', 'O')) } catch { $disagree = $_.Exception.Message }
    Assert-SelfTestTrue 'sections that disagree have none' ($disagree -like '*2 different periods*')
    $others = Get-OtherPairs $two @('H', 'I')
    Assert-SelfTestEqual 'and the others'' are what every other section holds of the two values' 'O|00036649=01000000;O|0003665a=00000000' $others
    $two['H']['00036649'] = '00000000'
    Assert-SelfTestEqual 'which a write into the account''s own does not change' $others (Get-OtherPairs $two @('H', 'I'))
    $two['O']['00036649'] = '00000000'
    Assert-SelfTestTrue 'and one into another account''s does' ((Get-OtherPairs $two @('H', 'I')) -ne $others)
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $writes = @($ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] -and $x.GetCommandName() -match '^(Set-ItemProperty|New-ItemProperty|Remove-ItemProperty|Remove-Item)$' }, $true))
    Assert-SelfTestTrue 'the one registry write is Set-ItemProperty, once' ($writes.Count -eq 1 -and $writes[0].GetCommandName() -eq 'Set-ItemProperty')
    $fns = @{}
    foreach ($x in $ast.FindAll({ param($y) $y -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $fns[$x.Name] = $x.Extent.Text }
    Assert-SelfTestTrue 'it sits in Write-HubValue' ($fns['Write-HubValue'] -and $fns['Write-HubValue'].Contains('Set-ItemProperty'))
    $callers = @($ast.FindAll({ param($y) $y -is [System.Management.Automation.Language.CommandAst] -and $y.GetCommandName() -eq 'Write-HubValue' }, $true) | ForEach-Object { $q = $_.Parent; while ($q -and -not ($q -is [System.Management.Automation.Language.FunctionDefinitionAst])) { $q = $q.Parent }; if ($q) { $q.Name } else { '<script>' } } | Sort-Object -Unique)
    Assert-SelfTestEqual 'whose only caller is the write step' 'Invoke-WritePair' ($callers -join ',')
    Assert-SelfTestTrue 'it takes its sections from Get-HubSections, which keeps only the hub''s' ($fns['Invoke-WritePair'].Contains('Get-HubSections') -and $fns['Get-HubSections'].Contains('Test-SectionIsTheHubs'))
    Assert-SelfTestTrue 'and checks whether Outlook runs before it writes' ($fns['Invoke-WritePair'].Contains('Get-Process -Name OUTLOOK'))
    $ReportLines = New-Object System.Collections.Generic.List[string]
    Assert-SelfTestEqual 'a step that fails gives 1, and says why' '1 FAILED: no such dialog' "$(Invoke-Step { throw 'no such dialog' }) $($ReportLines[0])"
    Assert-SelfTestEqual 'and one that is done gives 0' 0 (Invoke-Step { 'done' })
    Assert-SelfTestEqual 'which is what the script ends with' '$exit = Invoke-Step $do, exit $exit' "$($ast.EndBlock.Statements[-4].Extent.Text), $($ast.EndBlock.Statements[-1].Extent.Text)"
    $strings = @($ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $x.Value -match '^(Remove|Repair\.\.\.|New\.\.\.|Set as Default)$' }, $true))
    Assert-SelfTestTrue 'no button but Change..., Next, the finish page''s, Close and More Settings is ever looked for' ($strings.Count -eq 0)
    Assert-SelfTestTrue 'and More Settings only to read the box, never to set it: what is clicked there is a tab' ($fns['Read-SharedFoldersBox'].Contains("Read-TabBox 'Microsoft Exchange' 'Advanced' 'Download shared folders'") -and -not ($fns['Read-SharedFoldersBox'] + $fns['Read-TabBox'] -match 'Toggle\(|Invoke\(|PostMessage|ClickChild\(\$button'))
    if ($PSVersionTable.PSEdition -eq 'Desktop') {
        # ps51-native-stderr-ok: a function of this script, defined below the self-test - no program
        . ([scriptblock]::Create($fns['Initialize-Ui']))
        Initialize-Ui
        Assert-SelfTestTrue 'the calls into the dialogs compile, and find no dialog that is not there' (@([OaiOfflinePeriod]::Dialogs('OutlookAI: no such dialog')).Count -eq 0)
    }
    $opener = $fns['Open-ChangeDialog']
    Assert-SelfTestTrue 'the process that opens Account Settings attaches through the shared Connect-RunningOutlook, handed to it as text' ($opener.Contains('(Get-RunningOutlookAttachText) + @') -and $opener.Contains('$attach = Connect-RunningOutlook') -and -not $opener.Contains('GetActiveObject'))
    exit (Complete-SelfTest)
}

if ($SelfTest) { Invoke-SelfTest }
if (-not $Hub) { $Hub = Get-StagedSettingsValue $SettingsPath 'testHubStoreDisplayName' }
if (-not $Hub) { throw "No -Hub, and no staged live-test settings at $SettingsPath name one: give the test account's address, or stage the settings (Invoke-LiveTierOnGuest.ps1 does on every run)." }
if (-not $Step) { throw '-Step is mandatory.' }

# What the guest guard of ScriptHelpers.ps1 says.
$GuestGuardWhy = @"
This measurement runs on the Exchange test VM, OutlookAI-Exchange, and on no other machine.
"@
Assert-TestbedGuestIdentity -Why $GuestGuardWhy

$ReportLines = New-Object System.Collections.Generic.List[string]
if (-not (Test-Path -LiteralPath $Root)) { [void][System.IO.Directory]::CreateDirectory($Root) }
$resultPath = Join-Path $Root ("result-{0}-{1:yyyyMMdd-HHmmss}.txt" -f $Step, (Get-Date))
Write-ReportLine ("MEASURE-OFFLINE-WINDOW {0} on {1} at {2}" -f $Step, $env:COMPUTERNAME, (Get-Date).ToString('o'))

$ProfileKey = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles\$ProfileName"

# The sections of the profile, each with its values as hex.
function Read-Profile {
    $sections = @{}
    foreach ($sec in @(Get-ChildItem -LiteralPath $ProfileKey -ErrorAction Stop)) {
        $values = @{}
        $key = Get-Item -LiteralPath $sec.PSPath
        foreach ($name in $key.GetValueNames()) {
            $v = $key.GetValue($name, $null, 'DoNotExpandEnvironmentNames')
            $hex = $null
            if ($v -is [byte[]]) { $hex = (($v | ForEach-Object { $_.ToString('X2') }) -join '') }
            elseif ($v -is [int]) { $hex = ConvertTo-LongHex $v }
            elseif ($null -ne $v) { $hex = 'STR:' + [string]$v }
            $values[$name] = $hex
        }
        $sections[$sec.PSChildName] = $values
    }
    return $sections
}

# ---- The dialogs ----
# Account Settings is a Win32 dialog whose list and toolbar are read through MSAA and clicked where MSAA says they are.
# "Change Account Settings" is read through UI Automation.
function Initialize-Ui {
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, Accessibility
    if (-not ('OaiOfflinePeriod' -as [type])) {
        # Core's window calls are compiled along with it.
        Add-Type -ReferencedAssemblies Accessibility, System.Drawing -TypeDefinition (@'
using System; using System.Collections.Generic; using System.Drawing; using System.Drawing.Imaging; using System.IO; using System.Runtime.InteropServices; using System.Text; using Accessibility; using OutlookAI.Core.AddIn;
public static class OaiOfflinePeriod {
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object acc);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, NativeWindows.EnumWindowsProc callback, IntPtr l);
    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", CharSet = CharSet.Unicode)] static extern IntPtr SendText(IntPtr h, uint m, IntPtr w, StringBuilder text, uint flags, uint ms, out IntPtr r);
    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW")] static extern IntPtr SendNumber(IntPtr h, uint m, IntPtr w, IntPtr l, uint flags, uint ms, out IntPtr r);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
    // What a window or a control is called, without the mark before its underlined letter.
    public static string Text(IntPtr h) { StringBuilder b = new StringBuilder(512); IntPtr r; SendText(h, 0x000D, (IntPtr)b.Capacity, b, 2, 2000, out r); return b.ToString().Replace("&", ""); }
    // The dialogs on screen, those with this title or, with an empty one, all: PowerShell hands a null over as empty.
    public static IntPtr[] Dialogs(string title) {
        List<IntPtr> found = new List<IntPtr>();
        NativeWindows.EnumWindows(delegate(IntPtr h, IntPtr l) { string c = NativeWindows.ClassNameOf(h); if (NativeWindows.IsWindowVisible(h) && (c == "#32770" || c == "NUIDialog") && (title == "" || Text(h) == title)) found.Add(h); return true; }, IntPtr.Zero);
        return found.ToArray();
    }
    // The controls that show in a window, those of this class or all.
    public static IntPtr[] Controls(IntPtr window, string name) {
        List<IntPtr> found = new List<IntPtr>();
        EnumChildWindows(window, delegate(IntPtr h, IntPtr l) { if (NativeWindows.IsWindowVisible(h) && (name == "" || NativeWindows.ClassNameOf(h) == name)) found.Add(h); return true; }, IntPtr.Zero);
        return found.ToArray();
    }
    // A check box: 1 ticked, 0 not, 2 neither (BM_GETCHECK), -1 when it did not answer.
    public static int Ticked(IntPtr box) { IntPtr r; return SendNumber(box, 0x00F0, IntPtr.Zero, IntPtr.Zero, 2, 2000, out r) == IntPtr.Zero ? -1 : (int)r; }
    // The window by itself, whatever stands over it, as a PNG in base64.
    public static string Picture(IntPtr window) {
        NativeWindows.RECT at; NativeWindows.GetWindowRect(window, out at);
        using (Bitmap picture = new Bitmap(Math.Max(1, at.Right - at.Left), Math.Max(1, at.Bottom - at.Top))) {
            using (Graphics g = Graphics.FromImage(picture)) { IntPtr dc = g.GetHdc(); try { PrintWindow(window, dc, 2); } finally { g.ReleaseHdc(dc); } }
            using (MemoryStream png = new MemoryStream()) { picture.Save(png, ImageFormat.Png); return Convert.ToBase64String(png.ToArray()); }
        }
    }
    static IAccessible Client(IntPtr hwnd) { Guid iid = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71"); object o; return AccessibleObjectFromWindow(hwnd, 0xFFFFFFFC, ref iid, out o) == 0 ? (IAccessible)o : null; }
    public static string[] Names(IntPtr hwnd) {
        IAccessible a = Client(hwnd); if (a == null) return new string[0];
        int n = a.accChildCount; string[] r = new string[n];
        for (int i = 1; i <= n; i++) { try { r[i - 1] = a.get_accName(i); } catch { r[i - 1] = null; } }
        return r;
    }
    // Clicks the centre of child <child> of the window's client object, where MSAA says it is on screen.
    public static bool ClickChild(IntPtr hwnd, int child) {
        IAccessible a = Client(hwnd); int x, y, w, h;
        a.accLocation(out x, out y, out w, out h, child);
        if (w <= 0 || h <= 0) return false;
        Click(x + w / 2, y + h / 2);
        return true;
    }
    public static void Click(int x, int y) {
        SetCursorPos(x, y);
        mouse_event(0x0002, 0, 0, 0, UIntPtr.Zero); mouse_event(0x0004, 0, 0, 0, UIntPtr.Zero);
    }
}
'@ + (Get-NativeWindowsSource))
    }
}

function Find-Window([string] $Name, [string] $Class, [int] $Seconds) {
    $ae = [System.Windows.Automation.AutomationElement]
    $c = New-Object System.Windows.Automation.AndCondition((New-Object System.Windows.Automation.PropertyCondition($ae::NameProperty, $Name)), (New-Object System.Windows.Automation.PropertyCondition($ae::ClassNameProperty, $Class)))
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $Seconds) {
        $w = $ae::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Children, $c)
        if (-not $w) { $w = $ae::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $c) }
        if ($w) { return $w }
        Start-Sleep -Milliseconds 500
    }
    return $null
}

function Find-In($Parent, $Type, [string] $Name) {
    $ae = [System.Windows.Automation.AutomationElement]
    $conds = @((New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, $Type)))
    if ($Name) { $conds += (New-Object System.Windows.Automation.PropertyCondition($ae::NameProperty, $Name)) }
    $c = if ($conds.Count -gt 1) { New-Object System.Windows.Automation.AndCondition($conds) } else { $conds[0] }
    return $Parent.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $c)
}

function Get-ById($Parent, [string] $Id) {
    $ae = [System.Windows.Automation.AutomationElement]
    return $Parent.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition($ae::AutomationIdProperty, $Id)))
}

function Get-Names($Element, $Type) {
    $ae = [System.Windows.Automation.AutomationElement]
    return @($Element.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, $Type))) | ForEach-Object { [string]$_.Current.Name } | Where-Object { $_ })
}

function Get-Texts($Element) { return @(Get-Names $Element ([System.Windows.Automation.ControlType]::Text)) }

function Close-Window($Element, [string] $What) { Close-Handle ([IntPtr]$Element.Current.NativeWindowHandle) $What }

function Close-Handle([IntPtr] $h, [string] $What) {
    [void][OaiOfflinePeriod]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
    Start-Sleep -Seconds 2
    Write-ReportLine ("  {0} closed by WM_CLOSE (its Cancel): {1}" -f $What, (-not [OaiOfflinePeriod]::IsWindow($h)))
}

# Opens Account Settings and the test account's Change dialog, and throws when either is not the test account's.
function Open-ChangeDialog {
    Initialize-Ui
    foreach ($stale in @((Find-Window 'Change Account Settings' 'NUIDialog' 1), (Find-Window 'Account Settings' '#32770' 1))) { if ($stale) { Close-Window $stale 'a dialog left open by an earlier run' } }
    # The command returns only once the dialog closes, so a process of its own gives it. That gets the shared attach
    # as text and exits 3 when no Outlook runs.
    $helper = (Get-RunningOutlookAttachText) + @'
$attach = Connect-RunningOutlook
if ($null -eq $attach.App) { exit 3 }
try { $attach.App.ActiveExplorer().CommandBars.ExecuteMso('AccountSettings') } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($attach.App) }
'@
    $process = Start-Process powershell.exe -ArgumentList '-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', ([Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($helper))) -WindowStyle Hidden -PassThru
    # Opened now, the handle keeps the exit code readable after the process has ended.
    $null = $process.Handle
    $acct = Find-Window 'Account Settings' '#32770' $DialogWaitSeconds
    if (-not $acct -and $process.HasExited -and $process.ExitCode -eq 3) { throw 'no running Outlook to open Account Settings in' }
    if (-not $acct) { throw "Account Settings did not open within $DialogWaitSeconds s" }
    [void][OaiOfflinePeriod]::SetForegroundWindow([IntPtr]$acct.Current.NativeWindowHandle)
    $list = [IntPtr](Get-ById $acct '204').Current.NativeWindowHandle
    $names = @([OaiOfflinePeriod]::Names($list))
    $row = [Array]::FindIndex([string[]]$names, [Predicate[string]] { param($n) $n -and $n.Trim().Equals($Hub, [StringComparison]::OrdinalIgnoreCase) }) + 1
    if ($row -lt 1) { throw "the test account has no row in Account Settings (rows: $($names.Count))" }
    [void][OaiOfflinePeriod]::ClickChild($list, $row)
    Start-Sleep -Seconds 1
    $delivers = ''
    $p = $null; $edit = Get-ById $acct '1114'
    if ($edit -and $edit.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref] $p)) { $delivers = [string]$p.Current.Value }
    if (-not $delivers.StartsWith($Hub + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "the selected row is not the test account's (it delivers to '$delivers') - nothing is changed" }
    Write-ReportLine "  Account Settings: row $row selected, which delivers to the test account"
    $toolbar = [IntPtr](Get-ById $acct '436').Current.NativeWindowHandle
    $buttons = @([OaiOfflinePeriod]::Names($toolbar))
    $change = [Array]::FindIndex([string[]]$buttons, [Predicate[string]] { param($n) $n -and $n -match '^Change' }) + 1
    if ($change -lt 1) { throw 'no Change... button on the Account Settings toolbar' }
    [void][OaiOfflinePeriod]::ClickChild($toolbar, $change)
    $dialog = Find-Window 'Change Account Settings' 'NUIDialog' $DialogWaitSeconds
    if (-not $dialog) { throw "the Change dialog did not open within $DialogWaitSeconds s" }
    $texts = @(Get-Texts $dialog)
    if (-not ($texts -contains $Hub)) { Close-Window $dialog 'the Change dialog'; throw "the Change dialog is not the test account's (its texts: $($texts -join ' | '))" }
    # The handles are read here, because the element of a closed dialog has none to give.
    return [pscustomobject]@{ Account = $acct; Dialog = $dialog; Helper = $process; AccountHandle = [IntPtr]$acct.Current.NativeWindowHandle; DialogHandle = [IntPtr]$dialog.Current.NativeWindowHandle }
}

function Close-AccountSettings($Open) {
    $close = $null
    try { $close = Get-ById $Open.Account '1113' } catch { }
    if ($close) { [void][OaiOfflinePeriod]::PostMessage([IntPtr]$close.Current.NativeWindowHandle, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) }
    else { [void][OaiOfflinePeriod]::PostMessage($Open.AccountHandle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) }
    Start-Sleep -Seconds 2
    Write-ReportLine ("  Account Settings closed with its Close button: {0}; helper ended {1}" -f (-not [OaiOfflinePeriod]::IsWindow($Open.AccountHandle)), $Open.Helper.WaitForExit(15000))
}

function Read-Slider($Dialog) {
    $slider = Find-In $Dialog ([System.Windows.Automation.ControlType]::Slider) 'Download email for the past'
    if (-not $slider) { throw 'no "Download email for the past" slider on the Change dialog' }
    $range = $slider.GetCurrentPattern([System.Windows.Automation.RangeValuePattern]::Pattern)
    $label = @(Get-Texts $Dialog | Where-Object { $_ -match '^(\d+ (day|days|week|weeks|month|months|year|years)|All)$' }) | Select-Object -First 1
    return [pscustomobject]@{ Value = [int]$range.Current.Value; Min = [int]$range.Current.Minimum; Max = [int]$range.Current.Maximum; Label = $label }
}

# A box on a tab of a dialog: 'On' or 'Off'. A dialog shows before its tabs do, and Outlook can put a message with the
# same title over it. So every dialog of that title is looked at until $DialogWaitSeconds are over, and its tab is
# clicked for as long as the box does not show. Through the controls themselves, because UI Automation does not always
# find the tabs of this window. Throws with what stood there, and prints a picture of it, one line in base64.
function Read-TabBox([string] $Title, [string] $Tab, [string] $Box) {
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $DialogWaitSeconds) {
        foreach ($dialog in [OaiOfflinePeriod]::Dialogs($Title)) {
            foreach ($button in [OaiOfflinePeriod]::Controls($dialog, 'Button')) {
                if ([OaiOfflinePeriod]::Text($button) -ne $Box) { continue }
                switch ([OaiOfflinePeriod]::Ticked($button)) { 0 { return 'Off' } 1 { return 'On' } }
            }
            foreach ($tabs in [OaiOfflinePeriod]::Controls($dialog, 'SysTabControl32')) {
                $at = [Array]::IndexOf(@([OaiOfflinePeriod]::Names($tabs)), $Tab) + 1
                if ($at -gt 0) { [void][OaiOfflinePeriod]::SetForegroundWindow($dialog); [void][OaiOfflinePeriod]::ClickChild($tabs, $at) }
            }
        }
        Start-Sleep -Milliseconds 500
    }
    $stood = @([OaiOfflinePeriod]::Dialogs($Title))
    foreach ($dialog in $stood) {
        Write-ReportLine ("  '{0}' holds: {1}" -f $Title, ((Get-ControlNames $dialog) -join ' | '))
        Write-ReportLine ('  PICTURE ' + [OaiOfflinePeriod]::Picture($dialog))
    }
    if ($stood.Count -eq 0) { Write-ReportLine ('  the dialogs on screen: ' + (@([OaiOfflinePeriod]::Dialogs('') | ForEach-Object { [OaiOfflinePeriod]::Text($_) }) -join ' | ')) }
    throw "no box '$Box' on a tab '$Tab' of a dialog '$Title' within $DialogWaitSeconds s"
}

# What shows in a dialog: the class and the text of each control, and the tabs. What is typed or listed in one is left
# out.
function Get-ControlNames([IntPtr] $Dialog) {
    foreach ($control in [OaiOfflinePeriod]::Controls($Dialog, '')) {
        $class = [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($control)
        if ($class -eq 'SysTabControl32') { $class + ': ' + (@([OaiOfflinePeriod]::Names($control)) -join ', ') }
        elseif ($class -match 'Edit|List|Combo') { $class }
        else { $class + " '" + [OaiOfflinePeriod]::Text($control) + "'" }
    }
}

# "Download shared folders", under More Settings > Advanced. The button is clicked where it is on the screen, because a
# UI Automation Invoke does not return while the dialog it opens is up.
function Read-SharedFoldersBox($Open) {
    $more = Find-In $Open.Dialog ([System.Windows.Automation.ControlType]::Button) 'More Settings'
    if (-not $more) { throw "no 'More Settings' button on the Change dialog" }
    [void][OaiOfflinePeriod]::SetForegroundWindow($Open.DialogHandle)
    $r = $more.Current.BoundingRectangle
    [OaiOfflinePeriod]::Click([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2))
    try { return Read-TabBox 'Microsoft Exchange' 'Advanced' 'Download shared folders' }
    finally { foreach ($dialog in [OaiOfflinePeriod]::Dialogs('Microsoft Exchange')) { Close-Handle $dialog 'More Settings' } }
}

function Invoke-Read {
    $open = Open-ChangeDialog
    try {
        $s = Read-Slider $open.Dialog
        Write-ReportLine ("READ: slider position {0} of {1}..{2}, label '{3}'" -f $s.Value, $s.Min, $s.Max, $s.Label)
        Write-ReportLine ("READ: 'Download shared folders' is '{0}'" -f (Read-SharedFoldersBox $open))
    }
    finally {
        if ([OaiOfflinePeriod]::IsWindow($open.DialogHandle)) { Close-Handle $open.DialogHandle 'the Change dialog' }
        Close-AccountSettings $open
    }
}

# The one registry write of this script: 4 bytes into a section that the caller has shown to be the test account's, read
# back at once.
function Write-HubValue([string] $Section, [string] $Name, [int] $Value, $Before) {
    Set-ItemProperty -LiteralPath (Join-Path $ProfileKey $Section) -Name $Name -Value ([byte[]][BitConverter]::GetBytes($Value)) -Type Binary
    $after = (Get-Item -LiteralPath (Join-Path $ProfileKey $Section)).GetValue($Name)
    Write-ReportLine ("WROTE section {0} value {1}: {2} -> {3}" -f $Section, $Name, (Format-ProfileValue $Before), (Format-ProfileValue ((@($after) | ForEach-Object { $_.ToString('X2') }) -join '')))
}

# The sections a write may touch.
function Get-HubSections($Sections) {
    $targets = @($Sections.Keys | Where-Object { Test-SectionIsTheHubs $Sections[$_] $Hub })
    if ($targets.Count -eq 0) { throw "no section of profile '$ProfileName' holds 00036649 and the test account's address - nothing written" }
    return $targets
}

function Invoke-WritePair {
    if ($Months -lt 0 -or $Days -lt 0) { throw '-Months and -Days are both mandatory: Outlook writes them as a pair.' }
    if (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -gt 0) { throw 'Outlook is running - close it first (Testbed/host/Restart-Guest.ps1 does).' }
    $was = Read-Profile
    $mine = @(Get-HubSections $was)
    $before = Get-OfflinePair $was $mine
    foreach ($sec in $mine) {
        Write-HubValue $sec '00036649' $Months $was[$sec]['00036649']
        Write-HubValue $sec '0003665a' $Days $was[$sec]['0003665a']
    }
    $now = Read-Profile
    $others = 'CHANGED'
    if ((Get-OtherPairs $now $mine) -ceq (Get-OtherPairs $was $mine)) { $others = 'same' }
    Write-ReportLine ("PAIR before={0} after={1} others={2}" -f $before, (Get-OfflinePair $now $mine), $others)
}

$do = { Invoke-Read }
if ($Step -eq 'WritePair') { $do = { Invoke-WritePair } }
$exit = Invoke-Step $do
[System.IO.File]::WriteAllLines($resultPath, $ReportLines)
[System.IO.File]::WriteAllLines((Join-Path $Root 'last.txt'), $ReportLines)
exit $exit
